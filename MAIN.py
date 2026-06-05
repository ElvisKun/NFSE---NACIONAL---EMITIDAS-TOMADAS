"""
Download em lote de NFSe via API ADN (Portal Nacional).

Sincroniza documentos fiscais eletrônicos (DFe), salva XML/PDF organizados por
empresa e competência, detecta cancelamentos e gera planilhas Excel.

Uso: python MAIN.py --help
"""
from __future__ import annotations

import argparse
import base64
import gzip
import json
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterator

from cryptography.hazmat.backends import default_backend
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.x509.oid import NameOID

BASE_DIR = Path(__file__).resolve().parent
PASTA_CERTIFICADOS = BASE_DIR / "CERTIFICADOS"
PASTA_SAIDA_PADRAO = BASE_DIR / "DOWNLOADS"
ARQUIVO_INDICE = "_indice_chaves.json"
SUFIXO_MARCADOR_PDF_LOCAL = ".pdf.local"

ADN_URLS = {
    "homologacao": "https://adn.producaorestrita.nfse.gov.br",
    "producao": "https://adn.nfse.gov.br",
}

STATUS_SEM_DOCS = "NENHUM_DOCUMENTO_LOCALIZADO"
TIPOS_NFSE = {1, "1", "NFSE", "NFS-e", "NFSe"}
_CHAVE_RE = re.compile(r"\d{50}")

PDF_TENTATIVAS_PADRAO = 3
PDF_INTERVALO_SEG_PADRAO = 1.0
PDF_MIN_BYTES = 500

DFE_TENTATIVAS_PADRAO = 3
DFE_INTERVALO_SEG_PADRAO = 2.0
EMPRESA_INTERVALO_SEG_PADRAO = 5.0

# Filtro opcional por período de EMISSÃO (data da nota, não competência).
# None em ambos = processa tudo. Competências diferentes seguem pastas normais.
PERIODO_EMISSAO_DE: str | None = None
PERIODO_EMISSAO_ATE: str | None = None
# PERIODO_EMISSAO_DE: str | None = "01/01/2026"   # DD/MM/AAAA
# PERIODO_EMISSAO_ATE: str | None = "31/01/2026"   # DD/MM/AAAA

TIPOS_EVENTO = {2, "2", "EVENTO", "Evento", "evento"}
CODIGOS_EVENTO_CANCELAMENTO = {"101101", "e101101"}
SUFIXO_EVENTO_CANCELAMENTO = " (EVENTO DE CANCELAMENTO)"


@dataclass
class DocumentoDfe:
    nsu: int
    chave: str
    xml: str
    tipo_documento: str | int | None = None
    tipo_evento: str | int | None = None


@dataclass
class EventoCancelamento:
    chave: str
    xml: str
    nsu: int


@dataclass
class NotaFiltrada:
    chave: str
    nsu: int
    tipo: str  # emitidas | tomadas
    numero: str
    competencia: str
    data_emissao: str
    situacao: str
    valor: float
    nome_contraparte: str
    documento_contraparte: str
    xml: str


@dataclass
class ResumoLote:
    total_dfe: int = 0
    nfse_lidas: int = 0
    emitidas_novas: int = 0
    tomadas_novas: int = 0
    ja_existentes: int = 0
    ignoradas_competencia: int = 0
    ignoradas_emissao: int = 0
    ignoradas_tipo: int = 0
    ignoradas_sem_chave: int = 0
    erros: list[str] = field(default_factory=list)
    competencias_novas: dict[str, int] = field(default_factory=dict)
    pdf_oficial: int = 0
    pdf_local: int = 0
    pdf_falhou: int = 0
    pdf_atualizados: int = 0
    eventos_lidos: int = 0
    cancelamentos_detectados: int = 0


def extrair_senha(cert: Path) -> str:
    return cert.stem.split(" - ")[-1].strip()


def listar_certificados(pasta: Path) -> list[Path]:
    certs: list[Path] = []
    for ext in ("*.pfx", "*.p12"):
        certs.extend(sorted(pasta.glob(ext)))
    return certs


def obter_cn_certificado(cert: Path, senha: str) -> str:
    dados = cert.read_bytes()
    _, certificate, _ = pkcs12.load_key_and_certificates(
        dados, senha.encode(), default_backend()
    )
    for attr in certificate.subject:
        if attr.oid == NameOID.COMMON_NAME:
            return attr.value
    raise ValueError(f"CN não encontrado em {cert.name}")


def extrair_cnpj_do_certificado(cert: Path, senha: str) -> str:
    cn = obter_cn_certificado(cert, senha)
    match = re.search(r":(\d{14})$", cn)
    if match:
        return match.group(1)
    digitos = re.sub(r"\D", "", cn)
    return digitos[-14:] if len(digitos) >= 14 else digitos


def nome_empresa_do_certificado(cert: Path) -> str:
    nome = cert.stem
    nome = re.sub(r"\s*-\s*CERTIFICADO.*$", "", nome, flags=re.IGNORECASE)
    return nome.strip() or cert.stem


def limpar_nome_pasta(nome: str) -> str:
    nome_limpo = re.sub(r'[<>:"/\\|?*]', "", nome)
    return " ".join(nome_limpo.split()).strip()


def parse_competencia(comp_raw: str) -> tuple[int, int] | None:
    s = str(comp_raw).strip()
    if not s:
        return None

    m = re.match(r"^(\d{1,2})\s*/\s*(\d{4})$", s)
    if m:
        return int(m.group(1)), int(m.group(2))

    m = re.match(r"^(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})$", s)
    if m:
        return int(m.group(2)), int(m.group(3))

    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m:
        return int(m.group(2)), int(m.group(1))

    m = re.match(r"^(\d{2})\.(\d{2})\.(\d{4})$", s)
    if m:
        return int(m.group(2)), int(m.group(3))

    return None


def competencia_para_pasta(comp_raw: str) -> str:
    parsed = parse_competencia(comp_raw)
    if parsed:
        mes, ano = parsed
        return f"{mes:02d}.{ano}"
    return "SemCompetencia"


def competencia_para_exibicao(comp_raw: str) -> str:
    parsed = parse_competencia(comp_raw)
    if parsed:
        mes, ano = parsed
        return f"{mes:02d}/{ano}"
    return str(comp_raw).strip()


def competencia_coincide(competencia: str, mes: int, ano: int) -> bool:
    parsed = parse_competencia(competencia)
    if not parsed:
        return False
    return parsed[0] == mes and parsed[1] == ano


@dataclass(frozen=True)
class FiltroPeriodoEmissao:
    de: datetime | None = None
    ate: datetime | None = None

    def ativo(self) -> bool:
        return self.de is not None or self.ate is not None

    def descricao(self) -> str:
        if not self.ativo():
            return "nenhum (todas as emissoes)"
        de_txt = self.de.strftime("%d/%m/%Y") if self.de else "..."
        ate_txt = self.ate.strftime("%d/%m/%Y") if self.ate else "..."
        return f"emissao {de_txt} a {ate_txt}"

    def contem(self, data_emissao: str) -> bool:
        if not self.ativo():
            return True
        dt = parse_data_emissao(data_emissao)
        if dt is None:
            return False
        dia = dt.date()
        if self.de and dia < self.de.date():
            return False
        if self.ate and dia > self.ate.date():
            return False
        return True


def parse_data_filtro(valor: str) -> datetime | None:
    if not valor:
        return None
    s = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:10], fmt)
        except ValueError:
            continue
    return None


def parse_data_emissao(valor: str) -> datetime | None:
    if not valor:
        return None
    s = str(valor).strip()
    if "T" in s:
        s = s.split("T", 1)[0]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            parte = s[:19] if " " in fmt and " " in s else s[:10]
            return datetime.strptime(parte, fmt)
        except ValueError:
            continue
    return None


def resolver_filtro_emissao(args) -> FiltroPeriodoEmissao:
    if getattr(args, "sem_filtro_emissao", False):
        return FiltroPeriodoEmissao()

    de_str = getattr(args, "emissao_de", None)
    ate_str = getattr(args, "emissao_ate", None)

    if de_str is None and ate_str is None:
        de_str = PERIODO_EMISSAO_DE
        ate_str = PERIODO_EMISSAO_ATE
    elif de_str is None:
        de_str = PERIODO_EMISSAO_DE
    elif ate_str is None:
        ate_str = PERIODO_EMISSAO_ATE

    de = parse_data_filtro(de_str) if de_str else None
    ate = parse_data_filtro(ate_str) if ate_str else None

    if de_str and de is None:
        raise ValueError(f"Data inicial invalida: {de_str}")
    if ate_str and ate is None:
        raise ValueError(f"Data final invalida: {ate_str}")
    if de and ate and de.date() > ate.date():
        raise ValueError("Periodo invalido: data inicial maior que a final")

    return FiltroPeriodoEmissao(de=de, ate=ate)


def normalizar_situacao(situacao_raw: str) -> str:
    s = situacao_raw.upper().strip()
    if any(k in s for k in ("EMITIDA", "GERADA", "AUTORIZADA", "ATIVA", "100")):
        return "AUTORIZADA"
    if any(k in s for k in ("CANCELADA", "CANCELADO")):
        return "CANCELADA"
    return "AUTORIZADA"


def limpar_nome_arquivo(nome: str) -> str:
    subs = [
        (r"\bS\s*/\s*A\b", "SA"),
        (r"\bS\s*/\s*C\b", "SC"),
        (r"\bS\s*/\s*S\b", "SS"),
        (r"\bLTDA\.?\b", "LTDA"),
        (r"\bEIRELI\.?\b", "EIRELI"),
        (r"\bEPP\.?\b", "EPP"),
        (r"\bME\.?\b", "ME"),
        (r"\bS\.A\.?\b", "SA"),
    ]
    for pattern, repl in subs:
        nome = re.sub(pattern, repl, nome, flags=re.IGNORECASE)
    nome = re.sub(r'[<>:"/\\|?*]', "", nome)
    nome = re.sub(r"\s{2,}", " ", nome)
    return nome.strip()


def construir_nome_arquivo(nota: NotaFiltrada) -> str:
    tipo_label = "EMITIDA" if nota.tipo == "emitidas" else "TOMADA"
    doc = re.sub(r"\D", "", nota.documento_contraparte)

    data_str = "00.00.0000"
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            data_str = datetime.strptime(nota.data_emissao[:10], fmt).strftime("%d.%m.%Y")
            break
        except ValueError:
            continue

    nome = limpar_nome_arquivo(nota.nome_contraparte).upper()[:60].strip()
    numero = f"NFSE {nota.numero}"
    comp = nota.competencia.replace("/", "-")
    valor_str = f"{nota.valor:_.2f}".replace(".", ",").replace("_", ".")

    partes = [
        f"NFSE {tipo_label}",
        nota.situacao,
        data_str,
        nome,
        doc,
        numero,
        comp,
        valor_str,
    ]
    nome_arquivo = " - ".join(p for p in partes if p)
    nome_arquivo = re.sub(r"\s+", " ", nome_arquivo).strip()
    nome_arquivo = re.sub(r'[<>:"/\\|?*]', "", nome_arquivo)
    return nome_arquivo[:220]


def extrair_chave_do_xml(xml: str) -> str | None:
    m = re.search(r'Id="NFS(\d{50})"', xml)
    if m:
        return m.group(1)
    m = _CHAVE_RE.search(xml)
    return m.group(0) if m else None


def marcar_pdf_local(pdf_path: Path) -> None:
    (pdf_path.parent / f"{pdf_path.name}{SUFIXO_MARCADOR_PDF_LOCAL}").touch()


def desmarcar_pdf_local(pdf_path: Path) -> None:
    marcador = pdf_path.parent / f"{pdf_path.name}{SUFIXO_MARCADOR_PDF_LOCAL}"
    if marcador.exists():
        marcador.unlink()


def pdf_marcado_como_local(pdf_path: Path) -> bool:
    return (pdf_path.parent / f"{pdf_path.name}{SUFIXO_MARCADOR_PDF_LOCAL}").exists()


def carregar_pdfs_locais_marcados(pasta_empresa: Path) -> set[str]:
    """Chaves com marcador .pdf.local na pasta (fallback ao indice JSON)."""
    chaves: set[str] = set()
    for sub in ("Emitidas", "Tomadas"):
        pasta_tipo = pasta_empresa / sub
        if not pasta_tipo.exists():
            continue
        for marcador in pasta_tipo.rglob(f"*{SUFIXO_MARCADOR_PDF_LOCAL}"):
            pdf_path = Path(str(marcador)[: -len(SUFIXO_MARCADOR_PDF_LOCAL)])
            xml_path = pdf_path.with_suffix(".xml")
            if not xml_path.exists():
                continue
            try:
                chave = extrair_chave_do_xml(
                    xml_path.read_text(encoding="utf-8", errors="ignore")
                )
            except OSError:
                continue
            if chave:
                chaves.add(chave)
    return chaves


def carregar_indice(pasta_empresa: Path) -> tuple[set[str], set[str], set[str]]:
    """Carrega chaves baixadas, canceladas e PDFs ainda locais (indice + XMLs)."""
    chaves: set[str] = set()
    canceladas: set[str] = set()
    pdf_local: set[str] = set()
    indice_path = pasta_empresa / ARQUIVO_INDICE

    if indice_path.exists():
        try:
            dados = json.loads(indice_path.read_text(encoding="utf-8"))
            for chave in dados.get("chaves", []):
                if isinstance(chave, str) and len(chave) == 50:
                    chaves.add(chave)
            for chave in dados.get("canceladas", []):
                if isinstance(chave, str) and len(chave) == 50:
                    canceladas.add(chave)
            for chave in dados.get("pdf_local", []):
                if isinstance(chave, str) and len(chave) == 50:
                    pdf_local.add(chave)
        except (json.JSONDecodeError, OSError):
            pass

    for sub in ("Emitidas", "Tomadas"):
        pasta_tipo = pasta_empresa / sub
        if not pasta_tipo.exists():
            continue
        for xml_path in pasta_tipo.rglob("*.xml"):
            if SUFIXO_EVENTO_CANCELAMENTO in xml_path.stem:
                continue
            try:
                conteudo = xml_path.read_text(encoding="utf-8", errors="ignore")
                chave = extrair_chave_do_xml(conteudo)
                if chave:
                    chaves.add(chave)
                if "CANCELADA" in xml_path.parts:
                    if chave:
                        canceladas.add(chave)
            except OSError:
                continue

    pdf_local.update(carregar_pdfs_locais_marcados(pasta_empresa))
    return chaves, canceladas, pdf_local


def salvar_indice(
    pasta_empresa: Path,
    chaves: set[str],
    canceladas: set[str],
    pdf_local: set[str] | None = None,
) -> None:
    indice_path = pasta_empresa / ARQUIVO_INDICE
    payload: dict = {
        "chaves": sorted(chaves),
        "canceladas": sorted(canceladas),
    }
    if pdf_local is not None:
        payload["pdf_local"] = sorted(pdf_local)
    indice_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def eh_evento_cancelamento(
    xml: str,
    tipo_evento: str | int | None = None,
) -> bool:
    if tipo_evento is not None:
        cod = str(tipo_evento).lower().lstrip("e")
        if cod == "101101":
            return True
    xml_lower = xml.lower()
    return "e101101" in xml_lower or ">101101<" in xml_lower


def localizar_arquivo_nfse_existente(
    chave: str,
    pasta_empresa: Path,
) -> tuple[Path, str] | None:
    """Retorna (pasta, nome_base) de um XML da NFSe ja salvo."""
    for sub in ("Emitidas", "Tomadas"):
        pasta_tipo = pasta_empresa / sub
        if not pasta_tipo.exists():
            continue
        for xml_path in pasta_tipo.rglob("*.xml"):
            if SUFIXO_EVENTO_CANCELAMENTO in xml_path.stem:
                continue
            try:
                conteudo = xml_path.read_text(encoding="utf-8", errors="ignore")
            except OSError:
                continue
            if extrair_chave_do_xml(conteudo) == chave:
                return xml_path.parent, xml_path.stem
    return None


def salvar_eventos_cancelamento(
    eventos: list[EventoCancelamento],
    notas_por_chave: dict[str, NotaFiltrada],
    pasta_empresa: Path,
    log_fn=print,
) -> None:
    """Salva XML de cancelamento na mesma pasta da NFSe correspondente."""
    for evt in eventos:
        pasta_dest: Path | None = None
        nome_base: str | None = None
        nota = notas_por_chave.get(evt.chave)

        if nota:
            nota.situacao = "CANCELADA"

        existente = localizar_arquivo_nfse_existente(evt.chave, pasta_empresa)
        if existente:
            pasta_dest, nome_base = existente
        elif nota:
            pasta_tipo = pasta_empresa / (
                "Emitidas" if nota.tipo == "emitidas" else "Tomadas"
            )
            pasta_dest = (
                pasta_tipo
                / competencia_para_pasta(nota.competencia)
                / "CANCELADA"
            )
            nome_base = construir_nome_arquivo(nota)
        else:
            pasta_dest = pasta_empresa / "Emitidas" / "SemCompetencia" / "CANCELADA"
            nome_base = f"NFSE_{evt.chave[-8:]}"

        pasta_dest.mkdir(parents=True, exist_ok=True)
        evt_path = pasta_dest / f"{nome_base}{SUFIXO_EVENTO_CANCELAMENTO}.xml"
        evt_path.write_text(evt.xml, encoding="utf-8")
        log_fn(f"  Evento salvo: {evt_path.name}")


def chave_nfse_do_evento(xml: str, chave_item: str) -> str | None:
    for tag in ("chNFSe", "chNFe", "ChaveAcesso"):
        m = re.search(
            rf"<(?:\w+:)?{tag}>(\d{{50}})</(?:\w+:)?{tag}>",
            xml,
            re.IGNORECASE,
        )
        if m:
            return m.group(1)
    if chave_item and len(chave_item) == 50:
        return chave_item
    return None


def requisitar_adn_json(
    client,
    url: str,
    params: dict | None = None,
    tentativas: int = DFE_TENTATIVAS_PADRAO,
    intervalo_seg: float = DFE_INTERVALO_SEG_PADRAO,
    log_fn=print,
):
    """GET ADN com retentativas para 429/5xx."""
    import httpx

    ultimo_status = 0
    ultimo_erro = ""

    for tentativa in range(1, tentativas + 1):
        try:
            with client._get_client() as http:
                response = http.get(
                    url,
                    params=params,
                    headers={"Accept": "application/json"},
                )

            if response.status_code == 404:
                return response

            if response.status_code in (429, 500, 502, 503, 504):
                ultimo_status = response.status_code
                log_fn(
                    f"      ADN HTTP {response.status_code} "
                    f"(tentativa {tentativa}/{tentativas})"
                )
                if tentativa < tentativas:
                    time.sleep(intervalo_seg * tentativa)
                continue

            if response.status_code >= 400:
                raise RuntimeError(
                    f"Erro ADN HTTP {response.status_code}: {response.text[:500]}"
                )

            return response

        except httpx.RequestError as e:
            ultimo_erro = str(e)
            log_fn(
                f"      ADN rede: {e} (tentativa {tentativa}/{tentativas})"
            )
            if tentativa < tentativas:
                time.sleep(intervalo_seg * tentativa)

    if ultimo_status:
        raise RuntimeError(
            f"Erro ADN DFe HTTP {ultimo_status} apos {tentativas} tentativas."
        )
    raise RuntimeError(
        f"Erro ADN DFe apos {tentativas} tentativas: {ultimo_erro or 'desconhecido'}"
    )


def decode_xml_gzip_b64(value: str | None) -> str | None:
    if not value:
        return None
    try:
        return gzip.decompress(base64.b64decode(value)).decode("utf-8")
    except (OSError, ValueError):
        try:
            texto = base64.b64decode(value).decode("utf-8")
            return texto if texto.lstrip().startswith("<") else None
        except ValueError:
            return None


def extrair_dados_nfse(xml: str, cnpj_empresa: str) -> NotaFiltrada | None:
    from pynfse_nacional.pdf_generator import parse_nfse_xml

    try:
        dados = parse_nfse_xml(xml)
    except Exception:
        return None

    cnpj_empresa = re.sub(r"\D", "", cnpj_empresa)
    emit_cnpj = re.sub(r"\D", "", dados.emit_cnpj or "")
    toma_cnpj = re.sub(r"\D", "", dados.toma_cnpj or "")

    if emit_cnpj == cnpj_empresa:
        tipo = "emitidas"
        nome = dados.toma_nome or "SEM TOMADOR"
        doc = dados.toma_cnpj or dados.toma_cpf or ""
    elif toma_cnpj == cnpj_empresa:
        tipo = "tomadas"
        nome = dados.emit_nome or "SEM PRESTADOR"
        doc = dados.emit_cnpj or dados.emit_cpf or ""
    else:
        return None

    valor = 0.0
    if dados.valor_servico:
        try:
            valor = float(str(dados.valor_servico).replace(",", "."))
        except ValueError:
            valor = 0.0

    comp = competencia_para_exibicao(dados.competencia or "")
    chave = dados.chave_acesso or extrair_chave_do_xml(xml) or ""

    return NotaFiltrada(
        chave=chave,
        nsu=0,
        tipo=tipo,
        numero=dados.numero_nfse or "",
        competencia=comp,
        data_emissao=dados.data_hora_emissao or dados.data_hora_dps or "",
        situacao=normalizar_situacao("AUTORIZADA"),
        valor=valor,
        nome_contraparte=nome,
        documento_contraparte=doc,
        xml=xml,
    )


def sincronizar_dfe(
    client,
    cnpj: str,
    nsu_inicial: int = 0,
    max_paginas: int = 500,
    pausa_seg: float = 0.3,
    dfe_tentativas: int = DFE_TENTATIVAS_PADRAO,
    dfe_intervalo_seg: float = DFE_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> Iterator[DocumentoDfe]:
    adn_base = ADN_URLS.get(
        "producao" if client.ambiente.value == "producao" else "homologacao",
        ADN_URLS["producao"],
    )
    nsu_atual = nsu_inicial
    pagina = 0

    while pagina < max_paginas:
        pagina += 1
        url = f"{adn_base}/contribuintes/DFe/{nsu_atual}"
        params = {"cnpjConsulta": cnpj, "lote": "true"}

        response = requisitar_adn_json(
            client,
            url,
            params=params,
            tentativas=dfe_tentativas,
            intervalo_seg=dfe_intervalo_seg,
            log_fn=log_fn,
        )

        if response.status_code == 404:
            log_fn(f"  NSU {nsu_atual}: sem mais documentos (404).")
            break

        data = response.json()
        status = data.get("StatusProcessamento", "")
        lote = data.get("LoteDFe") or []
        ult_nsu_resp = data.get("UltimoNSU") or data.get("ultNSU")
        max_nsu = data.get("MaxNSU") or data.get("maxNSU")

        log_fn(
            f"  Pagina {pagina}: NSU {nsu_atual} -> {len(lote)} docs | "
            f"status={status} | ultNSU={ult_nsu_resp} | maxNSU={max_nsu}"
        )

        if not lote:
            if status == STATUS_SEM_DOCS:
                break
            if ult_nsu_resp and int(ult_nsu_resp) == nsu_atual:
                break
            break

        maior_nsu_lote = nsu_atual
        for item in lote:
            nsu_raw = item.get("NSU") or item.get("nsu")
            if nsu_raw is None:
                continue
            nsu = int(nsu_raw)
            if nsu > maior_nsu_lote:
                maior_nsu_lote = nsu

            xml = decode_xml_gzip_b64(item.get("ArquivoXml") or item.get("arquivoXml"))
            if not xml:
                continue

            tipo_doc = item.get("TipoDocumento") or item.get("tipoDocumento")
            tipo_evt = item.get("TipoEvento") or item.get("tipoEvento")
            chave = item.get("ChaveAcesso") or item.get("chaveAcesso") or ""

            yield DocumentoDfe(
                nsu=nsu,
                chave=chave,
                xml=xml,
                tipo_documento=tipo_doc,
                tipo_evento=tipo_evt,
            )

        if maior_nsu_lote > nsu_atual:
            nsu_atual = maior_nsu_lote
        elif ult_nsu_resp:
            nsu_atual = int(ult_nsu_resp)
        else:
            break

        if status == STATUS_SEM_DOCS:
            break
        if max_nsu and ult_nsu_resp and int(ult_nsu_resp) >= int(max_nsu):
            break

        time.sleep(pausa_seg)


def baixar_pdf_oficial(
    client,
    chave: str,
    tentativas: int = PDF_TENTATIVAS_PADRAO,
    intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> bytes | None:
    """Tenta baixar DANFSe oficial com retentativas e pausa entre chamadas."""
    from pynfse_nacional.exceptions import NFSeAPIError

    for tentativa in range(1, tentativas + 1):
        try:
            pdf_bytes = client.download_danfse(chave)
            if pdf_bytes and len(pdf_bytes) >= PDF_MIN_BYTES:
                return pdf_bytes
            log_fn(
                f"      PDF oficial NF: resposta vazia "
                f"(tentativa {tentativa}/{tentativas})"
            )
        except NFSeAPIError as e:
            codigo = getattr(e, "status_code", "?")
            log_fn(
                f"      PDF oficial NF: HTTP {codigo} "
                f"(tentativa {tentativa}/{tentativas})"
            )
        except Exception as e:
            log_fn(
                f"      PDF oficial NF: {e} "
                f"(tentativa {tentativa}/{tentativas})"
            )

        if tentativa < tentativas:
            time.sleep(intervalo_seg)

    return None


def salvar_pdf_nota(
    client,
    chave: str,
    xml: str,
    pdf_path: Path,
    pdf_local: set[str],
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> str | None:
    """Baixa PDF oficial ou gera local. Retorna origem: oficial|local|None."""
    from DANFSE import gerar_danfse_melhorado

    pdf_bytes = baixar_pdf_oficial(
        client,
        chave,
        tentativas=pdf_tentativas,
        intervalo_seg=pdf_intervalo_seg,
        log_fn=log_fn,
    )
    if pdf_bytes:
        pdf_path.write_bytes(pdf_bytes)
        desmarcar_pdf_local(pdf_path)
        pdf_local.discard(chave)
        return "oficial"

    time.sleep(pdf_intervalo_seg)
    gerar_danfse_melhorado(xml, output_path=str(pdf_path))
    marcar_pdf_local(pdf_path)
    pdf_local.add(chave)
    log_fn("      PDF local gerado (fallback com retencoes)")
    return "local"


def tentar_atualizar_pdf_local(
    client,
    chave: str,
    pasta_empresa: Path,
    pdf_local: set[str],
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> tuple[bool, str | None]:
    """Tenta substituir PDF local pelo oficial. Retorna (atualizou, origem)."""
    existente = localizar_arquivo_nfse_existente(chave, pasta_empresa)
    if not existente:
        pdf_local.discard(chave)
        return False, None

    pasta_dest, nome_base = existente
    pdf_path = pasta_dest / f"{nome_base}.pdf"
    xml_path = pasta_dest / f"{nome_base}.xml"
    if not pdf_path.exists() or not xml_path.exists():
        pdf_local.discard(chave)
        return False, None

    if not pdf_marcado_como_local(pdf_path) and chave not in pdf_local:
        return False, None

    log_fn(f"    Retry PDF local NF ...{chave[-8:]}")
    try:
        xml = xml_path.read_text(encoding="utf-8")
    except OSError as e:
        log_fn(f"      ERRO ao ler XML: {e}")
        return False, None

    origem = salvar_pdf_nota(
        client,
        chave,
        xml,
        pdf_path,
        pdf_local,
        pdf_tentativas=pdf_tentativas,
        pdf_intervalo_seg=pdf_intervalo_seg,
        log_fn=log_fn,
    )
    if origem == "oficial":
        log_fn("      PDF atualizado para oficial")
        return True, origem
    return False, origem


def reprocessar_pdfs_locais_pendentes(
    client,
    pasta_empresa: Path,
    pdf_local: set[str],
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> int:
    """Varre chaves com PDF local e tenta baixar o oficial."""
    if not pdf_local:
        return 0

    pendentes = sorted(pdf_local)
    log_fn(f"\nRetry PDF local: {len(pendentes)} pendente(s)...")
    atualizados = 0
    for chave in pendentes:
        if chave not in pdf_local:
            continue
        atualizou, origem = tentar_atualizar_pdf_local(
            client,
            chave,
            pasta_empresa,
            pdf_local,
            pdf_tentativas=pdf_tentativas,
            pdf_intervalo_seg=pdf_intervalo_seg,
            log_fn=log_fn,
        )
        if atualizou:
            atualizados += 1
        if pdf_intervalo_seg > 0:
            time.sleep(pdf_intervalo_seg)
    return atualizados


def salvar_nota(
    client,
    nota: NotaFiltrada,
    pasta_tipo: Path,
    indice_chaves: set[str],
    canceladas: set[str],
    pdf_local: set[str],
    forcar: bool,
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> tuple[str, str | None]:
    """
    Salva XML + PDF.
    Retorna (status, origem_pdf) onde status = nova|existente|pdf_atualizado|erro
    e origem_pdf = oficial|local|None.
    """
    if not nota.chave or len(nota.chave) != 50:
        return "erro", None

    reprocessar = nota.chave in canceladas
    if not forcar and nota.chave in indice_chaves and not reprocessar:
        if nota.chave in pdf_local:
            atualizou, origem = tentar_atualizar_pdf_local(
                client,
                nota.chave,
                pasta_tipo.parent,
                pdf_local,
                pdf_tentativas=pdf_tentativas,
                pdf_intervalo_seg=pdf_intervalo_seg,
                log_fn=log_fn,
            )
            if atualizou:
                return "pdf_atualizado", origem
        return "existente", None

    if reprocessar:
        nota.situacao = "CANCELADA"

    pasta_comp = competencia_para_pasta(nota.competencia)
    pasta_situacao = pasta_tipo / pasta_comp / nota.situacao
    pasta_situacao.mkdir(parents=True, exist_ok=True)

    nome_base = construir_nome_arquivo(nota)
    xml_path = pasta_situacao / f"{nome_base}.xml"
    pdf_path = pasta_situacao / f"{nome_base}.pdf"

    try:
        xml_path.write_text(nota.xml, encoding="utf-8")

        origem_pdf: str | None = None
        if not pdf_path.exists() or forcar or pdf_marcado_como_local(pdf_path):
            origem_pdf = salvar_pdf_nota(
                client,
                nota.chave,
                nota.xml,
                pdf_path,
                pdf_local,
                pdf_tentativas=pdf_tentativas,
                pdf_intervalo_seg=pdf_intervalo_seg,
                log_fn=log_fn,
            )

        indice_chaves.add(nota.chave)
        origem_txt = f" | PDF {origem_pdf}" if origem_pdf else ""
        log_fn(
            f"    NOVA NF {nota.numero} | comp {nota.competencia} | "
            f"{nota.documento_contraparte} | R$ {nota.valor:,.2f}{origem_txt}"
        )
        return "nova", origem_pdf
    except Exception as e:
        log_fn(f"    ERRO NF {nota.numero}: {e}")
        return "erro", None


def processar_empresa(
    cert: Path,
    senha: str,
    pasta_saida: Path,
    ambiente: str,
    nsu_inicial: int,
    max_paginas: int,
    filtro_mes: int | None,
    filtro_ano: int | None,
    filtro_emissao: FiltroPeriodoEmissao,
    forcar: bool,
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    dfe_tentativas: int = DFE_TENTATIVAS_PADRAO,
    dfe_intervalo_seg: float = DFE_INTERVALO_SEG_PADRAO,
    gerar_excel: bool = True,
    log_fn=print,
) -> ResumoLote:
    from pynfse_nacional import NFSeClient

    resumo = ResumoLote()
    cnpj = extrair_cnpj_do_certificado(cert, senha)
    nome_empresa = limpar_nome_pasta(nome_empresa_do_certificado(cert))
    pasta_empresa = pasta_saida / nome_empresa
    pasta_empresa.mkdir(parents=True, exist_ok=True)

    indice_chaves, canceladas, pdf_local = carregar_indice(pasta_empresa)
    partes_modo = ["todas as competencias da caixa postal"]
    if filtro_mes and filtro_ano:
        partes_modo.append(f"competencia {filtro_mes:02d}/{filtro_ano}")
    if filtro_emissao.ativo():
        partes_modo.append(filtro_emissao.descricao())
    modo = " | ".join(partes_modo)

    log_fn("=" * 60)
    log_fn(f"Empresa    : {nome_empresa}")
    log_fn(f"CNPJ       : {cnpj}")
    log_fn(f"Certificado: {cert.name}")
    log_fn(f"Modo       : {modo}")
    log_fn(
        f"Chaves ja na pasta: {len(indice_chaves)} | Canceladas: {len(canceladas)} "
        f"| PDF local pendente: {len(pdf_local)}"
    )
    log_fn(f"Pasta      : {pasta_empresa}")
    log_fn("=" * 60)

    client = NFSeClient(
        cert_path=str(cert),
        cert_password=senha,
        ambiente=ambiente,
        timeout=120.0,
    )

    log_fn("\n[1/2] Sincronizando DFe (API ADN)...")
    notas_por_chave: dict[str, NotaFiltrada] = {}
    eventos_cancelamento: list[EventoCancelamento] = []

    try:
        for doc in sincronizar_dfe(
            client,
            cnpj=cnpj,
            nsu_inicial=nsu_inicial,
            max_paginas=max_paginas,
            dfe_tentativas=dfe_tentativas,
            dfe_intervalo_seg=dfe_intervalo_seg,
            log_fn=log_fn,
        ):
            resumo.total_dfe += 1

            is_evento = (
                doc.tipo_documento in TIPOS_EVENTO
                or "infEvento" in doc.xml
                or "<evento" in doc.xml.lower()
            )

            if is_evento:
                resumo.eventos_lidos += 1
                if eh_evento_cancelamento(doc.xml, doc.tipo_evento):
                    chave_cancel = chave_nfse_do_evento(doc.xml, doc.chave)
                    if chave_cancel:
                        if chave_cancel not in canceladas:
                            resumo.cancelamentos_detectados += 1
                            log_fn(
                                f"  CANCELAMENTO detectado: NF chave "
                                f"...{chave_cancel[-8:]} (NSU {doc.nsu})"
                            )
                        canceladas.add(chave_cancel)
                        eventos_cancelamento.append(
                            EventoCancelamento(
                                chave=chave_cancel,
                                xml=doc.xml,
                                nsu=doc.nsu,
                            )
                        )
                continue

            if doc.tipo_documento is not None and doc.tipo_documento not in TIPOS_NFSE:
                resumo.ignoradas_tipo += 1
                continue

            if "infNFSe" not in doc.xml:
                resumo.ignoradas_tipo += 1
                continue

            resumo.nfse_lidas += 1
            nota = extrair_dados_nfse(doc.xml, cnpj)
            if nota is None:
                continue

            nota.nsu = doc.nsu
            if not nota.chave and doc.chave:
                nota.chave = doc.chave

            if not nota.chave or len(nota.chave) != 50:
                resumo.ignoradas_sem_chave += 1
                continue

            if filtro_mes and filtro_ano:
                if not competencia_coincide(nota.competencia, filtro_mes, filtro_ano):
                    resumo.ignoradas_competencia += 1
                    continue

            if not filtro_emissao.contem(nota.data_emissao):
                resumo.ignoradas_emissao += 1
                continue

            if nota.chave in canceladas:
                nota.situacao = "CANCELADA"

            notas_por_chave[nota.chave] = nota

    except Exception as e:
        resumo.erros.append(str(e))
        log_fn(f"  ERRO na sincronizacao: {e}")
        return resumo

    if eventos_cancelamento:
        log_fn(
            f"\nSalvando {len(eventos_cancelamento)} evento(s) de cancelamento "
            f"(mesma pasta da NFSe)..."
        )
        salvar_eventos_cancelamento(
            eventos_cancelamento,
            notas_por_chave,
            pasta_empresa,
            log_fn,
        )

    if resumo.ignoradas_emissao or resumo.ignoradas_competencia:
        log_fn(
            f"  Ignoradas no filtro: {resumo.ignoradas_emissao} por emissao, "
            f"{resumo.ignoradas_competencia} por competencia"
        )

    log_fn(
        f"\n[2/2] Processando {len(notas_por_chave)} NFSe "
        f"({resumo.ja_existentes} serao puladas se ja existirem)..."
    )

    emitidas = [n for n in notas_por_chave.values() if n.tipo == "emitidas"]
    tomadas = [n for n in notas_por_chave.values() if n.tipo == "tomadas"]

    def _processar_lista(notas: list[NotaFiltrada], pasta_tipo: Path, label: str) -> None:
        if not notas:
            return
        log_fn(f"  {label} ({len(notas)}):")
        for nota in notas:
            status, origem = salvar_nota(
                client,
                nota,
                pasta_tipo,
                indice_chaves,
                canceladas,
                pdf_local,
                forcar,
                pdf_tentativas=pdf_tentativas,
                pdf_intervalo_seg=pdf_intervalo_seg,
                log_fn=log_fn,
            )
            if status == "nova":
                if label.startswith("Emitidas"):
                    resumo.emitidas_novas += 1
                else:
                    resumo.tomadas_novas += 1
                comp_pasta = competencia_para_pasta(nota.competencia)
                resumo.competencias_novas[comp_pasta] = (
                    resumo.competencias_novas.get(comp_pasta, 0) + 1
                )
                if origem == "oficial":
                    resumo.pdf_oficial += 1
                elif origem == "local":
                    resumo.pdf_local += 1
                elif origem is None:
                    resumo.pdf_falhou += 1
            elif status == "pdf_atualizado":
                resumo.pdf_atualizados += 1
                resumo.ja_existentes += 1
            elif status == "existente":
                resumo.ja_existentes += 1
            else:
                resumo.erros.append(f"{label.lower()} NF {nota.numero}")

    _processar_lista(emitidas, pasta_empresa / "Emitidas", "Emitidas")
    _processar_lista(tomadas, pasta_empresa / "Tomadas", "Tomadas")

    resumo.pdf_atualizados += reprocessar_pdfs_locais_pendentes(
        client,
        pasta_empresa,
        pdf_local,
        pdf_tentativas=pdf_tentativas,
        pdf_intervalo_seg=pdf_intervalo_seg,
        log_fn=log_fn,
    )

    salvar_indice(pasta_empresa, indice_chaves, canceladas, pdf_local)

    log_fn(
        f"\nResumo: {resumo.emitidas_novas} emitidas novas, "
        f"{resumo.tomadas_novas} tomadas novas, "
        f"{resumo.ja_existentes} ja existentes (puladas) | "
        f"PDF oficial {resumo.pdf_oficial}, local {resumo.pdf_local}, "
        f"atualizados {resumo.pdf_atualizados} | "
        f"Eventos {resumo.eventos_lidos}, cancelamentos {resumo.cancelamentos_detectados}"
    )
    if resumo.competencias_novas:
        log_fn("  Competencias com notas novas:")
        for comp, qtd in sorted(resumo.competencias_novas.items()):
            log_fn(f"    {comp}: {qtd}")

    if gerar_excel:
        log_fn("\nPlanilhas Excel (todos os XMLs da pasta):")
        try:
            from PLANILHA import gerar_planilhas_empresa

            gerar_planilhas_empresa(pasta_empresa, nome_empresa, log_fn)
        except ImportError as e:
            log_fn(f"  Excel nao gerado (dependencia): {e}")
            resumo.erros.append("excel: pandas/xlsxwriter nao instalados")
        except Exception as e:
            log_fn(f"  ERRO ao gerar Excel: {e}")
            resumo.erros.append(f"excel: {e}")

    return resumo


def processar_somente_retry_pdf_local(
    cert: Path,
    senha: str,
    pasta_saida: Path,
    ambiente: str,
    pdf_tentativas: int = PDF_TENTATIVAS_PADRAO,
    pdf_intervalo_seg: float = PDF_INTERVALO_SEG_PADRAO,
    log_fn=print,
) -> ResumoLote:
    """Passada leve: so tenta substituir PDFs locais pelo oficial (sem ADN DFe)."""
    from pynfse_nacional import NFSeClient

    resumo = ResumoLote()
    nome_empresa = limpar_nome_pasta(nome_empresa_do_certificado(cert))
    pasta_empresa = pasta_saida / nome_empresa
    if not pasta_empresa.exists():
        log_fn(f"Pasta nao encontrada: {pasta_empresa}")
        return resumo

    indice_chaves, canceladas, pdf_local = carregar_indice(pasta_empresa)
    if not pdf_local:
        log_fn(f"{nome_empresa}: nenhum PDF local pendente.")
        return resumo

    log_fn("=" * 60)
    log_fn(f"Retry PDF local — {nome_empresa}")
    log_fn(f"Pendentes: {len(pdf_local)} (sem sincronizar ADN)")
    log_fn("=" * 60)

    client = NFSeClient(
        cert_path=str(cert),
        cert_password=senha,
        ambiente=ambiente,
        timeout=120.0,
    )
    resumo.pdf_atualizados = reprocessar_pdfs_locais_pendentes(
        client,
        pasta_empresa,
        pdf_local,
        pdf_tentativas=pdf_tentativas,
        pdf_intervalo_seg=pdf_intervalo_seg,
        log_fn=log_fn,
    )
    salvar_indice(pasta_empresa, indice_chaves, canceladas, pdf_local)
    log_fn(f"\nPDFs atualizados para oficial: {resumo.pdf_atualizados}")
    return resumo


def parse_args():
    parser = argparse.ArgumentParser(
        description="Download em lote de NFSe via API ADN (NFSe Nacional)"
    )
    parser.add_argument("--cert", help="Caminho do .pfx/.p12")
    parser.add_argument("--senha", help="Senha do certificado")
    parser.add_argument(
        "--competencia",
        help="Opcional: filtrar apenas MM/AAAA (backfill). Sem isso, processa tudo.",
    )
    parser.add_argument("--mes", type=int, help="Mes do filtro opcional (1-12)")
    parser.add_argument("--ano", type=int, help="Ano do filtro opcional")
    parser.add_argument(
        "--emissao-de",
        help="Filtro emissao: data inicial DD/MM/AAAA (sobrescreve PERIODO_EMISSAO_DE)",
    )
    parser.add_argument(
        "--emissao-ate",
        help="Filtro emissao: data final DD/MM/AAAA (sobrescreve PERIODO_EMISSAO_ATE)",
    )
    parser.add_argument(
        "--sem-filtro-emissao",
        action="store_true",
        help="Ignora filtro de periodo de emissao (processa tudo)",
    )
    parser.add_argument(
        "--ambiente",
        choices=["producao", "homologacao"],
        default="producao",
    )
    parser.add_argument("--saida", default=str(PASTA_SAIDA_PADRAO))
    parser.add_argument("--nsu-inicial", type=int, default=0)
    parser.add_argument("--max-paginas", type=int, default=500)
    parser.add_argument(
        "--forcar",
        action="store_true",
        help="Rebaixa mesmo se a chave ja existir na pasta",
    )
    parser.add_argument(
        "--pdf-tentativas",
        type=int,
        default=PDF_TENTATIVAS_PADRAO,
        help="Tentativas de download do PDF oficial por nota (padrao: 3)",
    )
    parser.add_argument(
        "--pdf-intervalo",
        type=float,
        default=PDF_INTERVALO_SEG_PADRAO,
        help="Segundos entre tentativas de PDF oficial (padrao: 1.0)",
    )
    parser.add_argument(
        "--sem-excel",
        action="store_true",
        help="Nao gera planilhas Excel ao final",
    )
    parser.add_argument(
        "--dfe-tentativas",
        type=int,
        default=DFE_TENTATIVAS_PADRAO,
        help="Tentativas por pagina ADN DFe (padrao: 3)",
    )
    parser.add_argument(
        "--dfe-intervalo",
        type=float,
        default=DFE_INTERVALO_SEG_PADRAO,
        help="Segundos entre retentativas ADN DFe (padrao: 2.0)",
    )
    parser.add_argument(
        "--empresa-intervalo",
        type=float,
        default=EMPRESA_INTERVALO_SEG_PADRAO,
        help="Pausa entre certificados/empresas (padrao: 5.0)",
    )
    parser.add_argument(
        "--somente-retry-pdf-local",
        action="store_true",
        help="So tenta atualizar PDFs locais para o oficial (sem ADN DFe)",
    )
    return parser.parse_args()


def resolver_filtro_competencia(args) -> tuple[int | None, int | None]:
    if args.competencia:
        m = re.match(r"^(\d{1,2})\s*/\s*(\d{4})$", args.competencia.strip())
        if not m:
            raise ValueError(f"Competencia invalida: {args.competencia}")
        return int(m.group(1)), int(m.group(2))
    if args.mes and args.ano:
        return args.mes, args.ano
    return None, None


def escolher_certificados(args) -> list[Path]:
    if args.cert:
        caminho = Path(args.cert)
        if not caminho.is_absolute():
            caminho = BASE_DIR / caminho
        if not caminho.exists():
            raise FileNotFoundError(f"Certificado nao encontrado: {caminho}")
        return [caminho]

    certs = listar_certificados(PASTA_CERTIFICADOS)
    if not certs:
        raise FileNotFoundError(
            f"Nenhum .pfx/.p12 em {PASTA_CERTIFICADOS}. "
            "Coloque certificados na pasta ou use --cert."
        )
    return certs


def main() -> int:
    args = parse_args()

    try:
        filtro_mes, filtro_ano = resolver_filtro_competencia(args)
        filtro_emissao = resolver_filtro_emissao(args)
        certs = escolher_certificados(args)
    except Exception as e:
        print(f"Erro: {e}")
        return 1

    pasta_saida = Path(args.saida)
    total_emitidas = 0
    total_tomadas = 0
    total_existentes = 0
    total_pdf_oficial = 0
    total_pdf_local = 0
    total_pdf_atualizados = 0
    falhas = 0

    print()
    if args.somente_retry_pdf_local:
        print("NFSe ADN — retry PDF local (passada leve, sem ADN DFe)")
    else:
        print("NFSe ADN — download em lote via API (sem portal web)")
    filtros = []
    if filtro_mes and filtro_ano:
        filtros.append(f"competencia {filtro_mes:02d}/{filtro_ano}")
    if filtro_emissao.ativo():
        filtros.append(filtro_emissao.descricao())
    print(f"Filtro     : {' | '.join(filtros) if filtros else 'nenhum (processa tudo)'}")
    print(f"Saida      : {pasta_saida}")
    print(f"Empresas   : {len(certs)}")
    for i, cert in enumerate(certs, 1):
        print(f"  [{i}] {cert.name}")
    print()

    for idx_cert, cert in enumerate(certs):
        if idx_cert > 0 and args.empresa_intervalo > 0:
            print(
                f"Pausa {args.empresa_intervalo:.0f}s antes da proxima empresa "
                f"(evitar HTTP 429)..."
            )
            time.sleep(args.empresa_intervalo)

        senha = args.senha or extrair_senha(cert)
        try:
            if args.somente_retry_pdf_local:
                resumo = processar_somente_retry_pdf_local(
                    cert=cert,
                    senha=senha,
                    pasta_saida=pasta_saida,
                    ambiente=args.ambiente,
                    pdf_tentativas=args.pdf_tentativas,
                    pdf_intervalo_seg=args.pdf_intervalo,
                )
            else:
                resumo = processar_empresa(
                    cert=cert,
                    senha=senha,
                    pasta_saida=pasta_saida,
                    ambiente=args.ambiente,
                    nsu_inicial=args.nsu_inicial,
                    max_paginas=args.max_paginas,
                    filtro_mes=filtro_mes,
                    filtro_ano=filtro_ano,
                    filtro_emissao=filtro_emissao,
                    forcar=args.forcar,
                    pdf_tentativas=args.pdf_tentativas,
                    pdf_intervalo_seg=args.pdf_intervalo,
                    dfe_tentativas=args.dfe_tentativas,
                    dfe_intervalo_seg=args.dfe_intervalo,
                    gerar_excel=not args.sem_excel,
                )
            total_emitidas += resumo.emitidas_novas
            total_tomadas += resumo.tomadas_novas
            total_existentes += resumo.ja_existentes
            total_pdf_oficial += resumo.pdf_oficial
            total_pdf_local += resumo.pdf_local
            total_pdf_atualizados += resumo.pdf_atualizados
            if resumo.erros:
                falhas += 1
        except Exception as e:
            print(f"ERRO em {cert.name}: {e}")
            falhas += 1
        print()

    print("=" * 60)
    print("RESUMO FINAL")
    print(f"  Emitidas novas : {total_emitidas}")
    print(f"  Tomadas novas  : {total_tomadas}")
    print(f"  Ja existentes  : {total_existentes}")
    print(f"  PDF oficial    : {total_pdf_oficial}")
    print(f"  PDF local      : {total_pdf_local}")
    print(f"  PDF atualizados: {total_pdf_atualizados}")
    print(f"  Falhas         : {falhas}")
    print("=" * 60)

    return 0


if __name__ == "__main__":
    sys.exit(main())
