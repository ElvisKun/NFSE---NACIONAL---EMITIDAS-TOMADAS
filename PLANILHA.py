"""
Exportação de planilhas Excel a partir dos XMLs de NFSe salvos.

Consolida notas emitidas e tomadas com retenções e totais lidos diretamente
do XML, incluindo colunas fiscais ausentes no portal web.
"""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Literal

from DANFSE import _tag_valor, enriquecer_nfse_data
from pynfse_nacional.pdf_generator import parse_nfse_xml


def _parse_data(valor: str) -> datetime | None:
    if not valor:
        return None
    valor = valor.strip()
    for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(valor[:19] if " " in fmt else valor[:10], fmt)
        except ValueError:
            continue
    return None


def _parse_moeda(valor: str | float | None) -> float | None:
    if valor is None or valor == "":
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).replace("R$", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


COLUNAS_EMITIDAS = [
    "Data Emissão",
    "CNPJ/CPF Tomador",
    "Tomador",
    "Nº NFSe",
    "Competência",
    "Valor Bruto (R$)",
    "Situação",
    "Chave de Acesso",
    "Valor Líquido (R$)",
    "ISSQN Apurado (R$)",
    "Alíquota ISS (%)",
    "ISS Retido",
    "IRRF Retido (R$)",
    "CSLL Retida (R$)",
    "PIS Retido (R$)",
    "COFINS Retida (R$)",
    "INSS/CP Retido (R$)",
    "Total Trib. Federal (R$)",
    "Total Retenções (R$)",
    "Descrição do Serviço",
    "Município",
]

COLUNAS_TOMADAS = [
    "Data Emissão",
    "CNPJ/CPF Prestador",
    "Prestador",
    "Nº NFSe",
    "Competência",
    "Valor Bruto (R$)",
    "Situação",
    "Chave de Acesso",
    "Valor Líquido (R$)",
    "ISSQN Apurado (R$)",
    "Alíquota ISS (%)",
    "ISS Retido",
    "IRRF Retido (R$)",
    "CSLL Retida (R$)",
    "PIS Retido (R$)",
    "COFINS Retida (R$)",
    "INSS/CP Retido (R$)",
    "Total Trib. Federal (R$)",
    "Total Retenções (R$)",
    "Descrição do Serviço",
    "Município",
]

COLUNAS_MOEDA = {
    "Valor Bruto (R$)",
    "Valor Líquido (R$)",
    "ISSQN Apurado (R$)",
    "Alíquota ISS (%)",
    "IRRF Retido (R$)",
    "CSLL Retida (R$)",
    "PIS Retido (R$)",
    "COFINS Retida (R$)",
    "INSS/CP Retido (R$)",
    "Total Trib. Federal (R$)",
    "Total Retenções (R$)",
}

COLUNAS_CENTRO = {
    "CNPJ/CPF Tomador",
    "CNPJ/CPF Prestador",
    "Nº NFSe",
    "Competência",
    "Situação",
    "ISS Retido",
}


def _extrair_retencoes(xml: str) -> dict:
    """Lê retenções do XML (PIS/COFINS podem vir em vPis/vCofins quando retidos)."""
    tp_ret_pc = _tag_valor(xml, "tpRetPisCofins")
    v_ret_pis = _parse_moeda(_tag_valor(xml, "vRetPIS"))
    v_ret_cofins = _parse_moeda(_tag_valor(xml, "vRetCOFINS"))
    v_pis = _parse_moeda(_tag_valor(xml, "vPis"))
    v_cofins = _parse_moeda(_tag_valor(xml, "vCofins"))

    if tp_ret_pc in ("1", "2", "3"):
        pis_retido = v_ret_pis if v_ret_pis is not None else v_pis
        cofins_retido = v_ret_cofins if v_ret_cofins is not None else v_cofins
    else:
        pis_retido = v_ret_pis
        cofins_retido = v_ret_cofins

    v_ret_irrf = _parse_moeda(_tag_valor(xml, "vRetIRRF"))
    v_ret_csll = _parse_moeda(_tag_valor(xml, "vRetCSLL"))
    v_ret_cp = _parse_moeda(_tag_valor(xml, "vRetCP"))

    tp_ret_iss = _tag_valor(xml, "tpRetISSQN")
    v_iss_retido = None
    if tp_ret_iss in ("2", "3"):
        v_iss_retido = _parse_moeda(_tag_valor(xml, "vISSQN"))

    partes = [v_ret_irrf, v_ret_csll, v_ret_cp, pis_retido, cofins_retido, v_iss_retido]
    soma_partes = sum(x or 0 for x in partes)
    v_total_ret = _parse_moeda(_tag_valor(xml, "vTotalRet"))
    if v_total_ret is None and soma_partes:
        v_total_ret = soma_partes

    return {
        "IRRF Retido (R$)": v_ret_irrf,
        "CSLL Retida (R$)": v_ret_csll,
        "PIS Retido (R$)": pis_retido,
        "COFINS Retida (R$)": cofins_retido,
        "INSS/CP Retido (R$)": v_ret_cp,
        "ISS retido valor": v_iss_retido,
        "Total Retenções (R$)": v_total_ret,
        "Total Trib. Federal (R$)": _parse_moeda(_tag_valor(xml, "vTotTribFed")),
    }


def _situacao_do_xml(xml: str) -> str:
    c_stat = _tag_valor(xml, "cStat")
    if c_stat == "100":
        return "AUTORIZADA"
    if c_stat in ("101", "135"):
        return "CANCELADA"
    return "AUTORIZADA" if c_stat else "INDEFINIDA"


def _competencia_exibicao(comp_raw: str) -> str:
    s = str(comp_raw).strip()
    m = re.match(r"^(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})$", s)
    if m:
        return f"{int(m.group(2)):02d}/{m.group(3)}"
    m = re.match(r"^(\d{2})\.(\d{2})\.(\d{4})$", s)
    if m:
        return f"{m.group(2)}/{m.group(3)}"
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m:
        return f"{m.group(2)}/{m.group(1)}"
    m = re.match(r"^(\d{1,2})\s*/\s*(\d{4})$", s)
    if m:
        return f"{int(m.group(1)):02d}/{m.group(2)}"
    return s


def xml_para_linha(xml: str, tipo: Literal["emitidas", "tomadas"]) -> dict | None:
    try:
        dados = enriquecer_nfse_data(xml, parse_nfse_xml(xml))
    except Exception:
        return None

    chave = dados.chave_acesso or ""
    if len(chave) != 50:
        m = re.search(r'Id="NFS(\d{50})"', xml)
        chave = m.group(1) if m else ""

    if len(chave) != 50:
        return None

    contraparte = dados.toma_nome if tipo == "emitidas" else dados.emit_nome
    documento = ""
    if tipo == "emitidas":
        documento = dados.toma_cnpj or dados.toma_cpf or ""
    else:
        documento = dados.emit_cnpj or dados.emit_cpf or ""

    ret = _extrair_retencoes(xml)
    valor_bruto = _parse_moeda(dados.valor_servico)
    valor_liquido = _parse_moeda(dados.valor_liquido)
    total_ret = ret["Total Retenções (R$)"]

    if tipo == "emitidas":
        return {
            "Data Emissão": _parse_data(dados.data_hora_emissao or dados.data_hora_dps),
            "CNPJ/CPF Tomador": documento,
            "Tomador": contraparte or "",
            "Nº NFSe": dados.numero_nfse or "",
            "Competência": _competencia_exibicao(dados.competencia),
            "Valor Bruto (R$)": valor_bruto,
            "Situação": _situacao_do_xml(xml),
            "Chave de Acesso": chave,
            "Valor Líquido (R$)": valor_liquido,
            "ISSQN Apurado (R$)": _parse_moeda(dados.issqn_apurado),
            "Alíquota ISS (%)": _parse_moeda(dados.aliquota),
            "ISS Retido": dados.retencao_issqn or "",
            "IRRF Retido (R$)": ret["IRRF Retido (R$)"],
            "CSLL Retida (R$)": ret["CSLL Retida (R$)"],
            "PIS Retido (R$)": ret["PIS Retido (R$)"],
            "COFINS Retida (R$)": ret["COFINS Retida (R$)"],
            "INSS/CP Retido (R$)": ret["INSS/CP Retido (R$)"],
            "Total Trib. Federal (R$)": ret["Total Trib. Federal (R$)"],
            "Total Retenções (R$)": total_ret,
            "Descrição do Serviço": (dados.descricao_servico or dados.desc_trib_nac or "")[:200],
            "Município": dados.mun_incidencia or dados.local_prestacao or "",
        }

    return {
        "Data Emissão": _parse_data(dados.data_hora_emissao or dados.data_hora_dps),
        "CNPJ/CPF Prestador": documento,
        "Prestador": contraparte or "",
        "Nº NFSe": dados.numero_nfse or "",
        "Competência": _competencia_exibicao(dados.competencia),
        "Valor Bruto (R$)": valor_bruto,
        "Situação": _situacao_do_xml(xml),
        "Chave de Acesso": chave,
        "Valor Líquido (R$)": valor_liquido,
        "ISSQN Apurado (R$)": _parse_moeda(dados.issqn_apurado),
        "Alíquota ISS (%)": _parse_moeda(dados.aliquota),
        "ISS Retido": dados.retencao_issqn or "",
        "IRRF Retido (R$)": ret["IRRF Retido (R$)"],
        "CSLL Retida (R$)": ret["CSLL Retida (R$)"],
        "PIS Retido (R$)": ret["PIS Retido (R$)"],
        "COFINS Retida (R$)": ret["COFINS Retida (R$)"],
        "INSS/CP Retido (R$)": ret["INSS/CP Retido (R$)"],
        "Total Trib. Federal (R$)": ret["Total Trib. Federal (R$)"],
        "Total Retenções (R$)": total_ret,
        "Descrição do Serviço": (dados.descricao_servico or dados.desc_trib_nac or "")[:200],
        "Município": dados.mun_incidencia or dados.local_prestacao or "",
    }


def carregar_canceladas(pasta_empresa: Path) -> set[str]:
    indice_path = pasta_empresa / "_indice_chaves.json"
    if not indice_path.exists():
        return set()
    try:
        import json

        dados = json.loads(indice_path.read_text(encoding="utf-8"))
        return {
            ch for ch in dados.get("canceladas", [])
            if isinstance(ch, str) and len(ch) == 50
        }
    except (OSError, ValueError):
        return set()


def coletar_xmls_pasta(
    pasta_tipo: Path,
    tipo: Literal["emitidas", "tomadas"],
    canceladas: set[str] | None = None,
) -> list[dict]:
    linhas_por_chave: dict[str, dict] = {}
    if not pasta_tipo.exists():
        return []

    for xml_path in sorted(pasta_tipo.rglob("*.xml")):
        if "(EVENTO DE CANCELAMENTO)" in xml_path.stem:
            continue
        try:
            xml = xml_path.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        linha = xml_para_linha(xml, tipo)
        if linha and linha.get("Chave de Acesso"):
            if canceladas and linha["Chave de Acesso"] in canceladas:
                linha["Situação"] = "CANCELADA"
            linhas_por_chave[linha["Chave de Acesso"]] = linha

    linhas = list(linhas_por_chave.values())
    linhas.sort(
        key=lambda r: (
            r.get("Data Emissão") or datetime.min,
            str(r.get("Nº NFSe", "")),
        )
    )
    return linhas


def _valor_vazio(valor) -> bool:
    import pandas as pd

    if valor is None:
        return True
    try:
        return bool(pd.isna(valor))
    except (TypeError, ValueError):
        return False


def salvar_excel_formatado(linhas: list[dict], caminho_excel: Path, tipo: str) -> None:
    import pandas as pd

    colunas = COLUNAS_EMITIDAS if tipo == "emitidas" else COLUNAS_TOMADAS
    col_contraparte = "Tomador" if tipo == "emitidas" else "Prestador"
    sheet_name = "NFSe Emitidas" if tipo == "emitidas" else "NFSe Tomadas"
    table_name = "NFSeEmitidas" if tipo == "emitidas" else "NFSeTomadas"

    df = pd.DataFrame(linhas)
    for col in colunas:
        if col not in df.columns:
            df[col] = None
    df = df[colunas]

    caminho_excel.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(
        caminho_excel,
        engine="xlsxwriter",
        engine_kwargs={"options": {"nan_inf_to_errors": True}},
    ) as writer:
        wb = writer.book
        fmt_date = wb.add_format({"num_format": "dd/mm/yyyy", "align": "center"})
        fmt_center = wb.add_format({"align": "center"})
        fmt_number = wb.add_format({
            "num_format": "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-",
            "align": "right",
        })
        fmt_header = wb.add_format({"bold": True, "text_wrap": True, "valign": "top", "align": "center"})

        df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]

        colunas_moeda = COLUNAS_MOEDA
        colunas_centro = COLUNAS_CENTRO

        for row_idx in range(1, len(df) + 1):
            for col_idx, col_name in enumerate(df.columns):
                valor = df[col_name].iloc[row_idx - 1]
                if _valor_vazio(valor):
                    ws.write(row_idx, col_idx, "")
                    continue
                if col_name == "Data Emissão":
                    fmt = fmt_date
                elif col_name in colunas_moeda:
                    fmt = fmt_number
                elif col_name in colunas_centro:
                    fmt = fmt_center
                else:
                    fmt = None
                ws.write(row_idx, col_idx, valor, fmt)

        num_rows = len(df)
        num_cols = len(df.columns)
        last_col = (
            chr(65 + num_cols - 1)
            if num_cols <= 26
            else chr(64 + num_cols // 26) + chr(65 + (num_cols - 1) % 26)
        )
        table_ref = f"A1:{last_col}{num_rows + 1}"

        ws.add_table(table_ref, {
            "name": table_name,
            "style": "TableStyleLight15",
            "columns": [{"header": col} for col in df.columns],
        })

        for col_idx, col_name in enumerate(df.columns):
            ws.write(0, col_idx, col_name, fmt_header)
            if col_name == col_contraparte:
                width = 50
            elif col_name == "Chave de Acesso":
                width = 55
            elif col_name == "Descrição do Serviço":
                width = 45
            elif col_name == "Data Emissão":
                width = 12
            elif col_name in ("CNPJ/CPF Tomador", "CNPJ/CPF Prestador"):
                width = 20
            else:
                max_len = df[col_name].astype(str).map(len).max() if not df.empty else 0
                width = min(max(max_len, len(col_name)) + 3, 30)
            ws.set_column(col_idx, col_idx, width)

        if "Situação" in df.columns and num_rows > 0:
            from xlsxwriter.utility import xl_col_to_name

            sit_idx = list(df.columns).index("Situação")
            sit_letter = xl_col_to_name(sit_idx)
            red_font = wb.add_format({"font_color": "#C00000"})
            ws.conditional_format(1, 0, num_rows, num_cols - 1, {
                "type": "formula",
                "criteria": f'=${sit_letter}2="CANCELADA"',
                "format": red_font,
            })


def gerar_planilhas_empresa(
    pasta_empresa: Path,
    nome_empresa: str,
    log_fn=print,
) -> tuple[Path | None, Path | None]:
    """Gera Excel de emitidas e tomadas a partir de todos os XMLs da pasta."""
    canceladas = carregar_canceladas(pasta_empresa)
    emitidas = coletar_xmls_pasta(
        pasta_empresa / "Emitidas", "emitidas", canceladas
    )
    tomadas = coletar_xmls_pasta(
        pasta_empresa / "Tomadas", "tomadas", canceladas
    )

    path_emitidas = None
    path_tomadas = None

    if emitidas:
        path_emitidas = pasta_empresa / f"{nome_empresa} - Emitidas.xlsx"
        salvar_excel_formatado(emitidas, path_emitidas, "emitidas")
        log_fn(f"  Excel emitidas: {len(emitidas)} notas -> {path_emitidas.name}")

    if tomadas:
        path_tomadas = pasta_empresa / f"{nome_empresa} - Tomadas.xlsx"
        salvar_excel_formatado(tomadas, path_tomadas, "tomadas")
        log_fn(f"  Excel tomadas : {len(tomadas)} notas -> {path_tomadas.name}")

    if not emitidas and not tomadas:
        log_fn("  Excel: nenhum XML para gerar planilha.")

    return path_emitidas, path_tomadas
