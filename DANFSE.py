"""
Geração local de DANFSe com campos fiscais completos.

A biblioteca pynfse-nacional não extrai tribFed (vRetIRRF, vRetCSLL...) do XML.
Este módulo enriquece os dados antes de gerar o PDF, usado como fallback quando
o download do PDF oficial falha.
"""

from __future__ import annotations

import re
from typing import Optional

from pynfse_nacional.pdf_generator import NFSeData, generate_danfse_pdf, parse_nfse_xml

_NS_TAG = r"(?:\w+:)?"


def _tag_valor(xml: str, tag: str) -> str:
    m = re.search(rf"<{_NS_TAG}{tag}>([^<]*)</{_NS_TAG}{tag}>", xml)
    return m.group(1).strip() if m else ""


def _fmt_moeda(valor: str) -> str:
    if not valor:
        return ""
    try:
        v = float(valor.replace(",", "."))
        return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except ValueError:
        return valor


def _desc_tp_ret_issqn(cod: str) -> str:
    return {
        "1": "Nao Retido",
        "2": "Retido pelo Tomador",
        "3": "Retido pelo Intermediario",
    }.get(cod, cod or "-")


def _desc_tp_ret_pis_cofins(cod: str) -> str:
    return {
        "0": "Nao Retido",
        "1": "Retido",
        "2": "Retido pelo Tomador",
        "3": "Retido pelo Tomador",
    }.get(cod, cod or "-")


def enriquecer_nfse_data(xml: str, dados: NFSeData) -> NFSeData:
    """Preenche retenções e totais ausentes no parse_nfse_xml padrão."""

    # Campos do infNFSe (nível nota)
    if not dados.desc_trib_nac:
        dados.desc_trib_nac = _tag_valor(xml, "xTribNac")
    if not dados.desc_trib_mun:
        dados.desc_trib_mun = _tag_valor(xml, "xTribMun")
    if not dados.nbs:
        nbs = _tag_valor(xml, "xNBS")
        if nbs:
            dados.nbs = nbs

    # tribMun no DPS (alíquota pode estar só aqui)
    p_aliq_dps = _tag_valor(xml, "pAliq")
    if p_aliq_dps and not dados.aliquota:
        dados.aliquota = p_aliq_dps

    tp_ret_issqn = _tag_valor(xml, "tpRetISSQN")
    if tp_ret_issqn:
        dados.retencao_issqn = _desc_tp_ret_issqn(tp_ret_issqn)
        if tp_ret_issqn == "2" and dados.issqn_apurado:
            dados.issqn_retido = f"R$ {_fmt_moeda(dados.issqn_apurado)}"

    # tribFed — retenções federais
    v_ret_irrf = _tag_valor(xml, "vRetIRRF")
    v_ret_csll = _tag_valor(xml, "vRetCSLL")
    v_ret_cp = _tag_valor(xml, "vRetCP")
    v_ret_pis = _tag_valor(xml, "vRetPIS")
    v_ret_cofins = _tag_valor(xml, "vRetCOFINS")
    v_pis = _tag_valor(xml, "vPIS")
    v_cofins = _tag_valor(xml, "vCOFINS")

    if v_ret_irrf:
        dados.irrf = f"R$ {_fmt_moeda(v_ret_irrf)}"
    if v_ret_csll:
        dados.csll = f"R$ {_fmt_moeda(v_ret_csll)}"
    if v_ret_cp:
        dados.cp = f"R$ {_fmt_moeda(v_ret_cp)}"
    if v_pis:
        dados.pis = f"R$ {_fmt_moeda(v_pis)}"
    elif v_ret_pis:
        dados.pis = f"R$ {_fmt_moeda(v_ret_pis)}"
    if v_cofins:
        dados.cofins = f"R$ {_fmt_moeda(v_cofins)}"
    elif v_ret_cofins:
        dados.cofins = f"R$ {_fmt_moeda(v_ret_cofins)}"

    tp_ret_pc = _tag_valor(xml, "tpRetPisCofins")
    if tp_ret_pc:
        dados.retencao_pis_cofins = _desc_tp_ret_pis_cofins(tp_ret_pc)

    soma_irrf_csll_cp = sum(
        float(x.replace(",", "."))
        for x in (v_ret_irrf, v_ret_csll, v_ret_cp)
        if x
    )
    if soma_irrf_csll_cp:
        dados.irrf_cp_csll_retidos = f"{soma_irrf_csll_cp:.2f}"

    pis_para_soma = v_ret_pis or (v_pis if tp_ret_pc in ("1", "2", "3") else "")
    cofins_para_soma = v_ret_cofins or (v_cofins if tp_ret_pc in ("1", "2", "3") else "")
    soma_pis_cofins = sum(
        float(x.replace(",", "."))
        for x in (pis_para_soma, cofins_para_soma)
        if x
    )
    if soma_pis_cofins:
        dados.pis_cofins_retidos = f"R$ {_fmt_moeda(f'{soma_pis_cofins:.2f}')}"

    v_tot_fed = _tag_valor(xml, "vTotTribFed")
    v_tot_mun = _tag_valor(xml, "vTotTribMun")
    v_tot_est = _tag_valor(xml, "vTotTribEst")

    if v_tot_fed:
        dados.total_trib_federal = f"R$ {_fmt_moeda(v_tot_fed)}"
        dados.trib_federais = f"R$ {_fmt_moeda(v_tot_fed)}"
    if v_tot_mun:
        dados.trib_municipais = f"R$ {_fmt_moeda(v_tot_mun)}"
    if v_tot_est:
        dados.trib_estaduais = f"R$ {_fmt_moeda(v_tot_est)}"

    # Valor líquido: preferir infNFSe/valores
    v_liq_nfse = ""
    m = re.search(
        r"<valores>.*?<vLiq>([^<]+)</vLiq>",
        xml,
        re.DOTALL,
    )
    if m:
        v_liq_nfse = m.group(1).strip()
    if v_liq_nfse:
        dados.valor_liquido = v_liq_nfse

    return dados


def gerar_danfse_melhorado(xml_content: str, output_path: Optional[str] = None) -> bytes:
    dados = parse_nfse_xml(xml_content)
    dados = enriquecer_nfse_data(xml_content, dados)
    return generate_danfse_pdf(dados, output_path=output_path)
