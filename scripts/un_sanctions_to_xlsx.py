#!/usr/bin/env python3
"""
Converte a Lista Consolidada de Sanções do Conselho de Segurança da ONU
(publicada em XML) para uma planilha XLSX, com abas separadas para
Indivíduos e Entidades.

Fonte oficial:
  https://scsanctions.un.org/resources/xml/en/consolidated.xml

Uso:
  python un_sanctions_to_xlsx.py [--output SAIDA.xlsx] [--input ARQUIVO.xml]

Se --input não for informado, o arquivo é baixado da URL oficial da ONU.
"""

import argparse
import datetime
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import pandas as pd
import requests
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Espelhos oficiais da ONU (tenta em ordem até um funcionar)
SOURCE_URLS = [
    "https://scsanctions.un.org/resources/xml/en/consolidated.xml",
    "https://scsanctions.un.org/resources/xml/en/name/consolidated.xml",
]

# Ordem preferencial de colunas mais importantes para o time de risco.
# Qualquer outro campo presente no XML é incluído automaticamente depois
# destes, então o script não quebra se a ONU adicionar/remover campos.
PRIORITY_COLUMNS_INDIVIDUAL = [
    "NOME_COMPLETO",
    "REFERENCE_NUMBER",
    "UN_LIST_TYPE",
    "LISTED_ON",
    "NATIONALITY",
    "DESIGNATION",
    "COMMENTS1",
]
PRIORITY_COLUMNS_ENTITY = [
    "FIRST_NAME",
    "REFERENCE_NUMBER",
    "UN_LIST_TYPE",
    "LISTED_ON",
    "COMMENTS1",
]


def baixar_xml(destino: Path) -> Path:
    """Baixa o XML oficial da ONU, tentando as URLs conhecidas em ordem."""
    ultimo_erro = None
    for url in SOURCE_URLS:
        try:
            print(f"Baixando XML de: {url}")
            resp = requests.get(url, timeout=60, headers={"User-Agent": "Mozilla/5.0"})
            resp.raise_for_status()
            destino.write_bytes(resp.content)
            print(f"OK - {len(resp.content):,} bytes salvos em {destino}")
            return destino
        except Exception as exc:  # noqa: BLE001
            print(f"Falhou ({url}): {exc}")
            ultimo_erro = exc
    raise RuntimeError(f"Não foi possível baixar o XML de nenhuma fonte. Último erro: {ultimo_erro}")


def _texto(el):
    if el is None or el.text is None:
        return ""
    return el.text.strip()


def _achatar_registro(record: ET.Element) -> dict:
    """
    Achata um registro (INDIVIDUAL ou ENTITY) em um dicionário de colunas.

    - Campos simples (folha, sem filhos) viram uma coluna com o texto.
    - Campos simples repetidos (ex: várias tags NATIONALITY/DESIGNATION)
      são concatenados com "; ".
    - Campos compostos (ex: INDIVIDUAL_ALIAS, INDIVIDUAL_ADDRESS,
      INDIVIDUAL_DOCUMENT, INDIVIDUAL_DATE_OF_BIRTH) têm seus subcampos
      unidos em "Sub: valor", cada ocorrência separada por " | ".

    Essa abordagem genérica evita que o script quebre caso a ONU
    adicione/remova/renomeie campos pouco usados no XML oficial.
    """
    colunas: dict[str, list[str]] = {}

    def adicionar(nome, valor):
        if not valor:
            return
        colunas.setdefault(nome, []).append(valor)

    for filho in list(record):
        netos = list(filho)
        tem_subfilhos = len(netos) > 0
        if tem_subfilhos:
            # A ONU usa um padrão de "wrapper" para campos simples que podem
            # ter múltiplos valores (ex: <NATIONALITY><VALUE>Brazil</VALUE></NATIONALITY>).
            # Nesse caso, extrai só os valores, sem prefixo de nome de tag.
            if all(neto.tag == "VALUE" for neto in netos):
                valores = [v for v in (_texto(neto) for neto in netos) if v]
                if valores:
                    adicionar(filho.tag, "; ".join(valores))
                continue

            partes = []
            for neto in list(filho):
                v = _texto(neto)
                if v:
                    partes.append(f"{neto.tag}: {v}")
            if partes:
                adicionar(filho.tag, " | ".join(partes))
        else:
            v = _texto(filho)
            if v:
                adicionar(filho.tag, v)

    return {k: "; ".join(v) for k, v in colunas.items()}


def parsear_xml(caminho_xml: Path) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    tree = ET.parse(caminho_xml)
    root = tree.getroot()

    linhas_individuos = [
        _achatar_registro(el) for el in root.iter() if el.tag == "INDIVIDUAL"
    ]
    linhas_entidades = [
        _achatar_registro(el) for el in root.iter() if el.tag == "ENTITY"
    ]

    df_ind = pd.DataFrame(linhas_individuos)
    df_ent = pd.DataFrame(linhas_entidades)

    if not df_ind.empty:
        if "FIRST_NAME" in df_ind.columns or "SECOND_NAME" in df_ind.columns:
            partes_nome = [
                df_ind.get(c, pd.Series([""] * len(df_ind)))
                for c in ("FIRST_NAME", "SECOND_NAME", "THIRD_NAME", "FOURTH_NAME")
            ]
            df_ind["NOME_COMPLETO"] = (
                pd.concat(partes_nome, axis=1)
                .fillna("")
                .agg(lambda linha: " ".join(p for p in linha if p), axis=1)
            )
        df_ind = _reordenar_colunas(df_ind, PRIORITY_COLUMNS_INDIVIDUAL)

    if not df_ent.empty:
        df_ent = _reordenar_colunas(df_ent, PRIORITY_COLUMNS_ENTITY)

    metadados = {
        "Fonte": "https://scsanctions.un.org/resources/xml/en/consolidated.xml",
        "Gerado em": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Total de indivíduos": len(df_ind),
        "Total de entidades": len(df_ent),
    }
    return df_ind, df_ent, metadados


def _reordenar_colunas(df: pd.DataFrame, prioridade: list[str]) -> pd.DataFrame:
    existentes_prioridade = [c for c in prioridade if c in df.columns]
    resto = sorted(c for c in df.columns if c not in existentes_prioridade)
    return df[existentes_prioridade + resto]


def _formatar_planilha(writer, df: pd.DataFrame, nome_aba: str):
    if df.empty:
        return
    ws = writer.sheets[nome_aba]
    fundo_cabecalho = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fonte_cabecalho = Font(color="FFFFFF", bold=True)
    for col_idx, coluna in enumerate(df.columns, start=1):
        celula = ws.cell(row=1, column=col_idx)
        celula.fill = fundo_cabecalho
        celula.font = fonte_cabecalho
        largura = min(max(len(str(coluna)), df[coluna].astype(str).str.len().mean() if len(df) else 10) + 2, 60)
        ws.column_dimensions[get_column_letter(col_idx)].width = largura
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def gerar_xlsx(df_ind: pd.DataFrame, df_ent: pd.DataFrame, metadados: dict, saida: Path):
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        if not df_ind.empty:
            df_ind.to_excel(writer, sheet_name="Indivíduos", index=False)
            _formatar_planilha(writer, df_ind, "Indivíduos")
        if not df_ent.empty:
            df_ent.to_excel(writer, sheet_name="Entidades", index=False)
            _formatar_planilha(writer, df_ent, "Entidades")
        df_meta = pd.DataFrame(list(metadados.items()), columns=["Campo", "Valor"])
        df_meta.to_excel(writer, sheet_name="Info", index=False)
        _formatar_planilha(writer, df_meta, "Info")
    print(f"Planilha gerada em: {saida}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=None, help="Usar um XML local em vez de baixar da ONU")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("sancoes_onu.xlsx"),
        help="Arquivo XLSX de saída (padrão: sancoes_onu.xlsx)",
    )
    args = parser.parse_args()

    if args.input:
        caminho_xml = args.input
    else:
        caminho_xml = Path("consolidated_download.xml")
        baixar_xml(caminho_xml)

    df_ind, df_ent, metadados = parsear_xml(caminho_xml)
    gerar_xlsx(df_ind, df_ent, metadados, args.output)

    print("\nResumo:")
    for k, v in metadados.items():
        print(f"  {k}: {v}")


if __name__ == "__main__":
    sys.exit(main())
