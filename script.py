#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Auditoria assistida de NCM/TIPI.

Uso padrao:
    python script.py

Arquivos padrao (na mesma pasta do script):
    Entrada : NCM.xlsx
    Saida   : NCM_Auditado_Resultado.xlsx

Dependencias:
    pip install pandas openpyxl scikit-learn rapidfuzz numpy scipy

Observacao importante:
    O resultado e uma recomendacao heuristica para apoio a revisao fiscal.
    A classificacao definitiva deve ser validada por profissional habilitado,
    considerando composicao, funcao, aplicacao, regras gerais e notas legais.
"""

from __future__ import annotations

import argparse
import math
import re
import sys
import time
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

try:
    import numpy as np
    import pandas as pd
    from openpyxl import Workbook, load_workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from rapidfuzz import fuzz
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity
except ImportError as exc:
    missing = getattr(exc, "name", str(exc))
    print(f"ERRO: dependencia ausente: {missing}")
    print("Instale com:")
    print("pip install pandas openpyxl scikit-learn rapidfuzz numpy scipy")
    raise SystemExit(1) from exc


# -----------------------------------------------------------------------------
# Configuracao
# -----------------------------------------------------------------------------
DEFAULT_INPUT = "NCM.xlsx"
DEFAULT_OUTPUT = "NCM_Auditado_Resultado.xlsx"
DEFAULT_BATCH_SIZE = 100
LEXICAL_TOP_K = 80
ANCHOR_TOP_K = 12

OUTPUT_HEADERS = [
    "Item",
    "Descrição do Item",
    "Tipo",
    "Status Original",
    "Razão",
    "ClassFis (NCM)",
    "NCM do Cliente",
    "Descrição ClassFis",
    "NCM Atual (Facchini)",
    "Descrição NCM FACCHINI",
    "Opção 1 de Correção (NCM + Descrição)",
    "Grau de Confiança 1 (%)",
    "Opção 2 de Correção (NCM + Descrição)",
    "Grau de Confiança 2 (%)",
    "Opção 3 de Correção (NCM + Descrição)",
    "Grau de Confiança 3 (%)",
    "Justificativa da Opção 1",
]

# Expansoes em ordem do termo mais especifico para o mais geral.
ABBREVIATIONS = [
    (r"\bBR\s+QUADR\s+LAM\b", " BARRA QUADRADA LAMINADA "),
    (r"\bBR\s+ROSC\b", " BARRA ROSCADA "),
    (r"\bBR\s+RED\b", " BARRA REDONDA "),
    (r"\bBR\s+CH\b", " BARRA CHATA "),
    (r"\bCH\s+ACO\b", " CHAPA ACO "),
    (r"\bCH\b", " CHAPA "),
    (r"\bBB\b", " BOBINA "),
    (r"\bBR\b", " BARRA "),
    (r"\bLAM\b", " LAMINADO "),
    (r"\bTB\b", " TUBO "),
    (r"\bPARAF\b", " PARAFUSO "),
    (r"\bSEXT\b", " SEXTAVADO "),
]

STOPWORDS = {
    "A", "AS", "O", "OS", "UM", "UMA", "UNS", "UMAS", "DE", "DA", "DAS",
    "DO", "DOS", "E", "EM", "NO", "NOS", "NA", "NAS", "PARA", "POR", "COM",
    "SEM", "SOB", "SOBRE", "ENTRE", "ATE", "APOS", "AO", "AOS", "PELO",
    "PELA", "PELOS", "PELAS", "QUE", "COMO", "TIPO", "MODELO", "MARCA",
    "USO", "UTILIZADO", "UTILIZADA", "UTILIZADOS", "UTILIZADAS", "P", "C",
}

GENERIC_DESCRIPTIONS = {"OUTRO", "OUTROS", "OUTRA", "OUTRAS"}

AUTOMOTIVE_STRONG = {
    "CHASSI", "CARROCERIA", "LONGARINA", "VEICULO", "VEICULAR", "REBOQUE",
    "SEMIRREBOQUE", "SEMI REBOQUE", "CAMINHAO", "AUTOMOVEL", "CABINE",
}
AUTOMOTIVE_MEDIUM = {
    "TRAVESSA", "ESTRUTURA", "FIXACAO", "SUPORTE", "PARA CHASSI", "P CHASSI",
}

TECHNICAL_TERMS = {
    "BR ROSC", "BR RED", "BR QUADR LAM", "BR CH", "CH ACO", "ASTM", "SAE",
    "A36", "BARRA", "CHAPA", "TUBO", "LAMINADO", "BOBINA", "ACO", "INOX",
    "GALVANIZADO", "SEXTAVADO", "ROSCADO", "REDONDO", "QUADRADO",
}

# Ancora -> prefixos NCM favorecidos e intensidade.
FISCAL_ANCHORS = [
    ({"PARAFUSO", "PORCA", "ARRUELA", "PRISIONEIRO", "FIXADOR"}, ("7318",), 0.23),
    ({"PNEU", "PNEUMATICO"}, ("4011",), 0.23),
    ({"CAMARA AR"}, ("4013",), 0.18),
    ({"ROLAMENTO"}, ("8482",), 0.22),
    ({"MOTOR ELETRICO"}, ("8501",), 0.20),
    ({"CABO ELETRICO", "CONDUTOR ELETRICO", "CHICOTE"}, ("8544",), 0.18),
    ({"EXTINTOR"}, ("8424",), 0.12),
    ({"TINTA", "ESMALTE", "VERNIZ"}, ("3208", "3209"), 0.16),
    ({"MADEIRA", "TABUA", "SARRAFO"}, ("44",), 0.15),
    ({"BORRACHA"}, ("40",), 0.13),
    ({"PLASTICO", "POLIETILENO", "POLIPROPILENO", "PVC"}, ("39",), 0.13),
    ({"VIDRO"}, ("70",), 0.13),
    ({"ALUMINIO"}, ("76",), 0.13),
    ({"COBRE"}, ("74",), 0.13),
    ({"TUBO"}, ("7304", "7306", "7307"), 0.14),
    ({"CHAPA", "BARRA", "BOBINA", "LAMINADO", "ACO"}, ("72", "73"), 0.09),
]


# -----------------------------------------------------------------------------
# Estruturas
# -----------------------------------------------------------------------------
@dataclass(frozen=True)
class CatalogEntry:
    ncm: str
    legal_description: str
    display_description: str
    position_description: str
    chapter_description: str
    search_text: str


@dataclass
class Candidate:
    index: int
    entry: CatalogEntry
    tfidf: float
    fuzzy: float
    score: float
    confidence: float = 0.0


# -----------------------------------------------------------------------------
# Utilitarios de texto e NCM
# -----------------------------------------------------------------------------
def strip_accents(value: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", value)
        if not unicodedata.combining(ch)
    )


def normalize_basic(value: Any) -> str:
    if value is None:
        return ""
    text = strip_accents(str(value)).upper().strip()
    text = re.sub(r"\s+", " ", text)
    return text


def expand_abbreviations(text: str) -> str:
    result = f" {normalize_basic(text)} "
    for pattern, replacement in ABBREVIATIONS:
        result = re.sub(pattern, replacement, result)
    return re.sub(r"\s+", " ", result).strip()


def normalize_description(value: Any) -> str:
    """Normalizacao usada no motor vetorial."""
    text = expand_abbreviations(str(value or ""))

    # Normas, graus e codigos tecnicos sao sinais de tecnicidade, mas nao devem
    # dominar a comparacao semantica com a descricao legal.
    text = re.sub(r"\b(?:ASTM|SAE|DIN|ABNT)\s*[A-Z0-9./-]*\b", " ", text)
    text = re.sub(r"\bA\s*36\b|\bA36\b", " ", text)

    # Medidas, fracoes, polegadas, tolerancias, codigos e sequencias numericas.
    text = re.sub(r"\b\d+\s*/\s*\d+\b", " ", text)
    text = re.sub(r"\b\d+(?:[.,]\d+)?\s*(?:MM|CM|M|KG|G|TON|T|POL|POLEGADAS?|V|A|W|KW|CV)\b", " ", text)
    text = re.sub(r"\b\d+(?:[.,]\d+)?\s*[Xx]\s*\d+(?:[.,]\d+)?(?:\s*[Xx]\s*\d+(?:[.,]\d+)?)?\b", " ", text)
    text = re.sub(r"\b[A-Z]*\d+[A-Z0-9./-]*\b", " ", text)
    text = re.sub(r"[\"'´`°ºª%+*=<>|\\/()[\]{}:;,.!?_-]+", " ", text)

    tokens = [tok for tok in text.split() if tok not in STOPWORDS and len(tok) > 1]
    return " ".join(tokens)


def clean_legal_description(value: Any) -> str:
    text = str(value or "").strip()
    text = re.sub(r"^\s*[-–—]+\s*", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def digits_only(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\D", "", str(value))


def normalize_ncm(value: Any) -> str:
    digits = digits_only(value)
    if not digits or set(digits) == {"0"}:
        return ""
    if len(digits) < 8:
        digits = digits.zfill(8)
    if len(digits) > 8:
        digits = digits[:8]
    return digits


def format_ncm(ncm: str) -> str:
    digits = normalize_ncm(ncm)
    if len(digits) != 8:
        return digits
    return f"{digits[:4]}.{digits[4:6]}.{digits[6:]}"


def canonical_header(value: Any) -> str:
    text = normalize_basic(value)
    return re.sub(r"[^A-Z0-9]", "", text)


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return str(value).strip() == ""


def parse_bool(value: Any, fallback: bool) -> bool:
    if isinstance(value, bool):
        return value
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return fallback
    if isinstance(value, (int, float)):
        return bool(value)
    text = normalize_basic(value)
    if text in {"TRUE", "VERDADEIRO", "SIM", "S", "1"}:
        return True
    if text in {"FALSE", "FALSO", "NAO", "N", "0"}:
        return False
    return fallback


def first_nonblank(values: Iterable[Any]) -> Any:
    for value in values:
        if not is_blank(value):
            return value
    return ""


# -----------------------------------------------------------------------------
# Leitura do catalogo TIPI/NCM
# -----------------------------------------------------------------------------
def detect_catalog_header(ws) -> int:
    for row_idx in range(1, min(ws.max_row, 30) + 1):
        row_values = [canonical_header(ws.cell(row_idx, col).value) for col in range(1, min(ws.max_column, 12) + 1)]
        if any(v == "NCM" for v in row_values) and any(v.startswith("DESCRICAO") for v in row_values):
            return row_idx
    raise ValueError("Nao foi possivel localizar o cabecalho NCM/DESCRICAO na aba 'Tabela Completa'.")


def build_catalog(input_path: Path) -> tuple[list[CatalogEntry], dict[str, int]]:
    wb = load_workbook(input_path, read_only=True, data_only=True)
    if "Tabela Completa" not in wb.sheetnames:
        raise ValueError("A aba 'Tabela Completa' nao existe.")
    ws = wb["Tabela Completa"]
    header_row = detect_catalog_header(ws)

    header_map = {
        canonical_header(ws.cell(header_row, col).value): col
        for col in range(1, ws.max_column + 1)
        if not is_blank(ws.cell(header_row, col).value)
    }
    ncm_col = next((col for key, col in header_map.items() if key == "NCM"), None)
    desc_col = next((col for key, col in header_map.items() if key.startswith("DESCRICAO")), None)
    ex_col = next((col for key, col in header_map.items() if key == "EX"), None)
    if not ncm_col or not desc_col:
        raise ValueError("Colunas NCM e DESCRICAO nao encontradas no catalogo.")

    chapter_desc: dict[str, str] = {}
    position_desc: dict[str, str] = {}
    raw_8_digit: dict[str, list[tuple[bool, str]]] = defaultdict(list)

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        code_value = row[ncm_col - 1] if len(row) >= ncm_col else None
        description_value = row[desc_col - 1] if len(row) >= desc_col else None
        code = digits_only(code_value)
        description = clean_legal_description(description_value)
        if not code or not description:
            continue
        if len(code) == 2:
            chapter_desc[code] = description
        elif len(code) == 4:
            position_desc[code] = description
        elif len(code) == 8:
            ex_value = row[ex_col - 1] if ex_col and len(row) >= ex_col else None
            is_base_ncm = is_blank(ex_value)
            raw_8_digit[code].append((is_base_ncm, description))

    entries: list[CatalogEntry] = []
    index_by_ncm: dict[str, int] = {}

    for ncm in sorted(raw_8_digit):
        alternatives = raw_8_digit[ncm]
        # A descricao do NCM-base (EX vazio) tem prioridade sobre descricoes de EX.
        alternatives.sort(key=lambda item: (not item[0],))
        legal_description = alternatives[0][1]
        pos_desc = position_desc.get(ncm[:4], "")
        chap_desc = chapter_desc.get(ncm[:2], "")
        legal_normalized = normalize_basic(legal_description).strip(" .;:-")

        if legal_normalized in GENERIC_DESCRIPTIONS and pos_desc:
            display_description = f"{legal_description} ({pos_desc})"
        else:
            display_description = legal_description

        search_parts = [legal_description, pos_desc, chap_desc]
        search_text = normalize_description(" ".join(part for part in search_parts if part))
        if not search_text:
            search_text = normalize_basic(legal_description)

        entry = CatalogEntry(
            ncm=ncm,
            legal_description=legal_description,
            display_description=display_description,
            position_description=pos_desc,
            chapter_description=chap_desc,
            search_text=search_text,
        )
        index_by_ncm[ncm] = len(entries)
        entries.append(entry)

    if not entries:
        raise ValueError("Nenhum NCM de 8 digitos foi encontrado na Tabela Completa.")

    print(f"Catalogo detectado: cabecalho na linha {header_row}; {len(entries):,} NCMs unicos de 8 digitos.")
    return entries, index_by_ncm


# -----------------------------------------------------------------------------
# Leitura da base a tratar
# -----------------------------------------------------------------------------
def detect_treat_header(ws) -> int:
    required = {"ITEM", "DESCITEM", "CLASSFIS", "NCMFACCHINI"}
    for row_idx in range(1, min(ws.max_row, 30) + 1):
        values = {canonical_header(ws.cell(row_idx, col).value) for col in range(1, ws.max_column + 1)}
        if required.issubset(values):
            return row_idx
    raise ValueError("Nao foi possivel localizar o cabecalho da aba 'Tabela a Tratar'.")


def read_items(input_path: Path) -> pd.DataFrame:
    wb = load_workbook(input_path, read_only=True, data_only=True)
    if "Tabela a Tratar" not in wb.sheetnames:
        raise ValueError("A aba 'Tabela a Tratar' nao existe.")
    ws = wb["Tabela a Tratar"]
    header_row = detect_treat_header(ws)

    aliases = {
        "ITEM": "Item",
        "DESCITEM": "DescItem",
        "CF": "C / F",
        "CLIENTE": "Cliente",
        "RAZAO": "Razão",
        "CLASSFIS": "ClassFis",
        "NCMFACCHINI": "NCM FACCHINI",
        "CHECK": "Check",
    }

    # Em modo read_only, acesso repetido por ws.cell pode ser muito lento.
    # Le a linha de cabecalho e os dados sequencialmente.
    header_values = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
    col_index: dict[str, int] = {}
    for zero_based_col, value in enumerate(header_values):
        key = canonical_header(value)
        if key in aliases:
            col_index[aliases[key]] = zero_based_col

    required_columns = ["Item", "DescItem", "C / F", "Razão", "ClassFis", "NCM FACCHINI", "Check"]
    missing = [name for name in required_columns if name not in col_index]
    if missing:
        raise ValueError(f"Colunas obrigatorias ausentes em 'Tabela a Tratar': {', '.join(missing)}")

    records: list[dict[str, Any]] = []
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=header_row + 1, values_only=True),
        start=header_row + 1,
    ):
        row_values = {
            name: row[col] if col < len(row) else None
            for name, col in col_index.items()
        }
        item = row_values.get("Item")
        if is_blank(item) and all(is_blank(value) for value in row_values.values()):
            continue
        row_values["_source_row"] = row_idx
        records.append(row_values)

    df = pd.DataFrame(records)
    if df.empty:
        raise ValueError("A aba 'Tabela a Tratar' nao possui linhas para processar.")

    # Preserva todas as linhas; apenas preenche dados repetidos dentro de cada Item.
    item_key = df["Item"].astype(str).str.strip()
    df["_item_key"] = item_key
    for column in ["DescItem", "C / F"]:
        df[column] = df.groupby("_item_key", sort=False, dropna=False)[column].transform(
            lambda series: series.ffill().bfill()
        )

    df["_classfis_ncm"] = df["ClassFis"].map(normalize_ncm)
    df["_facchini_ncm"] = df["NCM FACCHINI"].map(normalize_ncm)
    fallback_check = df["_classfis_ncm"] == df["_facchini_ncm"]
    df["_check_bool"] = [
        parse_bool(value, bool(fallback))
        for value, fallback in zip(df["Check"], fallback_check)
    ]

    status_by_item = df.groupby("_item_key", sort=False, dropna=False)["_check_bool"].transform("all")
    df["_status_original"] = np.where(status_by_item, "VERDADEIRO", "FALSO")

    df["_description_normalized"] = df["DescItem"].map(normalize_description)
    # Uma consulta totalmente vazia prejudica o TF-IDF; mantem uma sentinela neutra.
    df.loc[df["_description_normalized"].eq(""), "_description_normalized"] = "DESCRICAO INDISPONIVEL"

    print(
        f"Base detectada: cabecalho na linha {header_row}; {len(df):,} linhas; "
        f"{df['_item_key'].nunique(dropna=False):,} itens distintos. Nenhuma linha foi consolidada ou excluida."
    )
    return df


# -----------------------------------------------------------------------------
# Sinais, ancoras e pontuacao
# -----------------------------------------------------------------------------
def technical_strength(raw_description: Any) -> float:
    text = normalize_basic(raw_description)
    hits = sum(1 for term in TECHNICAL_TERMS if term in text)
    has_inches = bool(re.search(r"\d+\s*(?:/\s*\d+)?\s*[\"']", str(raw_description or "")))
    has_measure = bool(re.search(r"\d+(?:[.,]\d+)?\s*[Xx]\s*\d+", text))
    has_standard = bool(re.search(r"\b(?:ASTM|SAE|DIN|ABNT|A\s*36|A36)\b", text))
    value = min(1.0, hits * 0.16 + has_inches * 0.25 + has_measure * 0.20 + has_standard * 0.30)
    return float(value)


def automotive_strength(raw_description: Any) -> tuple[float, list[str]]:
    text = normalize_basic(raw_description)
    found_strong = sorted(term for term in AUTOMOTIVE_STRONG if term in text)
    found_medium = sorted(term for term in AUTOMOTIVE_MEDIUM if term in text)
    if found_strong:
        return 1.0, found_strong + found_medium
    if found_medium:
        return 0.58, found_medium
    return 0.0, []


def active_fiscal_anchors(raw_description: Any) -> list[tuple[tuple[str, ...], float, list[str]]]:
    text = expand_abbreviations(str(raw_description or ""))
    active: list[tuple[tuple[str, ...], float, list[str]]] = []
    for terms, prefixes, bonus in FISCAL_ANCHORS:
        found = sorted(term for term in terms if term in text)
        if found:
            active.append((prefixes, bonus, found))
    return active


def type_is_fabricated(value: Any) -> bool:
    text = normalize_basic(value)
    return text.startswith("FAB")


def prefix_indices(entries: list[CatalogEntry]) -> dict[str, np.ndarray]:
    prefixes_needed = {"87"}
    for _, prefixes, _ in FISCAL_ANCHORS:
        prefixes_needed.update(prefixes)
    result: dict[str, np.ndarray] = {}
    for prefix in prefixes_needed:
        result[prefix] = np.array(
            [idx for idx, entry in enumerate(entries) if entry.ncm.startswith(prefix)],
            dtype=np.int32,
        )
    return result


def add_best_from_prefix(
    candidate_indices: set[int],
    similarities: np.ndarray,
    indices: np.ndarray,
    limit: int = ANCHOR_TOP_K,
) -> None:
    if indices.size == 0:
        return
    local_scores = similarities[indices]
    take = min(limit, indices.size)
    if take == indices.size:
        selected = indices
    else:
        local_top = np.argpartition(local_scores, -take)[-take:]
        selected = indices[local_top]
    candidate_indices.update(int(i) for i in selected)


def calculate_candidate_score(
    entry: CatalogEntry,
    tfidf_score: float,
    fuzzy_score: float,
    facchini_ncm: str,
    classfis_ncm: str,
    fabricated: bool,
    tech_strength: float,
    auto_strength: float,
    anchors: list[tuple[tuple[str, ...], float, list[str]]],
) -> float:
    score = 0.72 * tfidf_score + 0.18 * fuzzy_score

    if facchini_ncm:
        if entry.ncm == facchini_ncm:
            score += 0.30 if fabricated else 0.21
            score += 0.22 * tech_strength
        elif entry.ncm[:4] == facchini_ncm[:4]:
            score += 0.10 + 0.05 * tech_strength
        elif entry.ncm[:2] == facchini_ncm[:2]:
            score += 0.045

    if classfis_ncm:
        if entry.ncm == classfis_ncm:
            score += 0.08
        elif entry.ncm[:4] == classfis_ncm[:4]:
            score += 0.035

    if auto_strength > 0:
        if entry.ncm.startswith("87"):
            score += 0.30 * auto_strength
        else:
            score -= 0.075 * auto_strength

    for prefixes, bonus, _ in anchors:
        if any(entry.ncm.startswith(prefix) for prefix in prefixes):
            score += bonus

    return float(score)


def logistic_confidence(score: float) -> float:
    # Escala interpretavel, nao uma probabilidade fiscal formal.
    return 100.0 / (1.0 + math.exp(-5.4 * (score - 0.43)))


def rank_candidates(
    query_text: str,
    raw_description: Any,
    row_type: Any,
    facchini_ncm: str,
    classfis_ncm: str,
    similarities: np.ndarray,
    entries: list[CatalogEntry],
    index_by_ncm: dict[str, int],
    indices_by_prefix: dict[str, np.ndarray],
) -> tuple[list[Candidate], dict[str, Any]]:
    top_k = min(LEXICAL_TOP_K, len(entries))
    if top_k == len(entries):
        lexical_indices = np.arange(len(entries), dtype=np.int32)
    else:
        lexical_indices = np.argpartition(similarities, -top_k)[-top_k:]

    candidates_set = {int(i) for i in lexical_indices}
    if facchini_ncm in index_by_ncm:
        candidates_set.add(index_by_ncm[facchini_ncm])
    if classfis_ncm in index_by_ncm:
        candidates_set.add(index_by_ncm[classfis_ncm])

    tech = technical_strength(raw_description)
    auto, auto_terms = automotive_strength(raw_description)
    anchors = active_fiscal_anchors(raw_description)

    if auto > 0:
        add_best_from_prefix(candidates_set, similarities, indices_by_prefix.get("87", np.array([], dtype=np.int32)))
    for prefixes, _, _ in anchors:
        for prefix in prefixes:
            add_best_from_prefix(candidates_set, similarities, indices_by_prefix.get(prefix, np.array([], dtype=np.int32)))

    fabricated = type_is_fabricated(row_type)
    ranked: list[Candidate] = []
    for idx in candidates_set:
        entry = entries[idx]
        tfidf_score = float(similarities[idx])
        fuzzy_score = fuzz.token_set_ratio(query_text, entry.search_text) / 100.0
        score = calculate_candidate_score(
            entry=entry,
            tfidf_score=tfidf_score,
            fuzzy_score=fuzzy_score,
            facchini_ncm=facchini_ncm,
            classfis_ncm=classfis_ncm,
            fabricated=fabricated,
            tech_strength=tech,
            auto_strength=auto,
            anchors=anchors,
        )
        ranked.append(Candidate(idx, entry, tfidf_score, fuzzy_score, score))

    ranked.sort(key=lambda candidate: (candidate.score, candidate.tfidf, candidate.fuzzy), reverse=True)
    top = ranked[:3]

    # Completa com entradas distintas, se necessario.
    seen = {candidate.entry.ncm for candidate in top}
    if len(top) < 3:
        for candidate in ranked[3:]:
            if candidate.entry.ncm not in seen:
                top.append(candidate)
                seen.add(candidate.entry.ncm)
            if len(top) == 3:
                break

    if top:
        first_margin = top[0].score - (top[1].score if len(top) > 1 else 0.0)
        for rank, candidate in enumerate(top):
            confidence = logistic_confidence(candidate.score)
            confidence -= rank * 8.5
            if rank == 0:
                confidence += min(12.0, max(0.0, first_margin) * 38.0)
            candidate.confidence = float(np.clip(confidence, 8.0, 98.5))

    context = {
        "technical_strength": tech,
        "automotive_strength": auto,
        "automotive_terms": auto_terms,
        "anchors": anchors,
        "fabricated": fabricated,
    }
    return top, context


def build_justification(
    candidate: Candidate,
    raw_description: Any,
    row_type: Any,
    facchini_ncm: str,
    classfis_ncm: str,
    context: dict[str, Any],
) -> str:
    parts = [
        f"Recomendação heurística limitada aos códigos válidos da Tabela Completa: "
        f"{format_ncm(candidate.entry.ncm)} - {candidate.entry.display_description}.",
        f"Similaridade vetorial: {candidate.tfidf * 100:.1f}%; similaridade fuzzy: {candidate.fuzzy * 100:.1f}%.",
    ]

    if facchini_ncm:
        if candidate.entry.ncm == facchini_ncm:
            strength_text = "forte" if context["fabricated"] or context["technical_strength"] >= 0.45 else "relevante"
            parts.append(f"A opção coincide com o NCM FACCHINI, tratado como evidência técnica {strength_text}.")
        elif candidate.entry.ncm[:4] == facchini_ncm[:4]:
            parts.append("A opção permanece na mesma posição fiscal de 4 dígitos do NCM FACCHINI.")
        elif candidate.entry.ncm[:2] == facchini_ncm[:2]:
            parts.append("A opção permanece no mesmo capítulo do NCM FACCHINI.")
        else:
            parts.append("A opção diverge do NCM FACCHINI porque os sinais textuais e fiscais favoreceram outra família.")

    if classfis_ncm:
        if candidate.entry.ncm == classfis_ncm:
            parts.append("A opção também coincide com o ClassFis informado pelo cliente.")
        elif candidate.entry.ncm[:4] == classfis_ncm[:4]:
            parts.append("A opção pertence à mesma posição de 4 dígitos do ClassFis do cliente.")
        else:
            parts.append("O ClassFis do cliente foi mantido para comparação, mas não foi o candidato de maior pontuação.")

    if context["fabricated"]:
        parts.append("O item foi identificado como Fabricado, aumentando o peso da pré-validação técnica FACCHINI.")
    if context["technical_strength"] >= 0.35:
        parts.append("Foram detectados elementos técnicos de material, perfil, norma ou medida, reforçando o peso do NCM FACCHINI.")
    if context["automotive_strength"] > 0:
        terms = ", ".join(context["automotive_terms"][:5])
        parts.append(f"Âncoras automotivas detectadas ({terms}) favoreceram códigos do capítulo 87.")
    if context["anchors"]:
        terms = sorted({term for _, _, found in context["anchors"] for term in found})
        parts.append(f"Âncoras fiscais adicionais consideradas: {', '.join(terms[:6])}.")

    parts.append("A decisão final deve considerar função, composição, aplicação, Regras Gerais de Interpretação e Notas Legais da TIPI/NCM.")
    return " ".join(parts)


# -----------------------------------------------------------------------------
# Motor principal
# -----------------------------------------------------------------------------
def audit_rows(
    df: pd.DataFrame,
    entries: list[CatalogEntry],
    index_by_ncm: dict[str, int],
    batch_size: int,
) -> list[dict[str, Any]]:
    print("Construindo índice vetorial TF-IDF por caracteres...")
    vectorizer = TfidfVectorizer(
        analyzer="char_wb",
        ngram_range=(3, 5),
        lowercase=False,
        min_df=1,
        sublinear_tf=True,
        norm="l2",
        dtype=np.float32,
    )
    catalog_texts = [entry.search_text for entry in entries]
    catalog_matrix = vectorizer.fit_transform(catalog_texts)
    print(f"Matriz vetorial pronta: {catalog_matrix.shape[0]:,} NCMs x {catalog_matrix.shape[1]:,} atributos.")

    indices_by_prefix = prefix_indices(entries)
    results: list[dict[str, Any]] = []
    total = len(df)
    started = time.monotonic()

    for batch_start in range(0, total, batch_size):
        batch_end = min(batch_start + batch_size, total)
        batch = df.iloc[batch_start:batch_end]
        query_matrix = vectorizer.transform(batch["_description_normalized"].tolist())
        similarities_batch = cosine_similarity(query_matrix, catalog_matrix, dense_output=True)

        for local_idx, (_, row) in enumerate(batch.iterrows()):
            similarities = similarities_batch[local_idx]
            top_candidates, context = rank_candidates(
                query_text=row["_description_normalized"],
                raw_description=row.get("DescItem", ""),
                row_type=row.get("C / F", ""),
                facchini_ncm=row["_facchini_ncm"],
                classfis_ncm=row["_classfis_ncm"],
                similarities=similarities,
                entries=entries,
                index_by_ncm=index_by_ncm,
                indices_by_prefix=indices_by_prefix,
            )

            while len(top_candidates) < 3:
                fallback_entry = entries[len(top_candidates)]
                top_candidates.append(Candidate(len(top_candidates), fallback_entry, 0.0, 0.0, 0.0, 8.0))

            classfis_ncm = row["_classfis_ncm"]
            facchini_ncm = row["_facchini_ncm"]
            classfis_desc = entries[index_by_ncm[classfis_ncm]].display_description if classfis_ncm in index_by_ncm else "NCM não localizado na Tabela Completa"
            facchini_desc = entries[index_by_ncm[facchini_ncm]].display_description if facchini_ncm in index_by_ncm else "NCM não localizado na Tabela Completa"
            if not classfis_ncm:
                classfis_desc = ""
            if not facchini_ncm:
                facchini_desc = ""

            option_texts = [
                f"{format_ncm(candidate.entry.ncm)} - {candidate.entry.display_description}"
                for candidate in top_candidates
            ]

            results.append({
                "Item": "" if is_blank(row.get("Item")) else str(row.get("Item")).strip(),
                "Descrição do Item": "" if is_blank(row.get("DescItem")) else str(row.get("DescItem")).strip(),
                "Tipo": "" if is_blank(row.get("C / F")) else str(row.get("C / F")).strip(),
                "Status Original": row["_status_original"],
                "Razão": "" if is_blank(row.get("Razão")) else str(row.get("Razão")).strip(),
                # Campo original e sua versao normalizada, mantendo a logica pedida.
                "ClassFis (NCM)": "" if is_blank(row.get("ClassFis")) else str(row.get("ClassFis")).strip(),
                "NCM do Cliente": format_ncm(classfis_ncm) if classfis_ncm else "",
                "Descrição ClassFis": classfis_desc,
                "NCM Atual (Facchini)": format_ncm(facchini_ncm) if facchini_ncm else "",
                "Descrição NCM FACCHINI": facchini_desc,
                "Opção 1 de Correção (NCM + Descrição)": option_texts[0],
                "Grau de Confiança 1 (%)": top_candidates[0].confidence / 100.0,
                "Opção 2 de Correção (NCM + Descrição)": option_texts[1],
                "Grau de Confiança 2 (%)": top_candidates[1].confidence / 100.0,
                "Opção 3 de Correção (NCM + Descrição)": option_texts[2],
                "Grau de Confiança 3 (%)": top_candidates[2].confidence / 100.0,
                "Justificativa da Opção 1": build_justification(
                    candidate=top_candidates[0],
                    raw_description=row.get("DescItem", ""),
                    row_type=row.get("C / F", ""),
                    facchini_ncm=facchini_ncm,
                    classfis_ncm=classfis_ncm,
                    context=context,
                ),
            })

        elapsed = time.monotonic() - started
        rate = batch_end / elapsed if elapsed > 0 else 0.0
        print(f"Progresso: {batch_end:,}/{total:,} linhas ({batch_end / total * 100:5.1f}%) - {rate:,.1f} linhas/s", flush=True)

    return results


# -----------------------------------------------------------------------------
# Gravacao e formatacao do Excel
# -----------------------------------------------------------------------------
def confidence_fill(value: float) -> PatternFill:
    pct = value * 100.0
    if pct >= 75:
        return PatternFill("solid", fgColor="C6EFCE")  # verde
    if pct >= 55:
        return PatternFill("solid", fgColor="FFF2CC")  # amarelo
    return PatternFill("solid", fgColor="FCE4D6")      # laranja


def write_output(results: list[dict[str, Any]], output_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Auditoria NCM"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_gray = Side(style="thin", color="D9E1F2")
    bottom_border = Border(bottom=thin_gray)

    customer_fill = PatternFill("solid", fgColor="FFF2CC")
    facchini_fill = PatternFill("solid", fgColor="E2F0D9")
    option_fill = PatternFill("solid", fgColor="DDEBF7")
    justification_fill = PatternFill("solid", fgColor="E4DFEC")
    true_fill = PatternFill("solid", fgColor="C6EFCE")
    false_fill = PatternFill("solid", fgColor="FFC7CE")
    bought_fill = PatternFill("solid", fgColor="DDEBF7")
    fabricated_fill = PatternFill("solid", fgColor="F4CCCC")

    for col_idx, header in enumerate(OUTPUT_HEADERS, start=1):
        cell = ws.cell(1, col_idx, header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
    ws.row_dimensions[1].height = 36

    for row_idx, record in enumerate(results, start=2):
        for col_idx, header in enumerate(OUTPUT_HEADERS, start=1):
            value = record.get(header, "")
            cell = ws.cell(row_idx, col_idx, value)
            cell.font = Font(size=9, color="000000")
            cell.alignment = Alignment(vertical="top", wrap_text=col_idx in {2, 5, 8, 10, 11, 13, 15, 17})
            cell.border = bottom_border

            if 5 <= col_idx <= 8:
                cell.fill = customer_fill
            elif 9 <= col_idx <= 10:
                cell.fill = facchini_fill
            elif col_idx in {11, 13, 15}:
                cell.fill = option_fill
            elif col_idx == 17:
                cell.fill = justification_fill
                cell.font = Font(size=9, bold=True, color="3F3151")

        status_cell = ws.cell(row_idx, 4)
        status_cell.fill = true_fill if record["Status Original"] == "VERDADEIRO" else false_fill
        status_cell.font = Font(size=9, bold=True, color="006100" if record["Status Original"] == "VERDADEIRO" else "9C0006")
        status_cell.alignment = Alignment(horizontal="center", vertical="center")

        type_cell = ws.cell(row_idx, 3)
        type_text = normalize_basic(record["Tipo"])
        if type_text.startswith("COMP"):
            type_cell.fill = bought_fill
            type_cell.font = Font(size=9, bold=True, color="1F4E78")
        elif type_text.startswith("FAB"):
            type_cell.fill = fabricated_fill
            type_cell.font = Font(size=9, bold=True, color="9C0006")
        type_cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx in (12, 14, 16):
            conf_cell = ws.cell(row_idx, col_idx)
            conf_cell.number_format = '0.0%'
            conf_cell.fill = confidence_fill(float(conf_cell.value or 0.0))
            conf_cell.font = Font(size=9, bold=True)
            conf_cell.alignment = Alignment(horizontal="center", vertical="center")

    last_row = len(results) + 1
    last_col = len(OUTPUT_HEADERS)
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{last_row}"

    widths = {
        "A": 15, "B": 42, "C": 13, "D": 16, "E": 38, "F": 16, "G": 17,
        "H": 42, "I": 20, "J": 42, "K": 58, "L": 16, "M": 58, "N": 16,
        "O": 58, "P": 16, "Q": 95,
    }
    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    # Mantem codigos como texto e centraliza colunas curtas.
    for row_idx in range(2, last_row + 1):
        for col_idx in (1, 6, 7, 9):
            ws.cell(row_idx, col_idx).number_format = "@"
        for col_idx in (1, 3, 4, 6, 7, 9):
            ws.cell(row_idx, col_idx).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[row_idx].height = 45

    # Regras adicionais garantem que alteracoes manuais futuras mantenham o alerta.
    ws.conditional_formatting.add(
        f"D2:D{last_row}",
        CellIsRule(operator="equal", formula=['"FALSO"'], fill=false_fill),
    )
    ws.conditional_formatting.add(
        f"D2:D{last_row}",
        CellIsRule(operator="equal", formula=['"VERDADEIRO"'], fill=true_fill),
    )

    ws.sheet_properties.tabColor = "1F4E78"
    wb.save(output_path)
    print(f"Arquivo gerado com sucesso: {output_path}")


# -----------------------------------------------------------------------------
# Execucao
# -----------------------------------------------------------------------------
def process_file(input_path: Path, output_path: Path, batch_size: int) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"Arquivo de entrada nao encontrado: {input_path}")
    if batch_size < 1:
        raise ValueError("O tamanho do lote deve ser maior que zero.")

    print("Iniciando auditoria NCM...")
    print(f"Arquivo de entrada: {input_path}")
    print(f"Arquivo de saida: {output_path}")
    print(f"Lote de progresso: {batch_size} linhas")

    started = time.monotonic()
    entries, index_by_ncm = build_catalog(input_path)
    df = read_items(input_path)
    results = audit_rows(df, entries, index_by_ncm, batch_size)
    write_output(results, output_path)
    elapsed = time.monotonic() - started
    print(f"Auditoria concluida em {elapsed:,.1f} segundos. Linhas processadas: {len(results):,}.")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Audita NCMs de uma planilha Excel usando TIPI/NCM, TF-IDF e regras fiscais.")
    parser.add_argument("--input", default=DEFAULT_INPUT, help=f"Arquivo de entrada (padrao: {DEFAULT_INPUT})")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help=f"Arquivo de saida (padrao: {DEFAULT_OUTPUT})")
    parser.add_argument("--batch-size", type=int, default=DEFAULT_BATCH_SIZE, help=f"Linhas por lote de progresso (padrao: {DEFAULT_BATCH_SIZE})")
    return parser


def main() -> int:
    parser = build_arg_parser()
    args = parser.parse_args()
    script_dir = Path(__file__).resolve().parent

    input_path = Path(args.input)
    if not input_path.is_absolute():
        input_path = script_dir / input_path

    output_path = Path(args.output)
    if not output_path.is_absolute():
        output_path = script_dir / output_path

    try:
        process_file(input_path, output_path, args.batch_size)
        return 0
    except KeyboardInterrupt:
        print("\nProcessamento interrompido pelo usuario.")
        return 130
    except Exception as exc:
        print(f"\nERRO durante a auditoria: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
