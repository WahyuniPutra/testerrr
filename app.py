from __future__ import annotations

from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st
from docx import Document


ROOT_DIR = Path(__file__).resolve().parent

INDICATOR_TITLES: dict[str, str] = {
    "F01": "Perhiasan",
    "F02": "Warna dasar wajah",
    "F03": "Urat nadi",
    "F04": "Produksi minyak wajah",
    "F05": "Kondisi pori-pori",
    "F06": "Ketahanan makeup",
    "F07": "Intensitas warna kulit",
    "F08": "Shade yang sering dipakai",
    "F09": "Respon di luar ruangan",
    "F10": "Jerawat/komedo (3 bulan)",
    "F11": "Reaksi produk baru",
    "F12": "Kering/ketarik setelah cuci muka",
    "F13": "Durasi aktivitas luar ruangan",
}


def _clean_cell_text(value: str) -> str:
    return " ".join((value or "").replace("\u00a0", " ").split()).strip()


def _normalize_answer(value: str) -> str:
    s = _clean_cell_text(value).lower()
    s = s.replace("&", " dan ")
    s = s.replace("/", " / ")
    s = s.replace("-", " ")
    s = " ".join(s.split())
    return s


def _best_match_key(query: str, choices: list[str]) -> str | None:
    if not choices:
        return None

    nq = _normalize_answer(query)
    normalized_to_original: dict[str, str] = {}
    for c in choices:
        normalized_to_original[_normalize_answer(c)] = c

    if nq in normalized_to_original:
        return normalized_to_original[nq]

    for n, orig in normalized_to_original.items():
        if nq and (nq in n or n in nq):
            return orig

    best_score = -1.0
    best_choice: str | None = None
    for c in choices:
        score = SequenceMatcher(None, nq, _normalize_answer(c)).ratio()
        if score > best_score:
            best_score = score
            best_choice = c
    return best_choice


def cf_combine(cf_old: float, cf_new: float) -> float:
    return cf_old + (cf_new * (1 - cf_old))


def cf_combine_many(values: list[float]) -> float:
    cf = 0.0
    for v in values:
        cf = cf_combine(cf, v)
    return cf


def _render_question_input(
    number: int,
    q: Question,
    conf_labels: list[str],
) -> tuple[str, str]:
    title = INDICATOR_TITLES.get(q.code, q.code)
    st.markdown(f"**{number}) {title} ({q.code})**")
    st.write(q.text)

    answer_options = ["-- pilih jawaban --", *q.options]
    conf_options = ["-- pilih keyakinan --", *conf_labels]

    ans = st.selectbox("Jawaban", options=answer_options, index=0, key=f"ans_{q.code}")
    conf = st.selectbox("Tingkat keyakinan", options=conf_options, index=0, key=f"conf_{q.code}")
    return str(ans), str(conf)


def _conf_labels_for_question(code: str, cf_user_scale: list[tuple[str, float]]) -> list[str]:
    value_to_label: dict[float, str] = {}
    for label, v in cf_user_scale:
        try:
            value_to_label[float(v)] = label
        except Exception:
            continue

    def labels_for_values(values: list[float]) -> list[str]:
        labels: list[str] = []
        for val in values:
            if val in value_to_label:
                labels.append(value_to_label[val])
        return labels

    if code in {"F01", "F02", "F03", "F04", "F05", "F06"}:
        labels = labels_for_values([0.2, 0.6, 0.8])
        return labels if len(labels) == 3 else [k for k, _ in cf_user_scale]

    if code in {"F07", "F08", "F09"}:
        labels = labels_for_values([0.2, 0.4, 0.6, 0.8, 1.0])
        return labels if len(labels) == 5 else [k for k, _ in cf_user_scale]

    if code in {"F10", "F11", "F12", "F13"}:
        labels = labels_for_values([0.2, 0.8])
        return labels if len(labels) == 2 else [k for k, _ in cf_user_scale]

    return [k for k, _ in cf_user_scale]


@dataclass(frozen=True)
class Question:
    code: str
    text: str
    options: list[str]


@dataclass(frozen=True)
class ProfileRuleTable:
    code: str
    categories: list[str]
    weights_by_answer: dict[str, dict[str, float]]


@dataclass(frozen=True)
class NeedTables:
    k01_by_evidence_answer: dict[tuple[str, str], float]
    k02_by_answer: dict[str, float]
    k03_by_answer: dict[str, float]
    k04_by_answer: dict[str, float]
    k05_from_f10_by_answer: dict[str, float]
    k05_from_f11_by_answer: dict[str, float]


def _read_doc_tables(doc_path: Path) -> list[list[list[str]]]:
    doc = Document(str(doc_path))
    tables: list[list[list[str]]] = []
    for t in doc.tables:
        rows: list[list[str]] = []
        for r in t.rows:
            rows.append([_clean_cell_text(c.text) for c in r.cells])
        tables.append(rows)
    return tables


def _split_options(value: str) -> list[str]:
    s = _clean_cell_text(value)
    if not s:
        return []
    parts = [p.strip() for p in s.split("/") if p.strip()]
    return parts


def _parse_cf_doc(cf_doc_path: Path) -> tuple[list[Question], list[tuple[str, float]], dict[str, ProfileRuleTable], NeedTables]:
    tables = _read_doc_tables(cf_doc_path)

    questions: list[Question] = []
    cf_user_scale: list[tuple[str, float]] = []
    profile_tables: dict[str, ProfileRuleTable] = {}
    k01_by_evidence_answer: dict[tuple[str, str], float] = {}
    k02_by_answer: dict[str, float] = {}
    k03_by_answer: dict[str, float] = {}
    k04_by_answer: dict[str, float] = {}
    k05_from_f10_by_answer: dict[str, float] = {}
    k05_from_f11_by_answer: dict[str, float] = {}

    for t in tables:
        if not t:
            continue
        header = [_clean_cell_text(h) for h in t[0]]
        header_norm = [_normalize_answer(h) for h in header]

        if len(header) >= 3 and header_norm[0] == "kode" and "pertanyaan" in header_norm[1] and "opsi jawaban" in header_norm[2]:
            for row in t[1:]:
                if len(row) < 3:
                    continue
                code = _clean_cell_text(row[0])
                if not code:
                    continue
                text = _clean_cell_text(row[1])
                options = _split_options(row[2])
                questions.append(Question(code=code, text=text, options=options))
            continue

        if len(header) >= 2 and header_norm[0] in {"jawaban user", "jawaban"} and header_norm[1] == "cf_user":
            for row in t[1:]:
                if len(row) < 2:
                    continue
                label = _clean_cell_text(row[0])
                val_raw = _clean_cell_text(row[1])
                if not label or not val_raw:
                    continue
                try:
                    val = float(val_raw)
                except ValueError:
                    continue
                cf_user_scale.append((label, val))
            continue

        def has_cols(cols: list[str]) -> bool:
            cols_norm = {_normalize_answer(c) for c in header}
            return all(_normalize_answer(c) in cols_norm for c in cols)

        if "justifikasi" not in header_norm and len(header) == 4 and header_norm[0] == "jawaban" and has_cols(["Cool", "Neutral", "Warm"]):
            categories = ["Cool", "Neutral", "Warm"]
            weights_by_answer: dict[str, dict[str, float]] = {}
            answers = [r[0] for r in t[1:] if r and _clean_cell_text(r[0])]
            code = "F01" if any(_normalize_answer(a) == _normalize_answer("Emas") for a in answers) else None
            if code is None and any(_normalize_answer(a) == _normalize_answer("Merah / Pink") for a in answers):
                code = "F02"
            if code is None and any(_normalize_answer(a) == _normalize_answer("Biru / Ungu") for a in answers):
                code = "F03"
            if code is None:
                continue

            idx = {c: header.index(c) for c in header if c in categories}
            for row in t[1:]:
                if len(row) < 4:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                weights: dict[str, float] = {}
                for cat in categories:
                    try:
                        weights[cat] = float(_clean_cell_text(row[idx[cat]]))
                    except Exception:
                        weights[cat] = 0.0
                weights_by_answer[ans] = weights
            profile_tables[code] = ProfileRuleTable(code=code, categories=categories, weights_by_answer=weights_by_answer)
            continue

        if "justifikasi" not in header_norm and len(header) == 4 and header_norm[0] == "jawaban" and has_cols(["Oily", "Combination", "Dry"]):
            categories = ["Oily", "Combination", "Dry"]
            weights_by_answer = {}
            answers = [r[0] for r in t[1:] if r and _clean_cell_text(r[0])]
            code = "F04" if any("berminyak" in _normalize_answer(a) for a in answers) else None
            if code is None and any(_normalize_answer(a) == _normalize_answer("Pori besar") for a in answers):
                code = "F05"
            if code is None and any("luntur" in _normalize_answer(a) for a in answers):
                code = "F06"
            if code is None:
                continue

            idx = {c: header.index(c) for c in header if c in categories}
            for row in t[1:]:
                if len(row) < 4:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                weights = {}
                for cat in categories:
                    try:
                        weights[cat] = float(_clean_cell_text(row[idx[cat]]))
                    except Exception:
                        weights[cat] = 0.0
                weights_by_answer[ans] = weights
            profile_tables[code] = ProfileRuleTable(code=code, categories=categories, weights_by_answer=weights_by_answer)
            continue

        if "justifikasi" not in header_norm and len(header) == 6 and header_norm[0] == "jawaban" and has_cols(
            ["Light", "Light Medium", "Medium", "Medium Deep", "Deep"]
        ):
            categories = ["Light", "Light Medium", "Medium", "Medium Deep", "Deep"]
            weights_by_answer = {}
            answers = [r[0] for r in t[1:] if r and _clean_cell_text(r[0])]
            code = "F07" if any("cerah" in _normalize_answer(a) for a in answers) else None
            if code is None and any("shade" in _normalize_answer(a) for a in answers):
                code = "F08"
            if code is None and any("menggelap" in _normalize_answer(a) for a in answers):
                code = "F09"
            if code is None:
                continue

            idx = {c: header.index(c) for c in header if c in categories}
            for row in t[1:]:
                if len(row) < 6:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                weights = {}
                for cat in categories:
                    try:
                        weights[cat] = float(_clean_cell_text(row[idx[cat]]))
                    except Exception:
                        weights[cat] = 0.0
                weights_by_answer[ans] = weights
            profile_tables[code] = ProfileRuleTable(code=code, categories=categories, weights_by_answer=weights_by_answer)
            continue

        if "justifikasi" not in header_norm and len(header) == 3 and header_norm[0] == "jawaban" and "k04" in header_norm[1] and "k05" in header_norm[2]:
            for row in t[1:]:
                if len(row) < 3:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                try:
                    k04_by_answer[ans] = float(_clean_cell_text(row[1]))
                except Exception:
                    k04_by_answer[ans] = 0.0
                try:
                    k05_from_f10_by_answer[ans] = float(_clean_cell_text(row[2]))
                except Exception:
                    k05_from_f10_by_answer[ans] = 0.0
            continue

        if "justifikasi" not in header_norm and len(header) == 2 and header_norm[0] == "jawaban" and "k05" in header_norm[1]:
            for row in t[1:]:
                if len(row) < 2:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                try:
                    k05_from_f11_by_answer[ans] = float(_clean_cell_text(row[1]))
                except Exception:
                    k05_from_f11_by_answer[ans] = 0.0
            continue

        if "justifikasi" not in header_norm and len(header) == 2 and header_norm[0] == "jawaban" and "k02" in header_norm[1]:
            for row in t[1:]:
                if len(row) < 2:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                try:
                    k02_by_answer[ans] = float(_clean_cell_text(row[1]))
                except Exception:
                    k02_by_answer[ans] = 0.0
            continue

        if "justifikasi" not in header_norm and len(header) == 2 and header_norm[0] == "jawaban" and "k03" in header_norm[1]:
            for row in t[1:]:
                if len(row) < 2:
                    continue
                ans = _clean_cell_text(row[0])
                if not ans:
                    continue
                try:
                    k03_by_answer[ans] = float(_clean_cell_text(row[1]))
                except Exception:
                    k03_by_answer[ans] = 0.0
            continue

        if len(header) >= 3 and header_norm[0] == "evidence" and "cf k01" in header_norm[2]:
            for row in t[1:]:
                if len(row) < 3:
                    continue
                evidence_raw = _clean_cell_text(row[0])
                ans = _clean_cell_text(row[1])
                cf_raw = _clean_cell_text(row[2])
                if not evidence_raw or not ans or not cf_raw:
                    continue
                code = evidence_raw.split()[0].strip()
                if not code.startswith("F"):
                    continue
                try:
                    cf_val = float(cf_raw)
                except Exception:
                    cf_val = 0.0
                k01_by_evidence_answer[(code, ans)] = cf_val

    questions_sorted = sorted(questions, key=lambda q: (int(q.code[1:]) if q.code[1:].isdigit() else 999, q.code))
    if not cf_user_scale:
        cf_user_scale = [
            ("Sangat yakin / sangat jelas", 1.0),
            ("Yakin", 0.8),
            ("Cukup yakin", 0.6),
            ("Ragu / ambigu", 0.4),
            ("Tidak tahu", 0.2),
            ("Tidak ada jawaban", 0.0),
        ]

    need_tables = NeedTables(
        k01_by_evidence_answer=k01_by_evidence_answer,
        k02_by_answer=k02_by_answer,
        k03_by_answer=k03_by_answer,
        k04_by_answer=k04_by_answer,
        k05_from_f10_by_answer=k05_from_f10_by_answer,
        k05_from_f11_by_answer=k05_from_f11_by_answer,
    )
    return questions_sorted, cf_user_scale, profile_tables, need_tables


def _parse_products(product_doc_path: Path) -> list[dict[str, Any]]:
    doc = Document(str(product_doc_path))
    products: list[dict[str, Any]] = []
    for t in doc.tables:
        item: dict[str, Any] = {}
        for row in t.rows:
            if len(row.cells) < 2:
                continue
            k = _clean_cell_text(row.cells[0].text)
            v = _clean_cell_text(row.cells[1].text)
            if k:
                item[k] = v
        if item:
            products.append(item)
    return products


def _level_to_indicator(level: str) -> int:
    s = _clean_cell_text(level).lower()
    return 1 if "high" in s else 0


def _match_depth(user_depth: str, product_depth: str) -> float:
    order = ["Light", "Light Medium", "Medium", "Medium Deep", "Deep"]
    if product_depth == user_depth:
        return 1.0
    try:
        iu = order.index(user_depth)
        ip = order.index(product_depth)
    except ValueError:
        return 0.2
    if abs(iu - ip) == 1:
        return 0.7
    return 0.2


def _infer_profile(
    profile_tables: dict[str, ProfileRuleTable],
    answers_by_code: dict[str, str],
    cf_user_by_code: dict[str, float],
) -> dict[str, Any]:
    def infer_group(codes: list[str]) -> dict[str, Any]:
        cats = profile_tables[codes[0]].categories
        cf_by_cat = {c: 0.0 for c in cats}
        details: list[dict[str, Any]] = []
        for code in codes:
            table = profile_tables[code]
            ans = answers_by_code[code]
            match = _best_match_key(ans, list(table.weights_by_answer.keys()))
            if match is None:
                raise KeyError(f"Jawaban tidak ditemukan pada bobot pakar: {code}={ans}")
            w = table.weights_by_answer[match]
            cf_u = float(cf_user_by_code[code])
            for c in cats:
                cf_he = cf_u * float(w.get(c, 0.0))
                details.append(
                    {
                        "Evidence": code,
                        "Jawaban": ans,
                        "Jawaban (match dataset)": match,
                        "Kategori": c,
                        "CF_pakar": float(w.get(c, 0.0)),
                        "CF_user": cf_u,
                        "CF(H,E)": cf_he,
                    }
                )
                cf_by_cat[c] = cf_combine(cf_by_cat[c], cf_he)
        selected = max(cf_by_cat.items(), key=lambda kv: kv[1])[0]
        return {"cf_by_cat": cf_by_cat, "selected": selected, "details": details}

    undertone = infer_group(["F01", "F02", "F03"])
    skin = infer_group(["F04", "F05", "F06"])
    depth = infer_group(["F07", "F08", "F09"])

    skin_sorted = sorted(skin["cf_by_cat"].items(), key=lambda kv: kv[1], reverse=True)
    cfa_cat, cfa = skin_sorted[0]
    cfb = skin_sorted[1][1]
    delta = cfa - cfb
    threshold = 0.05
    if delta >= threshold and cfa_cat == "Oily":
        finish = "Matte"
    elif delta >= threshold and cfa_cat == "Dry":
        finish = "Glow"
    else:
        finish = "Matte" if skin["cf_by_cat"]["Oily"] >= skin["cf_by_cat"]["Dry"] else "Glow"

    return {"undertone": undertone, "skin": skin, "depth": depth, "finish": finish}


def _infer_needs(
    need_tables: NeedTables,
    answers_by_code: dict[str, str],
    cf_user_by_code: dict[str, float],
) -> dict[str, float]:
    def match_answer(query: str, mapping: dict[str, float]) -> float:
        match = _best_match_key(query, list(mapping.keys()))
        if match is None:
            raise KeyError(f"Jawaban tidak ditemukan pada bobot pakar: {query}")
        return float(mapping[match])

    k01_values: list[float] = []
    for code in ["F04", "F06", "F13"]:
        ans = answers_by_code[code]
        candidates = [a for (c, a) in need_tables.k01_by_evidence_answer.keys() if c == code]
        m = _best_match_key(ans, candidates)
        if m is None:
            raise KeyError(f"Jawaban tidak ditemukan pada bobot pakar K01: {code}={ans}")
        cf_p = float(need_tables.k01_by_evidence_answer[(code, m)])
        k01_values.append(float(cf_user_by_code[code]) * cf_p)
    cf_k01 = cf_combine_many(k01_values)

    cf_k02 = float(cf_user_by_code["F12"]) * match_answer(answers_by_code["F12"], need_tables.k02_by_answer)
    cf_k03 = float(cf_user_by_code["F13"]) * match_answer(answers_by_code["F13"], need_tables.k03_by_answer)
    cf_k04 = float(cf_user_by_code["F10"]) * match_answer(answers_by_code["F10"], need_tables.k04_by_answer)
    cf_k05 = cf_combine_many(
        [
            float(cf_user_by_code["F10"]) * match_answer(answers_by_code["F10"], need_tables.k05_from_f10_by_answer),
            float(cf_user_by_code["F11"]) * match_answer(answers_by_code["F11"], need_tables.k05_from_f11_by_answer),
        ]
    )

    return {
        "K01 Oil Control": cf_k01,
        "K02 Hydration": cf_k02,
        "K03 Long-wear": cf_k03,
        "K04 Acne-Friendly": cf_k04,
        "K05 Sensitive-Friendly": cf_k05,
    }


def _score_products(
    products: list[dict[str, Any]],
    undertone_selected: str,
    depth_selected: str,
    finish_selected: str,
    skor_profil: float,
    needs: dict[str, float],
    coverage_filter: str,
) -> pd.DataFrame:
    denom = float(sum(needs.values()))
    lam = 0.5
    rows: list[dict[str, Any]] = []

    allowed_coverages: set[str] | None
    if coverage_filter == "Tidak ada":
        allowed_coverages = None
    else:
        allowed_coverages = {coverage_filter}

    for p in products:
        coverage = _clean_cell_text(str(p.get("Coverage", "")))
        if allowed_coverages is not None and coverage not in allowed_coverages:
            continue

        prod_undertone = _clean_cell_text(str(p.get("Undertone", "")))
        prod_depth = _clean_cell_text(str(p.get("Depth", "")))
        prod_finish = _clean_cell_text(str(p.get("Finish", "")))

        match_undertone = 1.0 if prod_undertone == undertone_selected else 0.2
        match_depth = _match_depth(depth_selected, prod_depth)
        match_finish = 1.0 if prod_finish == finish_selected else 0.0

        skor_atribut = skor_profil * match_undertone * match_depth * match_finish

        match_k01 = _level_to_indicator(str(p.get("Oil Control", "")))
        match_k02 = _level_to_indicator(str(p.get("Hydration", "")))
        match_k03 = _level_to_indicator(str(p.get("Longwear", "")))
        match_k04 = _level_to_indicator(str(p.get("Acne-Friendly", "")))
        match_k05 = _level_to_indicator(str(p.get("Sensitive-Friendly", "")))

        numer = (
            needs["K01 Oil Control"] * match_k01
            + needs["K02 Hydration"] * match_k02
            + needs["K03 Long-wear"] * match_k03
            + needs["K04 Acne-Friendly"] * match_k04
            + needs["K05 Sensitive-Friendly"] * match_k05
        )
        need_factor = 0.0 if denom == 0 else numer / denom
        skor_final = skor_atribut * (lam + (1 - lam) * need_factor)

        brand = _clean_cell_text(str(p.get("Brand", "")))
        varian = _clean_cell_text(str(p.get("Varian", "")))
        shade = _clean_cell_text(str(p.get("Shade", "")))
        name = " - ".join([x for x in [brand, varian, shade] if x])

        rows.append(
            {
                "Produk": name,
                "Brand": brand,
                "Varian": varian,
                "Shade": shade,
                "Undertone": prod_undertone,
                "Depth": prod_depth,
                "Finish": prod_finish,
                "Coverage": coverage,
                "match_undertone": match_undertone,
                "match_depth": match_depth,
                "match_finish": match_finish,
                "K01": match_k01,
                "K02": match_k02,
                "K03": match_k03,
                "K04": match_k04,
                "K05": match_k05,
                "need_factor": need_factor,
                "Skor_atribut": skor_atribut,
                "Skor_final": skor_final,
                "Presentase (%)": skor_final * 100.0,
            }
        )

    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values("Skor_final", ascending=False).reset_index(drop=True)
        df.insert(0, "Rank", range(1, len(df) + 1))
    return df


@st.cache_data(show_spinner=False)
def load_datasets(cf_doc_path_str: str, product_doc_path_str: str) -> dict[str, Any]:
    cf_doc_path = Path(cf_doc_path_str)
    product_doc_path = Path(product_doc_path_str)
    questions, cf_user_scale, profile_tables, need_tables = _parse_cf_doc(cf_doc_path)
    products = _parse_products(product_doc_path)
    return {
        "questions": questions,
        "cf_user_scale": cf_user_scale,
        "profile_tables": profile_tables,
        "need_tables": need_tables,
        "products": products,
    }


def main() -> None:
    st.set_page_config(page_title="Uji Coba Sistem (Certainty Factor)", layout="wide")
    st.title("Uji Coba Sistem Rekomendasi Cushion (Certainty Factor)")

    with st.sidebar:
        st.subheader("Sumber Data")
        cf_doc_path = st.text_input("Tabel CF (OUTPUT_REVISI_TABEL_CF_v3.docx)", value=str(ROOT_DIR / "OUTPUT_REVISI_TABEL_CF_v3.docx"))
        product_doc_path = st.text_input("Dataset Produk (DATA CUSHION (1).docx)", value=str(ROOT_DIR / "DATA CUSHION (1).docx"))

    data = load_datasets(cf_doc_path, product_doc_path)
    questions: list[Question] = data["questions"]
    cf_user_scale: list[tuple[str, float]] = data["cf_user_scale"]

    st.caption(f"Pertanyaan: {len(questions)} | Produk: {len(data['products'])}")

    cf_user_map = {k: float(v) for k, v in cf_user_scale}

    st.subheader("Input Jawaban")

    st.markdown("**Coverage produk yang anda gunakan?**")
    coverage_filter = st.selectbox(
        "Coverage produk yang anda gunakan?",
        options=["-- pilih jawaban --", "High", "Medium to High", "Tidak ada"],
        index=0,
        key="coverage_filter",
        label_visibility="collapsed",
    )

    answers_by_code: dict[str, str] = {}
    conf_by_code: dict[str, str] = {}

    col_left, col_right = st.columns(2)
    for i, q in enumerate(questions):
        col = col_left if i % 2 == 0 else col_right
        with col:
            conf_labels = _conf_labels_for_question(q.code, cf_user_scale)
            ans, conf = _render_question_input(i + 1, q, conf_labels)
            answers_by_code[q.code] = ans
            conf_by_code[q.code] = conf

    cta1, cta2 = st.columns([0.7, 0.3])
    with cta1:
        if st.button("Hitung & Rekomendasikan", type="primary"):
            st.session_state["submitted"] = True
    with cta2:
        if st.button("Reset"):
            for k in list(st.session_state.keys()):
                if k.startswith(("ans_F", "conf_F")) or k in {"submitted", "coverage_filter"}:
                    del st.session_state[k]
            st.rerun()

    if not st.session_state.get("submitted"):
        return

    missing: list[str] = []
    if coverage_filter == "-- pilih jawaban --":
        missing.append("Coverage")
    for q in questions:
        if answers_by_code.get(q.code) == "-- pilih jawaban --":
            missing.append(q.code)
            continue
        if conf_by_code.get(q.code) == "-- pilih keyakinan --":
            missing.append(q.code)
    if missing:
        uniq = sorted(set(missing), key=lambda x: (0, x) if x == "Coverage" else (1, int(x[1:]) if x[1:].isdigit() else 999))
        st.error("Semua pertanyaan wajib diisi (jawaban + tingkat keyakinan). Yang belum lengkap: " + ", ".join(uniq))
        return

    cf_user_by_code = {code: float(cf_user_map[conf_by_code[code]]) for code in answers_by_code.keys()}

    try:
        profile = _infer_profile(data["profile_tables"], answers_by_code, cf_user_by_code)
        needs = _infer_needs(data["need_tables"], answers_by_code, cf_user_by_code)
    except Exception as e:
        st.error(str(e))
        return

    undertone_selected = profile["undertone"]["selected"]
    skin_selected = profile["skin"]["selected"]
    depth_selected = profile["depth"]["selected"]
    finish_selected = profile["finish"]

    cf_skin_selected = float(profile["skin"]["cf_by_cat"][skin_selected])
    cf_undertone_selected = float(profile["undertone"]["cf_by_cat"][undertone_selected])
    cf_depth_selected = float(profile["depth"]["cf_by_cat"][depth_selected])
    skor_profil = cf_skin_selected * cf_undertone_selected * cf_depth_selected

    st.subheader("Hasil Profil User")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Undertone", undertone_selected, f"CF={cf_undertone_selected:.6f}")
    c2.metric("Jenis Kulit", skin_selected, f"CF={cf_skin_selected:.6f}")
    c3.metric("Depth", depth_selected, f"CF={cf_depth_selected:.6f}")
    c4.metric("Finish", finish_selected)

    st.write(f"Skor_profil = {cf_skin_selected:.6f} × {cf_undertone_selected:.6f} × {cf_depth_selected:.6f} = {skor_profil:.6f}")

    st.subheader("Hasil Kebutuhan Produk (CF)")
    df_needs = pd.DataFrame([{"Kebutuhan": k, "CF": float(v)} for k, v in needs.items()]).sort_values("CF", ascending=False)
    st.dataframe(df_needs, use_container_width=True, hide_index=True)

    st.subheader(f"Rekomendasi Produk (Coverage={coverage_filter})")
    df_products = _score_products(
        products=data["products"],
        undertone_selected=undertone_selected,
        depth_selected=depth_selected,
        finish_selected=finish_selected,
        skor_profil=skor_profil,
        needs=needs,
        coverage_filter=coverage_filter,
    )
    if df_products.empty:
        st.warning(f"Tidak ada produk yang lolos filter Coverage={coverage_filter}.")
    else:
        st.dataframe(df_products.head(30), use_container_width=True, hide_index=True)

    with st.expander("Detail Perhitungan CF Profil (CF(H,E) dan Combine)"):
        df_detail = pd.DataFrame(profile["undertone"]["details"] + profile["skin"]["details"] + profile["depth"]["details"])
        st.dataframe(df_detail, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
