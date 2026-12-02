import collections
import csv
import hashlib
import hmac
import io
import json
import re
import threading
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import streamlit as st

st.set_page_config(
    page_title="ParcelMatcher · Dopasowywanie paczek",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ==================== LOGOWANIE UŻYTKOWNIKÓW ====================
def require_login() -> None:
    if st.session_state.get("authenticated"):
        return

    st.title("🔐 Logowanie · ParcelMatcher")
    st.caption("Aplikacja jest chroniona. Zaloguj się na swoje konto, aby uzyskać dostęp.")

    raw_users = st.secrets.get("users", {})
    users = dict(raw_users) if hasattr(raw_users, "items") else {}

    if not users:
        st.warning(
            "Brak skonfigurowanych użytkowników w `st.secrets` (`[users]`). "
            "Dodaj konta w ustawieniach hostingu (lub w `.streamlit/secrets.toml`), aby włączyć logowanie."
        )
        st.stop()

    with st.form("login_form"):
        username = st.text_input("Login").strip()
        password = st.text_input("Hasło", type="password")
        submitted = st.form_submit_button("Zaloguj się", type="primary")

    if submitted:
        expected_password = str(users.get(username, ""))
        if expected_password and hmac.compare_digest(password, expected_password):
            st.session_state["authenticated"] = True
            st.session_state["current_user"] = username
            st.rerun()
        else:
            st.error("Nieprawidłowy login lub hasło.")

    st.stop()


require_login()

# ==================== KONFIGURACJA I STAŁE ====================
MAX_FILE_SIZE_MB = 25
YELLOW_THRESHOLD = 0.75
ORANGE_THRESHOLD = 0.80
MAX_NAME_ONLY_SCORE = 0.92  # Nazwy bez potwierdzenia kodem nie dostają 100%

BASE_DIR = Path(__file__).parent
RULES_PATH = BASE_DIR / "reguly.json"
HISTORY_PATH = BASE_DIR / "historia_dopasowan.json"
FILE_LOCK = threading.Lock()

# Kolory Excel
ORANGE_FILL = PatternFill("solid", fgColor="F4B183")
YELLOW_FILL = PatternFill("solid", fgColor="FFE699")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")
BLUE_FILL = PatternFill("solid", fgColor="D9E1F2")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
ZEBRA_FILL = PatternFill("solid", fgColor="F9FAFC")
NO_FILL = PatternFill(fill_type=None)

HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
SECTION_FONT = Font(color="1F4E78", bold=True, size=12)
BOLD_FONT = Font(bold=True)
THIN_SIDE = Side(border_style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }
    div[data-testid="stMetric"] {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 14px 18px;
        border-radius: 12px;
        box-shadow: 0 1px 2px rgba(0, 0, 0, 0.03);
    }
    div[data-testid="stMetric"] * {
        color: #0f172a !important;
    }
    .compare-box {
        background-color: #ffffff !important;
        border: 1px solid #cbd5e1;
        border-left: 5px solid #2563eb !important;
        padding: 12px 16px;
        border-radius: 8px;
        margin-bottom: 10px;
        font-size: 0.94rem;
        line-height: 1.45;
    }
    .compare-box, .compare-box * {
        color: #0f172a !important;
    }
    .compare-box.target {
        background-color: #f0fdf4 !important;
        border-color: #86efac;
        border-left: 5px solid #16a34a !important;
    }
    .compare-box.target, .compare-box.target * {
        color: #0f172a !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==================== EKSTRAKCJA KODÓW I TOKENÓW ====================
def clean_text(value) -> str:
    return str(value or "").strip()


def is_valid_isbn10(code: str) -> bool:
    """Weryfikuje sumę kontrolną 10-znakowego numeru ISBN-10."""
    if len(code) != 10 or not code[:9].isdigit():
        return False
    last = code[9].upper()
    if not (last.isdigit() or last == "X"):
        return False
    total = sum((10 - idx) * int(ch) for idx, ch in enumerate(code[:9]))
    total += 10 if last == "X" else int(last)
    return total % 11 == 0


def extract_codes(value) -> collections.Counter:
    """
    Zwraca wielozbiór kodów produktów:
    - EAN-13 / ISBN-13 / GTIN-14 / UPC-A (12-14 cyfr)
    - ISBN-10 (10 znaków z poprawną sumą kontrolną, także z myślnikami/spacjami)
    - EAN-8 (8 cyfr)
    """
    text = clean_text(value)
    found: list[str] = []

    for m in re.finditer(r"(?<!\d)\d{12,14}(?!\d)", text):
        found.append(m.group(0))

    for m in re.finditer(r"(?<![0-9A-Za-z])(?:\d[\s-]?){9}[\dXx](?![0-9A-Za-z])", text):
        normalized = re.sub(r"[\s-]", "", m.group(0)).upper()
        if is_valid_isbn10(normalized):
            found.append(f"ISBN10:{normalized}")

    for m in re.finditer(r"(?<!\d)\d{8}(?!\d)", text):
        found.append(f"EAN8:{m.group(0)}")

    return collections.Counter(found)


def normalize_phrases(text_lower: str) -> str:
    """Normalizuje zapis niezależnie od przecinków, myślników i łamania wiersza."""
    text_lower = clean_text(text_lower).lower().replace("–", "-").replace("—", "-")
    text_lower = re.sub(r"\b(\d+)\s*w\s*(\d+)\b", r"\1w\2", text_lower)
    # Nawiasy i interpunkcja nie niosą informacji o produkcie.
    text_lower = re.sub(r"[\(\)\[\]{}:,;|/\\]+", " ", text_lower)
    text_lower = re.sub(r"[-_]+", " ", text_lower)
    return re.sub(r"\s+", " ", text_lower).strip()


# Słowa pochodzące z opisów/statusów eksportu, a nie z nazwy towaru.
NOISE_NAME_TOKENS = {
    "empik", "inpost", "klocki", "szt", "sztuk", "opak", "opakowanie", "tom",
    "pomarańczowy", "pomaranczowy", "żółty", "zolty", "zielony", "czerwony",
    "dokładne", "dokladne", "nazwy", "nazwa", "produktów", "produktow",
    "produkt", "zgodność", "zgodnosc", "metoda", "brak", "dopasowania",
    "procent", "proc", "status", "system", "inpost", "numer", "paczki",
}


def extract_name_tokens(value) -> collections.Counter:
    """Tokeny nazwy produktu; ignoruje kody, identyfikatory i metadane raportu."""
    text = normalize_phrases(value)
    # ISBN/EAN/GTIN i identyfikatory w nawiasach nie powinny obniżać zgodności nazw.
    text = re.sub(r"(?<!\d)\d{8,14}(?!\d)", " ", text)
    text = re.sub(r"(?<![0-9a-z])(?:\d[\s-]?){9}[\dx](?![0-9a-z])", " ", text)
    tokens = re.findall(r"[a-ząćęłńóśźż]+|\d{2,7}", text)
    return collections.Counter(t for t in tokens if t not in NOISE_NAME_TOKENS)


def code_containment(a: collections.Counter, b: collections.Counter) -> tuple[float, int, bool]:
    """Zgodność kodów odporna na dodatkowy ISBN/produkt w jednej paczce."""
    if not a or not b:
        return 0.0, 0, False
    common = sum((a & b).values())
    smaller = min(sum(a.values()), sum(b.values()))
    ratio = common / smaller if smaller else 0.0
    # Cały krótszy zbiór kodów jest zawarty w dłuższym: dodatkowy kod nie jest konfliktem.
    contained = common == smaller
    return ratio, common, contained


def strong_name_match(a: collections.Counter, b: collections.Counter) -> bool:
    """Czy opisy mają wystarczająco dużo wspólnych, charakterystycznych tokenów."""
    if not a or not b:
        return False
    common = sum((a & b).values())
    shorter = min(sum(a.values()), sum(b.values()))
    return common >= 2 and common / max(1, shorter) >= 0.60


def similarity(a: collections.Counter, b: collections.Counter) -> tuple[float, int]:
    """Porównanie wielozbiorów: uwzględnia duplikaty i liczbę sztuk."""
    if not a or not b:
        return 0.0, 0
    common = sum((a & b).values())
    denom = max(sum(a.values()), sum(b.values()))
    return (common / denom if denom else 0.0), common


def hungarian_max(weights: list[list[float]]) -> dict[int, int]:
    """Algorytm węgierski dla prostokątnej macierzy maksymalizującej wynik (wagi w [0, 1])."""
    n = len(weights)
    if n == 0:
        return {}
    m = len(weights[0]) if weights else 0
    if m == 0:
        return {}

    size = max(n, m)
    max_w = 1.0
    cost = [[max_w for _ in range(size + 1)] for _ in range(size + 1)]
    for i in range(n):
        for j in range(m):
            w = max(0.0, min(1.0, float(weights[i][j])))
            cost[i + 1][j + 1] = max_w - w

    u = [0.0] * (size + 1)
    v = [0.0] * (size + 1)
    p = [0] * (size + 1)
    way = [0] * (size + 1)

    for i in range(1, size + 1):
        p[0] = i
        j0 = 0
        minv = [float("inf")] * (size + 1)
        used = [False] * (size + 1)
        while True:
            used[j0] = True
            i0 = p[j0]
            delta = float("inf")
            j1 = 0
            for j in range(1, size + 1):
                if not used[j]:
                    cur = cost[i0][j] - u[i0] - v[j]
                    if cur < minv[j]:
                        minv[j] = cur
                        way[j] = j0
                    if minv[j] < delta:
                        delta = minv[j]
                        j1 = j
            for j in range(size + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while True:
            j1 = way[j0]
            p[j0] = p[j1]
            j0 = j1
            if j0 == 0:
                break

    result: dict[int, int] = {}
    for j in range(1, size + 1):
        i = p[j]
        if 1 <= i <= n and 1 <= j <= m:
            result[i - 1] = j - 1
    return result


def find_header_row(ws, required_words: list[str], max_rows: int = 8) -> int | None:
    for r in range(1, min(ws.max_row, max_rows) + 1):
        vals = [clean_text(c.value).lower() for c in ws[r]]
        joined = " | ".join(vals)
        if all(word.lower() in joined for word in required_words):
            return r
    return None


def find_col(ws, header_row: int, needles: list[str], fallback: int) -> int:
    for c in range(1, ws.max_column + 1):
        val = clean_text(ws.cell(header_row, c).value).lower()
        if any(n.lower() in val for n in needles):
            return c
    return fallback


# ==================== REGUŁY I HISTORIA DOPASOWAŃ ====================
def content_signature(value) -> str:
    """Stabilny podpis opisu oparty na kodach i tokenach produktów."""
    tokens = extract_name_tokens(value)
    codes = extract_codes(value)
    parts = [f"C:{code}:{count}" for code, count in sorted(codes.items())]
    parts += [f"T:{token}:{count}" for token, count in sorted(tokens.items())]
    return "|".join(parts)


def _read_json_list(path: Path) -> list[dict]:
    with FILE_LOCK:
        try:
            if not path.exists():
                return []
            data = json.loads(path.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except (OSError, ValueError):
            return []


def _write_json_list(path: Path, items: list[dict]) -> None:
    with FILE_LOCK:
        path.write_text(
            json.dumps(items, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )


def load_rules() -> list[dict]:
    return _read_json_list(RULES_PATH)


def save_rule(source_description: str, target_description: str) -> None:
    src_sig = content_signature(source_description)
    tgt_sig = content_signature(target_description)
    if not src_sig or not tgt_sig:
        return

    src_codes = extract_codes(source_description)
    tgt_codes = extract_codes(target_description)
    if (
        src_codes
        and tgt_codes
        and not (src_codes & tgt_codes)
        and not strong_name_match(extract_name_tokens(source_description), extract_name_tokens(target_description))
    ):
        return

    rules = load_rules()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    user = st.session_state.get("current_user", "unknown")

    for r in rules:
        if isinstance(r, dict) and r.get("source") == src_sig and r.get("target") == tgt_sig:
            r["uses"] = int(r.get("uses", 1)) + 1
            r["updated_at"] = now_str
            r["updated_by"] = user
            _write_json_list(RULES_PATH, rules)
            return

    rules.append({
        "source": src_sig,
        "target": tgt_sig,
        "source_preview": clean_text(source_description)[:120],
        "target_preview": clean_text(target_description)[:120],
        "uses": 1,
        "created_at": now_str,
        "updated_at": now_str,
        "created_by": user,
    })
    _write_json_list(RULES_PATH, rules)


def delete_rule_at(index: int) -> None:
    rules = load_rules()
    if 0 <= index < len(rules):
        rules.pop(index)
        _write_json_list(RULES_PATH, rules)


def get_rules_snapshot() -> tuple[tuple[str, str], ...]:
    rules = load_rules()
    pairs = []
    for r in rules:
        if isinstance(r, dict) and isinstance(r.get("source"), str) and isinstance(r.get("target"), str):
            pairs.append((r["source"], r["target"]))
    return tuple(sorted(set(pairs)))


def load_history() -> list[dict]:
    return _read_json_list(HISTORY_PATH)


def append_history_entry(
    file1_name: str,
    file2_name: str,
    sheet1: str,
    sheet2: str,
    results: list[dict],
) -> None:
    history = load_history()
    total = len(results)
    counts = collections.Counter(r["status"] for r in results)
    matched = total - counts["Brak dopasowania"]
    entry = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "user": st.session_state.get("current_user", "unknown"),
        "file_inpost": file1_name,
        "file_system": file2_name,
        "sheet_inpost": sheet1,
        "sheet_system": sheet2,
        "total": total,
        "matched": matched,
        "rate_pct": round((matched / total * 100) if total else 0.0, 1),
        "exact": counts["Dokładne"],
        "orange": counts["Pomarańczowy"],
        "yellow": counts["Żółty"],
        "manual": counts["Ręczne"],
        "unmatched": counts["Brak dopasowania"],
    }
    history.insert(0, entry)
    _write_json_list(HISTORY_PATH, history[:100])


# ==================== SILNIK DOPASOWYWANIA (2 OSOBNE PLIKI) ====================
@st.cache_data(show_spinner=False)
def run_analysis(
    file1_hash: str,
    file2_hash: str,
    file1_bytes: bytes,
    file2_bytes: bytes,
    sheet1_name: str,
    sheet2_name: str,
    rules_snapshot: tuple,
):
    _ = (file1_hash, file2_hash)
    wb1 = openpyxl.load_workbook(io.BytesIO(file1_bytes), data_only=True)
    wb2 = openpyxl.load_workbook(io.BytesIO(file2_bytes), data_only=True)

    ws1 = wb1[sheet1_name]
    ws2 = wb2[sheet2_name]

    h1 = find_header_row(ws1, ["numer", "opis"]) or 2
    h2 = find_header_row(ws2, ["numer", "zawartość"]) or 2

    nn_col = find_col(ws1, h1, ["numer nn", "numer"], 3)
    desc1_col = find_col(ws1, h1, ["opis", "zawartość"], 4)
    label_col = find_col(ws1, h1, ["numer etykiety", "etykieta"], 5)
    parcel_col = find_col(ws2, h2, ["numer paczki", "numer"], 2)
    desc2_col = find_col(ws2, h2, ["zawartość", "opis"], 3)

    first = []
    for r in range(h1 + 1, ws1.max_row + 1):
        nn = ws1.cell(r, nn_col).value
        desc = ws1.cell(r, desc1_col).value
        if nn is not None and clean_text(desc):
            clean_desc = clean_text(desc)
            first.append({
                "row": r,
                "nn": clean_text(nn),
                "desc": clean_desc,
                "codes": extract_codes(clean_desc),
                "tokens": extract_name_tokens(clean_desc),
                "signature": content_signature(clean_desc),
            })

    second = []
    for r in range(h2 + 1, ws2.max_row + 1):
        parcel = ws2.cell(r, parcel_col).value
        desc = ws2.cell(r, desc2_col).value
        if parcel is not None and clean_text(desc):
            clean_desc = clean_text(desc)
            second.append({
                "row": r,
                "parcel": clean_text(parcel),
                "desc": clean_desc,
                "codes": extract_codes(clean_desc),
                "tokens": extract_name_tokens(clean_desc),
                "signature": content_signature(clean_desc),
            })

    wb1.close()
    wb2.close()

    saved_pairs = set(rules_snapshot)
    weights = []
    details = {}

    for i, a in enumerate(first):
        row_weights = []
        for j, b in enumerate(second):
            ca, cb = a["codes"], b["codes"]
            ta, tb = a["tokens"], b["tokens"]
            codes_conflict = bool(ca and cb and ca != cb)

            # 1. Zapamiętana reguła
            if (
                (a["signature"], b["signature"]) in saved_pairs
                and a["signature"]
                and b["signature"]
                and not (ca and cb and not (ca & cb))
            ):
                common_cnt = max(1, sum((ca & cb).values()) if (ca and cb) else 1)
                score = 1.0
                row_weights.append(min(1.0, score + min(0.05, common_cnt * 0.005)))
                details[(i, j)] = {
                    "score": score,
                    "common": common_cnt,
                    "diff": abs(sum(ca.values()) - sum(cb.values())) if (ca and cb) else 0,
                    "exact": not codes_conflict,
                    "method": "zapamiętana reguła",
                }
                continue

            code_score, code_common, codes_contained = code_containment(ca, cb)
            text_score, text_common = similarity(ta, tb) if (ta and tb) else (0.0, 0)
            names_are_strong = strong_name_match(ta, tb)

            # Kody są dowodem nadrzędnym, ale dodatkowy ISBN w jednej paczce
            # nie może zablokować dopasowania całej paczki.
            if ca and cb:
                total_diff = abs(sum(ca.values()) - sum(cb.values()))
                if ca == cb:
                    score = 1.0
                    common = code_common
                    exact = True
                    method = "kody produktów (100%)"
                elif codes_contained:
                    # Np. 5 wspólnych ISBN + 1 dodatkowy ISBN w pliku System.
                    score = min(0.98, 0.90 + 0.08 * code_score)
                    common = code_common
                    exact = False
                    method = "kody produktów (dodatkowy kod)"
                elif code_common > 0:
                    score = min(0.95, max(code_score, 0.75 * code_score + 0.25 * text_score))
                    common = code_common
                    exact = False
                    method = "kody produktów (częściowe)"
                elif names_are_strong:
                    # Różne EAN-y/identyfikatory mogą opisywać ten sam produkt
                    # (np. numer katalogowy LEGO vs EAN sklepu).
                    score = min(MAX_NAME_ONLY_SCORE, max(text_score, 0.85))
                    common = text_common
                    exact = False
                    method = "nazwy produktów (różne kody)"
                else:
                    score = min(0.65, text_score * 0.65)
                    common = text_common
                    exact = False
                    method = "konflikt kodów"
            else:
                total_diff = abs(sum(ta.values()) - sum(tb.values()))
                if text_score > 0 and sum(ta.values()) >= 2 and sum(tb.values()) >= 2:
                    score = min(MAX_NAME_ONLY_SCORE, text_score * MAX_NAME_ONLY_SCORE)
                    common = text_common
                    exact = False
                    method = "nazwy produktów"
                else:
                    score = 0.0
                    common = 0
                    exact = False
                    method = "brak"

            # Lekka premia za większą liczbę wspólnych elementów w macierzy węgierskiej,
            # aby np. paczka z 6 wspólnymi kodami miała wyższy priorytet niż z 1 kodem.
            tie_breaker = min(0.04, common * 0.005) if common > 0 else 0.0
            row_weights.append(min(1.0, score + tie_breaker))

            details[(i, j)] = {
                "score": score,
                "common": common,
                "diff": total_diff,
                "exact": exact,
                "method": method,
            }
        weights.append(row_weights)

    assignment = hungarian_max(weights)
    results = []
    for i, a in enumerate(first):
        j = assignment.get(i)
        detail = details.get((i, j), {}) if j is not None else {}
        status = "Brak dopasowania"
        parcel = None
        target_desc = ""

        if j is not None and detail.get("common", 0) > 0:
            score = detail["score"]
            common = detail["common"]
            diff = detail["diff"]
            if detail["exact"]:
                status = "Dokładne"
                parcel = second[j]["parcel"]
                target_desc = second[j]["desc"]
            elif diff == 1 and score >= ORANGE_THRESHOLD:
                status = "Pomarańczowy"
                parcel = second[j]["parcel"]
                target_desc = second[j]["desc"]
            elif common >= 3 and score >= YELLOW_THRESHOLD:
                status = "Pomarańczowy" if diff == 1 else "Żółty"
                parcel = second[j]["parcel"]
                target_desc = second[j]["desc"]
            elif score >= YELLOW_THRESHOLD:
                status = "Żółty"
                parcel = second[j]["parcel"]
                target_desc = second[j]["desc"]

        results.append({
            "first_index": i,
            "second_index": j if parcel else None,
            "row": a["row"],
            "nn": a["nn"],
            "desc": a["desc"],
            "target_desc": target_desc,
            "parcel": parcel,
            "status": status,
            "score": detail.get("score", 0.0),
            "common": detail.get("common", 0),
            "method": detail.get("method", "brak"),
        })

    meta = {
        "h1": h1,
        "h2": h2,
        "nn_col": nn_col,
        "desc1_col": desc1_col,
        "label_col": label_col,
        "parcel_col": parcel_col,
        "desc2_col": desc2_col,
        "total_inpost": len(first),
        "total_system": len(second),
    }
    return results, first, second, meta


# ==================== EKSPORT RAPORTÓW ====================
def append_summary_sheet(
    wb,
    file1_name: str,
    file2_name: str,
    sheet1_name: str,
    sheet2_name: str,
    results: list[dict],
    meta: dict,
):
    report_name = "Raport podsumowujący"
    if report_name in wb.sheetnames:
        del wb[report_name]

    ws = wb.create_sheet(title=report_name)
    ws.views.sheetView[0].showGridLines = True

    total = len(results)
    counts = collections.Counter(r["status"] for r in results)
    matched = total - counts["Brak dopasowania"]
    match_rate = (matched / total) if total else 0.0
    methods = collections.Counter(r["method"] for r in results if r["parcel"])

    ws["A1"] = "RAPORT DOPASOWYWANIA PACZEK"
    ws["A1"].font = Font(color="1F4E78", bold=True, size=15)
    ws["A2"] = (
        f"Wygenerowano: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | "
        f"Użytkownik: {st.session_state.get('current_user', 'unknown')}"
    )
    ws["A2"].font = Font(color="595959", italic=True, size=10)

    ws["A4"] = "1. PODSUMOWANIE OPERACJI"
    ws["A4"].font = SECTION_FONT

    summary_rows = [
        ("Plik źródłowy (InPost)", f"{file1_name} [{sheet1_name}]"),
        ("Plik docelowy (System)", f"{file2_name} [{sheet2_name}]"),
        ("Pozycje w pliku InPost", meta.get("total_inpost", total)),
        ("Pozycje w pliku System", meta.get("total_system", 0)),
        ("Łącznie dopasowanych paczek", matched),
        ("Skuteczność dopasowania", match_rate),
        ("Status: Dokładne (100% kody)", counts["Dokładne"]),
        ("Status: Pomarańczowy (różnica 1 szt., >=80%)", counts["Pomarańczowy"]),
        (f"Status: Żółty (>={int(YELLOW_THRESHOLD * 100)}%)", counts["Żółty"]),
        ("Status: Ręczne", counts["Ręczne"]),
        ("Status: Brak dopasowania", counts["Brak dopasowania"]),
    ]

    ws.cell(5, 1, "Metryka").fill = HEADER_FILL
    ws.cell(5, 1).font = HEADER_FONT
    ws.cell(5, 2, "Wartość").fill = HEADER_FILL
    ws.cell(5, 2).font = HEADER_FONT

    for idx, (label, val) in enumerate(summary_rows, start=6):
        c1 = ws.cell(idx, 1, label)
        c2 = ws.cell(idx, 2, val)
        c1.border = CELL_BORDER
        c2.border = CELL_BORDER
        if idx % 2 == 1:
            c1.fill = ZEBRA_FILL
            c2.fill = ZEBRA_FILL
        if label == "Skuteczność dopasowania":
            c2.number_format = "0.0%"
            c2.font = BOLD_FONT

    ws["D4"] = "2. METODY DOPASOWANIA"
    ws["D4"].font = SECTION_FONT
    ws.cell(5, 4, "Metoda").fill = HEADER_FILL
    ws.cell(5, 4).font = HEADER_FONT
    ws.cell(5, 5, "Liczba paczek").fill = HEADER_FILL
    ws.cell(5, 5).font = HEADER_FONT

    method_items = list(methods.items()) if methods else [("Brak dopasowań", 0)]
    for idx, (m_name, m_cnt) in enumerate(method_items, start=6):
        c1 = ws.cell(idx, 4, m_name)
        c2 = ws.cell(idx, 5, m_cnt)
        c1.border = CELL_BORDER
        c2.border = CELL_BORDER

    table_start = 19
    ws.cell(table_start - 1, 1, "3. SZCZEGÓŁOWE WYNIKI DOPASOWANIA").font = SECTION_FONT

    headers = [
        "Wiersz",
        "Numer NN",
        "Przypisany numer paczki",
        "Status",
        "Zgodność",
        "Wspólne elementy",
        "Metoda",
        "Opis InPost",
        "Opis System",
    ]
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(table_start, col_idx, title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = CELL_BORDER

    status_fills = {
        "Dokładne": GREEN_FILL,
        "Pomarańczowy": ORANGE_FILL,
        "Żółty": YELLOW_FILL,
        "Ręczne": BLUE_FILL,
        "Brak dopasowania": RED_FILL,
    }

    for offset, r in enumerate(results, start=1):
        row_num = table_start + offset
        row_values = [
            r["row"],
            r["nn"],
            r["parcel"] or "Brak dopasowania",
            r["status"],
            r["score"],
            r["common"],
            r["method"],
            r["desc"],
            r.get("target_desc", ""),
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row_num, col_idx, val)
            cell.border = CELL_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(col_idx in (8, 9)))
            if col_idx == 4 and r["status"] in status_fills:
                cell.fill = status_fills[r["status"]]
                cell.font = BOLD_FONT
            elif col_idx == 5:
                cell.number_format = "0%"
                cell.alignment = Alignment(horizontal="right", vertical="top")

    ws.freeze_panes = f"A{table_start + 1}"
    ws.auto_filter.ref = f"A{table_start}:I{table_start + len(results)}"

    col_widths = {
        "A": 12,
        "B": 22,
        "C": 26,
        "D": 22,
        "E": 14,
        "F": 18,
        "G": 24,
        "H": 48,
        "I": 48,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width


def build_excel_output(
    file1_bytes: bytes,
    file1_name: str,
    file2_name: str,
    sheet1_name: str,
    sheet2_name: str,
    results: list[dict],
    meta: dict,
    include_report_sheet: bool = True,
) -> bytes:
    """Buduje wynikowy Excel na bazie Pliku 1 (InPost) z uzupełnioną kolumną etykiet."""
    wb = openpyxl.load_workbook(io.BytesIO(file1_bytes))
    ws = wb[sheet1_name]
    label_col = meta["label_col"]

    for res in results:
        cell = ws.cell(res["row"], label_col)
        cell.value = None
        cell.comment = None
        cell.fill = NO_FILL

    for res in results:
        cell = ws.cell(res["row"], label_col)
        parcel = res["parcel"]
        if parcel:
            cell.value = parcel
            if res["status"] == "Pomarańczowy":
                cell.fill = ORANGE_FILL
            elif res["status"] == "Żółty":
                cell.fill = YELLOW_FILL
            elif res["status"] == "Ręczne":
                cell.fill = BLUE_FILL

            cell.comment = Comment(
                f"Status: {res['status']}. Zgodność: {res['score']:.0%}. "
                f"Wspólne elementy: {res['common']}. Metoda: {res['method']}.",
                "ParcelMatcher",
            )
        else:
            cell.value = "Brak dopasowania"
            cell.comment = Comment(
                "Nie znaleziono wystarczająco pewnego dopasowania na podstawie kodów produktów "
                "(EAN-13, EAN-8, ISBN-13, ISBN-10) lub nazw. Sprawdź ręcznie.",
                "ParcelMatcher",
            )

    col_letter = openpyxl.utils.get_column_letter(label_col)
    ws.column_dimensions[col_letter].width = max(
        ws.column_dimensions[col_letter].width or 0, 27
    )

    if include_report_sheet:
        append_summary_sheet(wb, file1_name, file2_name, sheet1_name, sheet2_name, results, meta)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    wb.close()
    return out.getvalue()


def build_csv_report(results: list[dict]) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow([
        "Wiersz",
        "Numer NN",
        "Przypisany numer paczki",
        "Status",
        "Zgodność (%)",
        "Wspólne elementy",
        "Metoda",
        "Opis InPost",
        "Opis System",
    ])
    for r in results:
        writer.writerow([
            r["row"],
            r["nn"],
            r["parcel"] or "Brak dopasowania",
            r["status"],
            f"{r['score'] * 100:.0f}%",
            r["common"],
            r["method"],
            r["desc"],
            r.get("target_desc", ""),
        ])
    return buf.getvalue().encode("utf-8-sig")


def inspect_xlsx(file_bytes: bytes) -> list[str]:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    return names


# ==================== PANEL BOCZNY (SIDEBAR) ====================
with st.sidebar:
    st.header("📦 ParcelMatcher")
    st.caption(f"Użytkownik: **{st.session_state.get('current_user', 'unknown')}**")
    if st.button("🚪 Wyloguj", use_container_width=True):
        st.session_state["authenticated"] = False
        st.session_state.pop("current_user", None)
        st.session_state.pop("working_results", None)
        st.session_state.pop("active_key", None)
        st.rerun()

    st.divider()

    st.subheader("1. Plik bez etykiet (InPost)")
    uploaded_inpost = st.file_uploader(
        "Wgraj 1. plik Excel (.xlsx) — 1 arkusz",
        type=["xlsx"],
        key="uploader_inpost",
        help=f"Maksymalny rozmiar pliku: {MAX_FILE_SIZE_MB} MB",
    )

    sheet1 = None
    file1_bytes = None
    file1_hash = None

    if uploaded_inpost:
        file1_bytes = uploaded_inpost.getvalue()
        size1_mb = len(file1_bytes) / (1024 * 1024)
        if size1_mb > MAX_FILE_SIZE_MB:
            st.error(f"Plik 1 przekracza limit {MAX_FILE_SIZE_MB} MB ({size1_mb:.1f} MB).")
            st.stop()
        file1_hash = hashlib.sha256(file1_bytes).hexdigest()
        try:
            sheets1 = inspect_xlsx(file1_bytes)
        except Exception:
            st.error("Nie udało się odczytać Pliku 1 (.xlsx).")
            st.stop()

        if len(sheets1) == 1:
            sheet1 = sheets1[0]
            st.caption(f"Arkusz: **{sheet1}**")
        else:
            sheet1 = st.selectbox("Wybierz arkusz w Pliku 1", sheets1, index=0, key="sel_sheet1")

    st.subheader("2. Plik z numerami (System)")
    uploaded_system = st.file_uploader(
        "Wgraj 2. plik Excel (.xlsx) — 1 arkusz",
        type=["xlsx"],
        key="uploader_system",
        help=f"Maksymalny rozmiar pliku: {MAX_FILE_SIZE_MB} MB",
    )

    sheet2 = None
    file2_bytes = None
    file2_hash = None

    if uploaded_system:
        file2_bytes = uploaded_system.getvalue()
        size2_mb = len(file2_bytes) / (1024 * 1024)
        if size2_mb > MAX_FILE_SIZE_MB:
            st.error(f"Plik 2 przekracza limit {MAX_FILE_SIZE_MB} MB ({size2_mb:.1f} MB).")
            st.stop()
        file2_hash = hashlib.sha256(file2_bytes).hexdigest()
        try:
            sheets2 = inspect_xlsx(file2_bytes)
        except Exception:
            st.error("Nie udało się odczytać Pliku 2 (.xlsx).")
            st.stop()

        if len(sheets2) == 1:
            sheet2 = sheets2[0]
            st.caption(f"Arkusz: **{sheet2}**")
        else:
            sheet2 = st.selectbox("Wybierz arkusz w Pliku 2", sheets2, index=0, key="sel_sheet2")

    st.divider()
    rules_count = len(load_rules())
    history_count = len(load_history())
    c_sb1, c_sb2 = st.columns(2)
    c_sb1.metric("Reguły", rules_count)
    c_sb2.metric("Historia", history_count)
    st.caption(
        f"Progi: Żółty ≥ {int(YELLOW_THRESHOLD * 100)}%, "
        f"Pomarańczowy ≥ {int(ORANGE_THRESHOLD * 100)}% (różnica 1 szt.)"
    )


# ==================== GŁÓWNY EKRAN ====================
st.title("📦 ParcelMatcher · Dopasowywanie paczek (2 pliki)")

if not uploaded_inpost or not uploaded_system:
    st.info("👈 Wgraj **oba pliki Excel (`.xlsx`)** w panelu po lewej stronie, aby rozpocząć.")
    c_status1, c_status2 = st.columns(2)
    with c_status1:
        if uploaded_inpost:
            st.success(f"✅ Plik 1 (InPost): **{uploaded_inpost.name}**")
        else:
            st.warning("⏳ Oczekiwanie na Plik 1 (paczki bez etykiet / InPost)")
    with c_status2:
        if uploaded_system:
            st.success(f"✅ Plik 2 (System): **{uploaded_system.name}**")
        else:
            st.warning("⏳ Oczekiwanie na Plik 2 (prawidłowe numery paczek / System)")

    st.divider()
    col_a, col_b, col_c = st.columns(3)
    with col_a:
        st.markdown("#### 1. Pełna obsługa kodów")
        st.write("Rozpoznaje EAN-13, EAN-8, ISBN-13, ISBN-10 oraz tokeny nazw — bez fałszywych 100% przy różnych kodach.")
    with col_b:
        st.markdown("#### 2. Optymalne parowanie 1-do-1")
        st.write("Algorytm węgierski i blokady w formularzu ręcznym gwarantują brak duplikacji numerów etykiet.")
    with col_c:
        st.markdown("#### 3. Raport i historia")
        st.write("Generuje uzupełniony Plik 1 z arkuszem podsumowującym, raport CSV oraz historię dopasowań.")
    st.stop()

current_key = (file1_hash, file2_hash, sheet1, sheet2)

try:
    rules_snap = get_rules_snapshot()
    results, first, second, meta = run_analysis(
        file1_hash, file2_hash, file1_bytes, file2_bytes, sheet1, sheet2, rules_snap
    )
except Exception:
    st.error("Wystąpił błąd podczas analizy plików. Upewnij się, że arkusze mają nagłówki (Numer, Opis / Zawartość).")
    st.stop()

if (
    st.session_state.get("active_key") != current_key
    or "working_results" not in st.session_state
):
    st.session_state["active_key"] = current_key
    st.session_state["working_results"] = [dict(x) for x in results]

working_results = st.session_state["working_results"]
total_rows = len(working_results)
counts = collections.Counter(x["status"] for x in working_results)
matched_total = total_rows - counts["Brak dopasowania"]
progress_val = (matched_total / total_rows) if total_rows else 0.0

st.progress(
    progress_val,
    text=f"Dopasowano {matched_total} z {total_rows} paczek ({progress_val * 100:.1f}%)",
)

m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Dokładne", counts["Dokładne"])
m2.metric("Pomarańczowe", counts["Pomarańczowy"])
m3.metric("Żółte", counts["Żółty"])
m4.metric("Ręczne", counts["Ręczne"])
m5.metric("Brak dopasowania", counts["Brak dopasowania"])

tab_results, tab_manual, tab_export, tab_history, tab_diag = st.tabs([
    "📊 Wyniki i weryfikacja",
    f"🛠️ Ręczne dopasowanie ({counts['Brak dopasowania']})",
    "📥 Raport i eksport",
    "🕒 Historia dopasowań",
    "⚙️ Reguły i diagnostyka",
])

# ==================== ZAKŁADKA 1: WYNIKI ====================
with tab_results:
    f1, f2 = st.columns([2, 3])
    with f1:
        status_filter = st.multiselect(
            "Filtruj po statusie",
            ["Dokładne", "Pomarańczowy", "Żółty", "Ręczne", "Brak dopasowania"],
            default=["Dokładne", "Pomarańczowy", "Żółty", "Ręczne", "Brak dopasowania"],
        )
    with f2:
        search_query = st.text_input(
            "Szukaj po numerze NN, numerze paczki lub fragmencie opisu",
            placeholder="np. 632000... albo tytuł książki",
        ).strip().lower()

    filtered = [
        r for r in working_results
        if r["status"] in status_filter
        and (
            not search_query
            or search_query in r["nn"].lower()
            or search_query in (r["parcel"] or "").lower()
            or search_query in r["desc"].lower()
            or search_query in r.get("target_desc", "").lower()
        )
    ]

    table_data = [
        {
            "Wiersz": r["row"],
            "Numer NN": r["nn"],
            "Numer paczki": r["parcel"] or "Brak dopasowania",
            "Status": r["status"],
            "Zgodność": f"{r['score']:.0%}",
            "Wspólne": r["common"],
            "Metoda": r["method"],
            "Opis InPost": r["desc"],
            "Opis System": r.get("target_desc", ""),
        }
        for r in filtered
    ]
    st.dataframe(table_data, use_container_width=True, hide_index=True, height=460)


# ==================== ZAKŁADKA 2: RĘCZNE DOPASOWANIE ====================
with tab_manual:
    c_man_top1, c_man_top2 = st.columns([3, 1])
    with c_man_top1:
        show_mode = st.radio(
            "Zakres pozycji do korekty:",
            ["Tylko brak dopasowania", "Wszystkie poza dokładnymi (Żółte, Pomarańczowe, Ręczne, Brak)"],
            horizontal=True,
        )
    with c_man_top2:
        if st.button("↩️ Resetuj ręczne zmiany", use_container_width=True):
            st.session_state["working_results"] = [dict(x) for x in results]
            st.rerun()

    only_unmatched = show_mode == "Tylko brak dopasowania"
    candidates = (
        [r for r in working_results if not r["parcel"]]
        if only_unmatched
        else [r for r in working_results if r["status"] != "Dokładne"]
    )

    candidate_rows = {r["row"] for r in candidates}
    locked_parcels = {
        r["parcel"]
        for r in working_results
        if r["parcel"] and r["row"] not in candidate_rows
    }
    second_by_idx = {idx: s for idx, s in enumerate(second)}

    if not candidates:
        st.success("Brak pozycji wymagających ręcznej korekty w wybranym widoku.")
    else:
        with st.form("manual_form"):
            manual_choices = {}
            for r in candidates:
                current_parcel = r["parcel"]
                available_options = ["— pozostaw bez dopasowania —"]
                label_to_item = {}

                for idx, s in second_by_idx.items():
                    if s["parcel"] not in locked_parcels or s["parcel"] == current_parcel:
                        opt_label = f'#{idx + 1} | {s["parcel"]} | {s["desc"][:90]}'
                        available_options.append(opt_label)
                        label_to_item[opt_label] = s

                default_idx = 0
                if current_parcel:
                    for i_opt, opt in enumerate(available_options):
                        item = label_to_item.get(opt)
                        if item and item["parcel"] == current_parcel:
                            default_idx = i_opt
                            break

                st.markdown(
                    f'<div class="compare-box"><strong>Wiersz {r["row"]} · NN: {r["nn"]} · Status: {r["status"]}</strong><br>'
                    f'📦 <span>InPost:</span> {r["desc"]}</div>',
                    unsafe_allow_html=True,
                )
                if r.get("target_desc"):
                    st.markdown(
                        f'<div class="compare-box target"><strong>Aktualnie przypisano: {r["parcel"]}</strong><br>'
                        f'✅ <span>System:</span> {r["target_desc"]}</div>',
                        unsafe_allow_html=True,
                    )

                selected = st.selectbox(
                    f"Przypisz paczkę dla wiersza {r['row']}",
                    available_options,
                    index=default_idx,
                    key=f"manual_{file1_hash}_{file2_hash}_{r['row']}",
                    label_visibility="collapsed",
                )
                manual_choices[r["row"]] = label_to_item.get(selected)
                st.divider()

            submitted = st.form_submit_button("💾 Zapisz ręczne dopasowania", type="primary")

        if submitted:
            chosen_parcels = [item["parcel"] for item in manual_choices.values() if item]
            duplicates_in_form = [
                p for p, cnt in collections.Counter(chosen_parcels).items() if cnt > 1
            ]
            conflicts_with_locked = [p for p in chosen_parcels if p in locked_parcels]

            if duplicates_in_form:
                st.error(
                    f"Ten sam numer paczki został wybrany wielokrotnie w formularzu: {', '.join(duplicates_in_form)}."
                )
            elif conflicts_with_locked:
                st.error(
                    f"Wybrano numer paczki przypisany już do innej zatwierdzonej pozycji: {', '.join(conflicts_with_locked)}."
                )
            else:
                first_by_row = {x["row"]: x for x in first}
                for r in working_results:
                    row_num = r["row"]
                    if row_num in manual_choices:
                        chosen_item = manual_choices[row_num]
                        if chosen_item:
                            if r["parcel"] != chosen_item["parcel"] or r["status"] == "Brak dopasowania":
                                r["parcel"] = chosen_item["parcel"]
                                r["target_desc"] = chosen_item["desc"]
                                r["status"] = "Ręczne"
                                r["score"] = 1.0
                                r["common"] = 1
                                r["method"] = "ręcznie"
                                src_item = first_by_row.get(row_num)
                                if src_item:
                                    save_rule(src_item["desc"], chosen_item["desc"])
                        else:
                            r["parcel"] = None
                            r["target_desc"] = ""
                            r["status"] = "Brak dopasowania"
                            r["score"] = 0.0
                            r["common"] = 0
                            r["method"] = "brak"

                st.session_state["working_results"] = working_results
                st.success("Zapisano ręczne poprawki! Wszystkie numery paczek są unikalne.")
                st.rerun()


# ==================== ZAKŁADKA 3: RAPORT I EKSPORT ====================
with tab_export:
    st.subheader("Eksport gotowego raportu")
    st.write("Wygeneruj uzupełniony Plik 1 z kompletem przypisań i statystykami skuteczności.")

    col_opt1, col_opt2 = st.columns(2)
    with col_opt1:
        include_summary_tab = st.checkbox(
            "Dołącz arkusz «Raport podsumowujący» do pliku Excel",
            value=True,
        )
    with col_opt2:
        log_to_history = st.checkbox(
            "Zapisz tę sesję w historii dopasowań po wygenerowaniu",
            value=True,
        )

    col_exp1, col_exp2 = st.columns(2)

    with col_exp1:
        st.markdown("#### 📗 Uzupełniony Plik 1 Excel (.xlsx)")
        st.caption("Uzupełnia kolumnę etykiet w Pliku 1, koloruje statusy, dodaje komentarze i arkusz podsumowujący.")
        try:
            excel_bytes = build_excel_output(
                file1_bytes,
                uploaded_inpost.name,
                uploaded_system.name,
                sheet1,
                sheet2,
                working_results,
                meta,
                include_report_sheet=include_summary_tab,
            )
            if st.download_button(
                "⬇️ Pobierz gotowy raport Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"{Path(uploaded_inpost.name).stem}_raport.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            ) and log_to_history:
                append_history_entry(
                    uploaded_inpost.name, uploaded_system.name, sheet1, sheet2, working_results
                )
        except Exception:
            st.error("Nie udało się wygenerować pliku Excel.")

    with col_exp2:
        st.markdown("#### 📄 Zestawienie tabelaryczne (.csv)")
        st.caption("Lekki plik CSV (UTF-8-SIG, separator ;) gotowy do importu lub dalszej analizy.")
        csv_bytes = build_csv_report(working_results)
        if st.download_button(
            "⬇️ Pobierz raport CSV (.csv)",
            data=csv_bytes,
            file_name=f"{Path(uploaded_inpost.name).stem}_raport.csv",
            mime="text/csv",
            use_container_width=True,
        ) and log_to_history:
            append_history_entry(
                uploaded_inpost.name, uploaded_system.name, sheet1, sheet2, working_results
            )

    st.divider()
    st.markdown("#### Podgląd podsumowania raportu")
    method_counts = collections.Counter(r["method"] for r in working_results if r["parcel"])
    c_rep1, c_rep2 = st.columns(2)
    with c_rep1:
        st.write("**Rozkład statusów:**")
        st.json({
            "Łącznie pozycji": total_rows,
            "Dopasowane": matched_total,
            "Skuteczność": f"{progress_val * 100:.1f}%",
            "Dokładne": counts["Dokładne"],
            "Pomarańczowe": counts["Pomarańczowy"],
            "Żółte": counts["Żółty"],
            "Ręczne": counts["Ręczne"],
            "Brak dopasowania": counts["Brak dopasowania"],
        })
    with c_rep2:
        st.write("**Użyte metody dopasowania:**")
        st.json(dict(method_counts) if method_counts else {"Brak dopasowań": 0})


# ==================== ZAKŁADKA 4: HISTORIA DOPASOWAŃ ====================
with tab_history:
    st.subheader("Historia wcześniejszych dopasowań")
    st.write("Zestawienie wygenerowanych raportów i skuteczności parowania z poprzednich sesji.")

    if st.button("➕ Zapisz bieżący stan do historii teraz"):
        append_history_entry(
            uploaded_inpost.name, uploaded_system.name, sheet1, sheet2, working_results
        )
        st.success("Dodano wpis do historii dopasowań.")
        st.rerun()

    history_items = load_history()
    if not history_items:
        st.info("Historia jest jeszcze pusta. Zapisz bieżący stan lub pobierz gotowy raport.")
    else:
        hist_table = [
            {
                "Data i czas": h.get("timestamp", ""),
                "Użytkownik": h.get("user", ""),
                "Pliki": f"{h.get('file_inpost', '')} → {h.get('file_system', '')}",
                "Dopasowane": f"{h.get('matched', 0)} / {h.get('total', 0)}",
                "Skuteczność": f"{h.get('rate_pct', 0)}%",
                "Dokładne": h.get("exact", 0),
                "Pomarańczowe": h.get("orange", 0),
                "Żółte": h.get("yellow", 0),
                "Ręczne": h.get("manual", 0),
                "Brak": h.get("unmatched", 0),
            }
            for h in history_items
        ]
        st.dataframe(hist_table, use_container_width=True, hide_index=True)

        st.download_button(
            "⬇️ Pobierz historię dopasowań (JSON)",
            data=json.dumps(history_items, ensure_ascii=False, indent=2).encode("utf-8"),
            file_name="historia_dopasowan.json",
            mime="application/json",
        )


# ==================== ZAKŁADKA 5: REGUŁY I DIAGNOSTYKA ====================
with tab_diag:
    st.subheader("Wykryta struktura obu plików")
    st.write({
        "Plik 1 (InPost)": uploaded_inpost.name,
        "Arkusz Pliku 1": sheet1,
        "Wiersz nagłówka (Plik 1)": meta["h1"],
        "Kolumna Numer NN": openpyxl.utils.get_column_letter(meta["nn_col"]),
        "Kolumna Opis (Plik 1)": openpyxl.utils.get_column_letter(meta["desc1_col"]),
        "Kolumna docelowa Etykieta": openpyxl.utils.get_column_letter(meta["label_col"]),
        "Plik 2 (System)": uploaded_system.name,
        "Arkusz Pliku 2": sheet2,
        "Wiersz nagłówka (Plik 2)": meta["h2"],
        "Kolumna Numer paczki": openpyxl.utils.get_column_letter(meta["parcel_col"]),
        "Kolumna Zawartość (Plik 2)": openpyxl.utils.get_column_letter(meta["desc2_col"]),
    })

    st.divider()
    st.subheader("Zarządzanie zapamiętanymi regułami (reguly.json)")
    current_rules = load_rules()
    st.write(f"Liczba zapisanych reguł: **{len(current_rules)}**")

    if current_rules:
        for idx, rule in enumerate(current_rules):
            c_r1, c_r2 = st.columns([5, 1])
            with c_r1:
                src_prev = rule.get("source_preview") or rule.get("source", "")[:90]
                tgt_prev = rule.get("target_preview") or rule.get("target", "")[:90]
                uses = rule.get("uses", 1)
                st.markdown(
                    f"**#{idx + 1}** (użyć: {uses}) · `InPost:` {src_prev}  \n"
                    f"↳ `System:` {tgt_prev}"
                )
            with c_r2:
                if st.button("🗑️ Usuń", key=f"del_rule_{idx}"):
                    delete_rule_at(idx)
                    st.rerun()

        st.download_button(
            "⬇️ Pobierz kopię zapasową reguly.json",
            data=json.dumps(current_rules, ensure_ascii=False, indent=2).encode("utf-8"),
            file_name="reguly.json",
            mime="application/json",
        )
