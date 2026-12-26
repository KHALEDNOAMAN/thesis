"""
Kho tra cứu nhanh và kiểm chứng nguồn học thuật thật (Academic Source Catalog).

Chức năng chính:
- Nạp kho nguồn chuẩn hóa từ references/quick_sources.toml bằng tomllib (stdlib Python 3.11+).
- Kiểm tra chữ số kiểm tra toán học ISBN-10 (mod 11) và ISBN-13 (mod 10) để chặn mã ISBN bịa đặt.
- Tìm kiếm và xếp hạng nguồn theo TF-IDF (scikit-learn) kết hợp khớp từ khóa/không dấu tiếng Việt.
- Định dạng chuỗi trích dẫn danh mục TLTK (APA 7 và IEEE) dùng *nhan đề* tương thích trực tiếp
  với docx_helpers.add_reference_list, cùng chuỗi trích dẫn trong văn bản (in-text citation).
"""
from __future__ import annotations

import argparse
import json
import pathlib
import re
import sys
import tomllib
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from typing import Any

DEFAULT_CATALOG_PATH = (
    pathlib.Path(__file__).resolve().parent.parent / "references" / "quick_sources.toml"
)

VALID_DOMAINS = frozenset(
    {
        "linear_algebra",
        "calculus_analysis",
        "probability_statistics_regression",
        "algorithms_cs",
        "operating_systems_networks",
        "databases_software_eng",
        "machine_learning_ai",
        "political_theory_vn",
        "research_methodology_standards",
    }
)
VALID_LANGUAGES = frozenset({"vi", "en"})
VALID_TYPES = frozenset({"book", "standard", "document"})

_ID_RE = re.compile(r"^[a-z0-9][a-z0-9_\-]{1,63}$")
_DOI_RE = re.compile(r"^10\.\d{4,9}/\S+$")
_ISBN_ALLOWED_RE = re.compile(r"^[0-9Xx\-\s]+$")
_FORBIDDEN_DASHES = ("\u2014", "\u2013")
_PLACEHOLDER_MARKERS = ("TODO", "TBD", "PLACEHOLDER", "LOREM IPSUM")


def _strip_accents(text: str) -> str:
    """Bỏ dấu tiếng Việt để hỗ trợ tìm kiếm không dấu mà vẫn giữ đúng chữ cái gốc."""
    normalized = unicodedata.normalize("NFD", text.replace("đ", "d").replace("Đ", "D"))
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def validate_isbn(isbn: str) -> bool:
    """Kiểm tra toán học chữ số kiểm tra ISBN-10 (mod 11) và ISBN-13 (mod 10).

    Lý do kiểm tra nghiêm ngặt: ngăn chặn việc chèn mã ISBN gõ nhầm hoặc bịa đặt vào
    tài liệu học thuật. Chỉ chấp nhận chữ số, khoảng trắng, dấu gạch nối và ký tự X ở vị trí cuối ISBN-10.
    """
    if not isinstance(isbn, str):
        return False
    raw = isbn.strip()
    if not raw or not _ISBN_ALLOWED_RE.match(raw):
        return False

    cleaned = re.sub(r"[\-\s]", "", raw).upper()
    if len(cleaned) == 10:
        if not cleaned[:9].isdigit() or not (cleaned[9].isdigit() or cleaned[9] == "X"):
            return False
        total = 0
        for idx, ch in enumerate(cleaned):
            val = 10 if ch == "X" else int(ch)
            total += (10 - idx) * val
        return total % 11 == 0

    if len(cleaned) == 13:
        if not cleaned.isdigit() or not cleaned.startswith(("978", "979")):
            return False
        total = sum((1 if idx % 2 == 0 else 3) * int(ch) for idx, ch in enumerate(cleaned))
        return total % 10 == 0

    return False


def load_catalog(path: str | None = None) -> list[dict[str, Any]]:
    """Đọc danh sách nguồn học thuật từ tệp TOML (mặc định: references/quick_sources.toml)."""
    catalog_path = pathlib.Path(path).resolve() if path else DEFAULT_CATALOG_PATH
    if not catalog_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy tệp kho nguồn: {catalog_path}")

    raw_text = catalog_path.read_text(encoding="utf-8")
    data = tomllib.loads(raw_text)
    sources = data.get("sources", [])
    if not isinstance(sources, list):
        raise ValueError("Khóa [[sources]] trong tệp TOML phải là danh sách bảng.")
    return [dict(item) for item in sources]


def _entry_to_search_text(entry: dict[str, Any]) -> str:
    """Ghép các trường tìm kiếm quan trọng kèm bản không dấu để tăng độ phủ truy vấn song ngữ."""
    parts = [
        str(entry.get("id", "")),
        str(entry.get("domain", "")).replace("_", " "),
        str(entry.get("title", "")),
        " ".join(str(a) for a in entry.get("authors", [])),
        str(entry.get("publisher", "")),
        str(entry.get("year", "")),
        " ".join(str(kw) for kw in entry.get("keywords", [])),
    ]
    joined = " ".join(parts)
    folded = _strip_accents(joined)
    return f"{joined} {folded}"


def _tokenize_simple(text: str) -> set[str]:
    return set(re.findall(r"[a-z0-9]+", _strip_accents(text.lower())))


def _tfidf_scores(corpus: list[str], query_text: str) -> list[float]:
    """Tính độ tương đồng cosine TF-IDF bằng scikit-learn, có dự phòng bag-of-words nếu từ vựng rỗng."""
    if not corpus:
        return []
    try:
        from sklearn.feature_extraction.text import TfidfVectorizer
        from sklearn.metrics.pairwise import linear_kernel

        vec = TfidfVectorizer(lowercase=True, ngram_range=(1, 2), token_pattern=r"(?u)\b\w+\b")
        matrix = vec.fit_transform(corpus + [query_text])
        sims = linear_kernel(matrix[-1:], matrix[:-1]).ravel()
        return [float(x) for x in sims]
    except Exception:
        q_tokens = _tokenize_simple(query_text)
        if not q_tokens:
            return [0.0] * len(corpus)
        scores: list[float] = []
        for doc in corpus:
            d_tokens = _tokenize_simple(doc)
            if not d_tokens:
                scores.append(0.0)
                continue
            inter = len(q_tokens & d_tokens)
            scores.append(inter / ((len(q_tokens) * len(d_tokens)) ** 0.5))
        return scores


def search_sources(
    query: str = "",
    domain: str | None = None,
    language: str | None = None,
    limit: int = 10,
    path: str | None = None,
) -> list[dict[str, Any]]:
    """Tìm kiếm và xếp hạng nguồn học thuật theo TF-IDF kết hợp khớp từ khóa, tác giả và lĩnh vực."""
    entries = load_catalog(path=path)

    if domain:
        dom_norm = domain.strip().lower()
        entries = [e for e in entries if str(e.get("domain", "")).lower() == dom_norm]
    if language:
        lang_norm = language.strip().lower()
        entries = [e for e in entries if str(e.get("language", "")).lower() == lang_norm]

    max_results = max(0, int(limit))
    if not entries or max_results == 0:
        return []

    q_clean = (query or "").strip()
    if not q_clean:
        return entries[:max_results]

    q_folded = _strip_accents(q_clean.lower())
    q_tokens = _tokenize_simple(q_clean)
    query_expanded = f"{q_clean} {q_folded}"
    corpus = [_entry_to_search_text(e) for e in entries]
    tfidf_vals = _tfidf_scores(corpus, query_expanded)

    scored: list[tuple[float, int, dict[str, Any]]] = []
    for idx, (entry, tfidf_sim) in enumerate(zip(entries, tfidf_vals)):
        kw_bonus = 0.0
        title_folded = _strip_accents(str(entry.get("title", "")).lower())
        authors_folded = _strip_accents(" ".join(entry.get("authors", [])).lower())
        dom_folded = str(entry.get("domain", "")).replace("_", " ").lower()
        keywords_folded = [_strip_accents(str(k).lower()) for k in entry.get("keywords", [])]

        if q_folded in title_folded:
            kw_bonus += 0.45
        if q_folded in authors_folded:
            kw_bonus += 0.35
        if q_folded in dom_folded:
            kw_bonus += 0.25
        for kw in keywords_folded:
            if q_folded == kw:
                kw_bonus += 0.50
            elif q_folded in kw or kw in q_folded:
                kw_bonus += 0.20

        # Thưởng khớp theo từng token để xử lý truy vấn nhiều từ tiếng Việt / tiếng Anh
        if q_tokens:
            entry_tokens = _tokenize_simple(corpus[idx])
            overlap = len(q_tokens & entry_tokens) / len(q_tokens)
            kw_bonus += 0.30 * overlap

        total_score = tfidf_sim + kw_bonus
        if total_score > 0.0:
            scored.append((total_score, int(entry.get("year", 0)), entry))

    scored.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return [item[2] for item in scored[:max_results]]


def _ensure_single_period(text: str) -> str:
    stripped = text.strip()
    if not stripped:
        return ""
    return stripped if stripped.endswith(".") else f"{stripped}."


def _format_authors_apa7(authors: list[str]) -> str:
    """Định dạng danh sách tác giả theo APA 7 (hỗ trợ cả >20 tác giả theo quy tắc rút gọn dấu ba chấm)."""
    cleaned = [a.strip() for a in authors if str(a).strip()]
    if not cleaned:
        return ""
    if len(cleaned) == 1:
        return cleaned[0]
    if len(cleaned) == 2:
        return f"{cleaned[0]}, & {cleaned[1]}"
    if len(cleaned) <= 20:
        return f"{', '.join(cleaned[:-1])}, & {cleaned[-1]}"
    return f"{', '.join(cleaned[:19])}, ... {cleaned[-1]}"


def _to_ieee_author(author: str) -> str:
    """Chuyển 'Họ, T. T.' sang 'T. T. Họ' theo chuẩn IEEE; giữ nguyên tên tổ chức hoặc tên tiếng Việt."""
    raw = author.strip()
    if ", " in raw:
        last, rest = raw.split(", ", 1)
        return f"{rest.strip()} {last.strip()}"
    return raw


def _format_authors_ieee(authors: list[str], language: str = "en") -> str:
    """Định dạng danh sách tác giả theo IEEE (từ 7 tác giả trở lên rút gọn bằng et al.)."""
    converted = [_to_ieee_author(a) for a in authors if str(a).strip()]
    if not converted:
        return ""
    if len(converted) == 1:
        return converted[0]
    conj = "và" if language == "vi" else "and"
    if len(converted) == 2:
        return f"{converted[0]} {conj} {converted[1]}"
    if len(converted) <= 6:
        return f"{', '.join(converted[:-1])}, {conj} {converted[-1]}"
    return f"{converted[0]} et al."


def format_citation(entry: dict[str, Any], style: str = "apa7", index: int = 1) -> str:
    """Định dạng mục Tài liệu tham khảo chuẩn APA 7 hoặc IEEE với *nhan đề* tương thích add_reference_list."""
    style_norm = style.strip().lower()
    if style_norm not in ("apa7", "apa", "ieee"):
        raise ValueError(f"Chuẩn trích dẫn không được hỗ trợ: {style!r} (chỉ hỗ trợ 'apa7' hoặc 'ieee').")

    authors = list(entry.get("authors", []))
    year = entry.get("year", "")
    title = str(entry.get("title", "")).strip()
    edition = str(entry.get("edition", "")).strip()
    publisher = str(entry.get("publisher", "")).strip()
    doi = str(entry.get("doi", "")).strip()
    language = str(entry.get("language", "en")).strip().lower()

    if style_norm in ("apa7", "apa"):
        auth_str = _ensure_single_period(_format_authors_apa7(authors))
        ed_part = f" ({edition})" if edition else ""
        pub_str = _ensure_single_period(publisher)
        doi_part = f" https://doi.org/{doi}" if doi else ""
        return f"{auth_str} ({year}). *{title}*{ed_part}. {pub_str}{doi_part}".strip()

    # Chuẩn IEEE
    auth_str = _format_authors_ieee(authors, language=language)
    ed_part = f", {edition}" if edition else ""
    doi_part = f", doi: {doi}" if doi else ""
    return f"[{index}] {auth_str}, *{title}*{ed_part}. {publisher}, {year}{doi_part}."


def _extract_surname(author: str) -> str:
    """Lấy họ tác giả tiếng Anh ('Montgomery, D. C.' -> 'Montgomery') hoặc giữ nguyên tên tổ chức/tiếng Việt."""
    raw = author.strip()
    if ", " in raw:
        return raw.split(", ", 1)[0].strip()
    return raw


def format_intext(entry: dict[str, Any], style: str = "apa7", index: int = 1) -> str:
    """Tạo chuỗi trích dẫn trong văn bản (in-text citation) chuẩn APA 7 hoặc IEEE."""
    style_norm = style.strip().lower()
    if style_norm not in ("apa7", "apa", "ieee"):
        raise ValueError(f"Chuẩn trích dẫn không được hỗ trợ: {style!r} (chỉ hỗ trợ 'apa7' hoặc 'ieee').")

    if style_norm == "ieee":
        return f"[{index}]"

    authors = [_extract_surname(a) for a in entry.get("authors", []) if str(a).strip()]
    year = entry.get("year", "")
    language = str(entry.get("language", "en")).strip().lower()
    if not authors:
        return f"({year})"
    if len(authors) == 1:
        return f"({authors[0]}, {year})"
    if len(authors) == 2:
        return f"({authors[0]} & {authors[1]}, {year})"
    et_al = "và cộng sự" if language == "vi" else "et al."
    return f"({authors[0]} {et_al}, {year})"


def verify_citation_entry(entry: dict[str, Any]) -> tuple[bool, list[str]]:
    """Kiểm định tính hợp lệ toàn diện của một bản ghi nguồn trong quick_sources.toml."""
    errors: list[str] = []
    if not isinstance(entry, dict):
        return False, ["Bản ghi nguồn phải là dict."]

    src_id = entry.get("id", "")
    if not isinstance(src_id, str) or not _ID_RE.match(src_id):
        errors.append(f"Trường 'id' không hợp lệ: {src_id!r}")

    domain = entry.get("domain", "")
    if domain not in VALID_DOMAINS:
        errors.append(f"Trường 'domain' không nằm trong danh mục chuẩn: {domain!r}")

    language = entry.get("language", "")
    if language not in VALID_LANGUAGES:
        errors.append(f"Trường 'language' phải là 'vi' hoặc 'en', nhận được: {language!r}")

    src_type = entry.get("type", "")
    if src_type not in VALID_TYPES:
        errors.append(f"Trường 'type' phải thuộc {sorted(VALID_TYPES)}, nhận được: {src_type!r}")

    authors = entry.get("authors")
    if not isinstance(authors, list) or not authors or not all(isinstance(a, str) and a.strip() for a in authors):
        errors.append("Trường 'authors' phải là danh sách chuỗi không rỗng.")

    year = entry.get("year")
    if not isinstance(year, int) or isinstance(year, bool) or not (1800 <= year <= 2100):
        errors.append(f"Trường 'year' phải là số nguyên hợp lệ (1800-2100), nhận được: {year!r}")

    title = entry.get("title", "")
    if not isinstance(title, str) or not title.strip():
        errors.append("Trường 'title' không được rỗng.")
    else:
        if any(dash in title for dash in _FORBIDDEN_DASHES):
            errors.append(f"Trường 'title' chứa dấu em/en-dash cấm: {title!r}")
        upper_title = title.upper()
        if any(tok in upper_title for tok in _PLACEHOLDER_MARKERS):
            errors.append(f"Trường 'title' chứa chuỗi placeholder: {title!r}")

    edition = entry.get("edition", "")
    if not isinstance(edition, str):
        errors.append("Trường 'edition' phải là chuỗi.")

    publisher = entry.get("publisher", "")
    if not isinstance(publisher, str) or not publisher.strip():
        errors.append("Trường 'publisher' không được rỗng.")

    isbn = entry.get("isbn", "")
    if not isinstance(isbn, str):
        errors.append("Trường 'isbn' phải là chuỗi.")
    elif isbn.strip() and not validate_isbn(isbn):
        errors.append(f"Mã ISBN không đạt kiểm tra chữ số kiểm tra toán học: {isbn!r}")

    doi = entry.get("doi", "")
    if not isinstance(doi, str):
        errors.append("Trường 'doi' phải là chuỗi.")
    elif doi.strip() and not _DOI_RE.match(doi.strip()):
        errors.append(f"Định dạng DOI không hợp lệ: {doi!r}")

    keywords = entry.get("keywords")
    if not isinstance(keywords, list) or not keywords or not all(isinstance(k, str) and k.strip() for k in keywords):
        errors.append("Trường 'keywords' phải là danh sách chuỗi không rỗng.")

    return len(errors) == 0, errors


def verify_catalog(path: str | None = None) -> tuple[bool, dict[str, Any]]:
    """Kiểm định toàn bộ tệp quick_sources.toml (trùng ID, schema, ISBN, DOI, độ phủ domain)."""
    entries = load_catalog(path=path)
    seen_ids: set[str] = set()
    failures: list[str] = []
    isbn_count = 0
    doi_count = 0
    domains_found: dict[str, int] = {}

    for idx, entry in enumerate(entries, start=1):
        ok, errs = verify_citation_entry(entry)
        src_id = str(entry.get("id", f"<row-{idx}>"))
        if src_id in seen_ids:
            failures.append(f"[{src_id}] Trùng mã nguồn 'id'.")
        seen_ids.add(src_id)
        if not ok:
            for err in errs:
                failures.append(f"[{src_id}] {err}")
        if str(entry.get("isbn", "")).strip():
            isbn_count += 1
        if str(entry.get("doi", "")).strip():
            doi_count += 1
        dom = str(entry.get("domain", ""))
        domains_found[dom] = domains_found.get(dom, 0) + 1

    missing_domains = sorted(VALID_DOMAINS - set(domains_found.keys()))
    if missing_domains:
        failures.append(f"Thiếu nguồn cho các lĩnh vực: {missing_domains}")

    report = {
        "total_sources": len(entries),
        "valid_isbn_count": isbn_count,
        "valid_doi_count": doi_count,
        "domains": domains_found,
        "failures": failures,
    }
    return len(failures) == 0, report


def _fetch_json_url(url: str, timeout: float = 5.0) -> dict[str, Any]:
    """Gửi yêu cầu HTTP GET lịch sự bằng stdlib urllib.request (không thêm dependency ngoài)."""
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "ThesisAcademicStudio/1.2 (academic citation verification)",
            "Accept": "application/json",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _extract_api_surname(display_name: str) -> str:
    """Trích họ tác giả từ cả định dạng 'Anton, H.' lẫn 'Howard Anton' của OpenAlex / Open Library."""
    raw = display_name.strip()
    if not raw:
        return ""
    if "," in raw:
        return _strip_accents(raw.split(",", 1)[0].strip().lower())
    parts = [p.strip(".,") for p in raw.split() if p.strip(".,")]
    while len(parts) > 1 and parts[-1].lower() in ("jr", "sr", "ii", "iii", "iv", "phd", "md"):
        parts.pop()
    return _strip_accents(parts[-1].lower()) if parts else ""


def _title_token_similarity(title_a: str, title_b: str) -> float:
    ta = _tokenize_simple(title_a)
    tb = _tokenize_simple(title_b)
    if not ta or not tb:
        return 0.0
    inter = len(ta & tb)
    return (2.0 * inter) / (len(ta) + len(tb))


def verify_reference_online(entry: dict[str, Any], timeout: float = 5.0) -> dict[str, Any]:
    """Xác minh trực tuyến một nguồn học thuật qua Crossref và OpenAlex (kèm kiểm tra cờ thu hồi).

    Khắc phục điểm yếu khớp sai giáo trình khác tác giả: yêu cầu khớp cả họ tác giả/ISBN/DOI
    lẫn độ tương đồng nhan đề (>= 0.70), đồng thời trả về trạng thái `offline_unavailable`
    an toàn khi không có mạng hoặc bị giới hạn tốc độ API.
    """
    title = str(entry.get("title", "")).strip()
    doi = str(entry.get("doi", "")).strip()
    authors = [str(a).strip() for a in (entry.get("authors") or []) if str(a).strip()]
    expected_surnames = {_strip_accents(_extract_surname(a).lower()) for a in authors if _extract_surname(a)}

    result: dict[str, Any] = {
        "id": entry.get("id", ""),
        "title": title,
        "doi": doi,
        "status": "unverified",
        "matched_provider": None,
        "title_similarity": 0.0,
        "author_surname_matched": False,
        "is_retracted": False,
        "warnings": [],
    }

    network_errors: list[str] = []

    # 1. Nếu có DOI, ưu tiên tra cứu chính xác theo DOI trên Crossref và OpenAlex
    if doi:
        doi_enc = urllib.parse.quote(doi, safe="")
        try:
            cr_data = _fetch_json_url(f"https://api.crossref.org/works/{doi_enc}", timeout=timeout)
            msg = cr_data.get("message") or {}
            cr_titles = msg.get("title") or []
            cr_title = str(cr_titles[0]) if cr_titles else ""
            sim = _title_token_similarity(title, cr_title) if title else 1.0
            cr_authors = [
                _strip_accents(str(a.get("family") or a.get("name") or "").lower())
                for a in (msg.get("author") or [])
            ]
            author_ok = (not expected_surnames) or bool(expected_surnames & set(cr_authors))
            # Kiểm tra cờ thu hồi (retraction) từ trường update-to của Crossref
            retracted = any(
                "retract" in str(u.get("type") or "").lower()
                for u in (msg.get("update-to") or [])
                if isinstance(u, dict)
            )
            result["matched_provider"] = "crossref"
            result["title_similarity"] = round(sim, 3)
            result["author_surname_matched"] = author_ok
            result["is_retracted"] = retracted
            if retracted:
                result["status"] = "retracted"
                result["warnings"].append("Bài báo/nguồn này có dấu hiệu bị thu hồi (retracted) trên Crossref.")
                return result
            if sim >= 0.70 and author_ok:
                result["status"] = "verified"
                return result
            result["warnings"].append(
                f"Crossref khớp DOI nhưng nhan đề/tác giả chưa khớp chặt (sim={sim:.2f}, author_ok={author_ok})."
            )
        except (urllib.error.URLError, TimeoutError, OSError, ValueError) as exc:
            network_errors.append(f"Crossref: {exc}")

    # 2. Tra cứu OpenAlex theo DOI hoặc nhan đề (có lọc họ tác giả + cờ is_retracted)
    try:
        if doi:
            oa_url = f"https://api.openalex.org/works/https://doi.org/{urllib.parse.quote(doi, safe='')}"
            oa_resp = _fetch_json_url(oa_url, timeout=timeout)
            candidates = [oa_resp] if isinstance(oa_resp, dict) and oa_resp.get("id") else []
        else:
            q = urllib.parse.quote(title)
            oa_url = f"https://api.openalex.org/works?search={q}&per-page=3"
            oa_resp = _fetch_json_url(oa_url, timeout=timeout)
            candidates = list(oa_resp.get("results") or [])

        best_sim = result["title_similarity"]
        entry_year = str(entry.get("year") or "").strip()
        entry_edition = str(entry.get("edition") or "").strip()
        has_et_al_oa = any("et al" in a.lower() or "cộng sự" in a.lower() for a in authors)
        for cand in candidates:
            if not isinstance(cand, dict):
                continue
            cand_title = str(cand.get("display_name") or cand.get("title") or "")
            sim = _title_token_similarity(title, cand_title) if title else 1.0
            cand_authors_raw = [
                str((a.get("author") or {}).get("display_name") or "")
                for a in (cand.get("authorships") or [])
                if isinstance(a, dict)
            ]
            cand_author_tokens = _tokenize_simple(" ".join(cand_authors_raw))
            cand_surnames = {_extract_api_surname(a) for a in cand_authors_raw if _extract_api_surname(a)}
            author_ok = (not expected_surnames) or any(s in cand_author_tokens for s in expected_surnames)
            retracted = bool(cand.get("is_retracted", False))
            cand_year = str(cand.get("publication_year") or "").strip()

            if sim >= best_sim:
                best_sim = sim
                result["title_similarity"] = round(sim, 3)
                result["author_surname_matched"] = author_ok
                result["matched_provider"] = "openalex"
                result["is_retracted"] = retracted
            if retracted and sim >= 0.70:
                result["status"] = "retracted"
                result["warnings"].append("OpenAlex ghi nhận tài liệu đã bị thu hồi (is_retracted=True).")
                return result
            if sim >= 0.70 and author_ok:
                # Nếu là sách giáo khoa có ghi rõ ấn bản/năm mà OpenAlex chỉ khớp bản năm khác, đối chiếu tiếp Open Library
                if not doi and entry_edition and entry_year and cand_year and cand_year != entry_year:
                    continue
                result["status"] = "verified"
                if expected_surnames and not has_et_al_oa and expected_surnames < cand_surnames:
                    missing_co = sorted(cand_surnames - expected_surnames)
                    result["missing_coauthors"] = missing_co
                    result["warnings"].append(
                        f"OpenAlex ghi nhận tài liệu có thêm đồng tác giả chưa liệt kê: {missing_co}."
                    )
                return result
    except (urllib.error.URLError, TimeoutError, OSError, ValueError) as exc:
        network_errors.append(f"OpenAlex: {exc}")

    # 3. Fallback tra cứu sách giáo khoa / ISBN qua Open Library API (phát hiện cả đồng tác giả bị thiếu)
    isbn_clean = re.sub(r"[^0-9Xx]", "", str(entry.get("isbn") or ""))
    if result["status"] == "unverified" and (isbn_clean or title):
        try:
            if isbn_clean:
                ol_url = f"https://openlibrary.org/search.json?isbn={urllib.parse.quote(isbn_clean, safe='')}&limit=3"
            else:
                first_surname = next(iter(expected_surnames), "")
                q_parts = f"{title} {first_surname}".strip()
                ol_url = f"https://openlibrary.org/search.json?q={urllib.parse.quote(q_parts)}&limit=3"
            ol_resp = _fetch_json_url(ol_url, timeout=timeout)
            ol_docs = list((ol_resp or {}).get("docs") or [])
            best_ol_sim = result["title_similarity"]
            has_et_al = any("et al" in a.lower() or "cộng sự" in a.lower() for a in authors)
            for doc_item in ol_docs:
                if not isinstance(doc_item, dict):
                    continue
                ol_title = str(doc_item.get("title") or "")
                ol_sub = str(doc_item.get("subtitle") or "")
                full_ol_title = f"{ol_title}: {ol_sub}" if ol_sub and ol_sub.lower() not in ol_title.lower() else ol_title
                sim = max(
                    _title_token_similarity(title, full_ol_title),
                    _title_token_similarity(title, ol_title),
                ) if title else 1.0
                ol_authors = [str(a).strip() for a in (doc_item.get("author_name") or []) if str(a).strip()]
                ol_surnames = {_extract_api_surname(a) for a in ol_authors if _extract_api_surname(a)}
                author_ok = (not expected_surnames) or bool(expected_surnames & ol_surnames)

                if sim >= best_ol_sim:
                    best_ol_sim = sim
                    result["title_similarity"] = round(sim, 3)
                    result["author_surname_matched"] = author_ok
                    result["matched_provider"] = "openlibrary"
                if sim >= 0.70 and author_ok:
                    result["status"] = "verified"
                    if expected_surnames and not has_et_al and expected_surnames < ol_surnames:
                        missing_co = sorted(ol_surnames - expected_surnames)
                        result["missing_coauthors"] = missing_co
                        result["warnings"].append(
                            f"Open Library ghi nhận ấn bản có thêm đồng tác giả chưa liệt kê: {missing_co} (đầy đủ: {ol_authors})."
                        )
                    return result
        except (urllib.error.URLError, TimeoutError, OSError, ValueError) as exc:
            network_errors.append(f"OpenLibrary: {exc}")

    if network_errors and result["matched_provider"] is None:
        result["status"] = "offline_unavailable"
        result["warnings"].append("Không thể kết nối Crossref/OpenAlex/OpenLibrary; giữ nguyên kiểm định ngoại tuyến.")
    elif result["status"] == "unverified":
        result["warnings"].append("Chưa xác minh khớp chặt trên Crossref/OpenAlex/OpenLibrary (thường gặp với giáo trình nội bộ/tiếng Việt).")
    return result


def parse_raw_reference_string(raw_citation: str) -> dict[str, Any]:
    """Tách chuỗi tài liệu tham khảo thô APA 7 / IEEE thành bản ghi {title, authors, year, doi, isbn} để kiểm chứng trực tuyến."""
    s = raw_citation.strip()
    s = re.sub(r"^\[\d+\]\s*", "", s)
    doi_m = re.search(r"10\.\d{4,9}/[-._;()/:A-Za-z0-9]+", s)
    isbn_m = re.search(r"ISBN(?:-1[03])?[:\s]*([0-9Xx\-]{10,17})", s, re.IGNORECASE)
    yr_m = re.search(r"\(((?:19|20)\d{2})[a-z]?\)", s)

    authors_part = ""
    title_part = s
    year_val = ""
    edition_val = ""
    ed_m = re.search(r"\((\d+(?:st|nd|rd|th))\s+ed\.\)", s, re.IGNORECASE)
    if ed_m:
        edition_val = ed_m.group(1).lower()
    if yr_m:
        year_val = yr_m.group(1)
        # Chỉ cắt dấu phẩy thừa ở cuối chuỗi tác giả, giữ nguyên dấu chấm viết tắt tên (ví dụ 'Rorres, C.')
        authors_part = s[: yr_m.start()].strip().rstrip(",")
        rest = s[yr_m.end() :].lstrip(". ").strip()
        rest_no_ed = re.sub(r"\s*\(\d+(?:st|nd|rd|th)\s+ed\.\)", "", rest, flags=re.IGNORECASE)
        title_part = rest_no_ed.split(". ")[0].strip(" .*")
    else:
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) >= 2:
            authors_part = parts[0]
            title_part = parts[1].strip(" .*\"“”")

    raw_authors: list[str] = []
    if authors_part:
        cleaned_auth = authors_part.replace(" & ", "; ").replace(" and ", "; ")
        apa_pairs = re.findall(r"([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\-']+,\s*(?:[A-Z]\.\s*)+)", authors_part)
        if apa_pairs:
            raw_authors = [p.strip().rstrip(",") for p in apa_pairs]
        else:
            raw_authors = [chunk.strip() for chunk in cleaned_auth.split(";") if chunk.strip()]

    return {
        "id": "raw_citation",
        "title": title_part,
        "authors": raw_authors,
        "year": year_val,
        "edition": edition_val,
        "doi": doi_m.group(0).rstrip(".") if doi_m else "",
        "isbn": isbn_m.group(1) if isbn_m else "",
    }


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Tra cứu và kiểm chứng nguồn học thuật từ references/quick_sources.toml."
    )
    parser.add_argument("--catalog", default=None, help="Đường dẫn tới tệp quick_sources.toml tùy chọn.")
    parser.add_argument("--query", default="", help="Từ khóa hoặc chủ đề cần tìm kiếm.")
    parser.add_argument("--domain", default=None, help="Lọc theo lĩnh vực (ví dụ linear_algebra, probability_statistics_regression).")
    parser.add_argument("--language", choices=["vi", "en"], default=None, help="Lọc theo ngôn ngữ nguồn (vi hoặc en).")
    parser.add_argument("--style", choices=["apa7", "ieee"], default="apa7", help="Chuẩn hiển thị trích dẫn (apa7 hoặc ieee).")
    parser.add_argument("--limit", type=int, default=5, help="Số lượng kết quả tối đa cần trả về.")
    parser.add_argument("--verify-all", action="store_true", help="Kiểm định toàn bộ bản ghi và mã ISBN/DOI trong kho nguồn.")
    parser.add_argument("--verify-online", action="store_true", help="Gọi bổ sung Crossref/OpenAlex/OpenLibrary kiểm tra sự tồn tại, đồng tác giả và cờ thu hồi.")
    parser.add_argument("--check-citation", default=None, help="Kiểm chứng trực tuyến một dòng trích dẫn APA/IEEE thô bất kỳ (ngoài kho quick_sources.toml).")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args(argv)

    if args.check_citation:
        parsed_entry = parse_raw_reference_string(args.check_citation)
        ov = verify_reference_online(parsed_entry)
        print(json.dumps({"parsed": parsed_entry, "online_verification": ov}, ensure_ascii=False, indent=2))
        return 0 if ov["status"] != "retracted" else 2

    if args.verify_all:
        ok, report = verify_catalog(path=args.catalog)
        print(f"=== SOURCE CATALOG VERIFY: {'PASS' if ok else 'FAIL'} ===")
        print(f"  Total sources : {report['total_sources']}")
        print(f"  Valid ISBNs   : {report['valid_isbn_count']}")
        print(f"  Valid DOIs    : {report['valid_doi_count']}")
        print("  By domain     :")
        for dom in sorted(report["domains"]):
            print(f"    - {dom}: {report['domains'][dom]}")
        if report["failures"]:
            print("  Failures      :")
            for msg in report["failures"]:
                print(f"    ! {msg}")
            return 1
        return 0

    results = search_sources(
        query=args.query,
        domain=args.domain,
        language=args.language,
        limit=args.limit,
        path=args.catalog,
    )
    if not results:
        print("Không tìm thấy nguồn học thuật phù hợp trong kho tra cứu nhanh.")
        return 0

    for idx, entry in enumerate(results, start=1):
        full_cit = format_citation(entry, style=args.style, index=idx)
        intext = format_intext(entry, style=args.style, index=idx)
        isbn_tag = f" | ISBN: {entry['isbn']}" if entry.get("isbn") else ""
        doi_tag = f" | DOI: {entry['doi']}" if entry.get("doi") else ""
        print(f"{idx}. [{entry['id']}] ({entry['domain']}, {entry['language']}){isbn_tag}{doi_tag}")
        print(f"   In-text  : {intext}")
        print(f"   Citation : {full_cit}")
        if args.verify_online:
            ov = verify_reference_online(entry)
            print(
                f"   Online   : status={ov['status']} | provider={ov['matched_provider']} "
                f"| sim={ov['title_similarity']} | retracted={ov['is_retracted']}"
            )
    return 0


__all__ = [
    "DEFAULT_CATALOG_PATH",
    "VALID_DOMAINS",
    "format_citation",
    "format_intext",
    "load_catalog",
    "parse_raw_reference_string",
    "search_sources",
    "validate_isbn",
    "verify_catalog",
    "verify_citation_entry",
    "verify_reference_online",
]

if __name__ == "__main__":
    sys.exit(main())
