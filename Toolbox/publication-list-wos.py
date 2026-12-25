import requests
import json
import re
from docx import Document
from docx.shared import Pt
from datetime import datetime
import time

# ========== 配置 ==========
ORCID_ID = "0000-0000-0000-0000"          # 替换为真实 ORCID ID
WOS_API_KEY = "wos-api-starter/institutional"          # 替换为真实 Key
WOS_AUTHOR_QUERY = f'AI={ORCID_ID}'        # 或 'AI=你的ResearcherID'
YEARS_BACK = 10
OUTPUT_FILE = "merged_wos_orcid_recent10years.docx"
# ==========================

BASE_URL = "https://pub.orcid.org/v3.0"
WOS_URL = "https://api.clarivate.com/apis/wos-starter/v1/documents"
HEADERS = {"Accept": "application/json"}

session = requests.Session()
session.headers.update(HEADERS)
# session.trust_env = False


# ---------- 工具函数 ----------
def normalize_title(title):
    """标题归一化：去 HTML 标签、小写、去标点、压缩空白"""
    if not title:
        return ""
    t = re.sub(r"<[^>]+>", "", title)
    t = t.lower()
    t = re.sub(r"[^\w\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t


def make_dedup_key(doi, title, year):
    """去重键：DOI 优先；无 DOI 时用 归一化标题+年份"""
    if doi:
        return f"doi:{doi.lower().strip()}"
    nt = normalize_title(title)
    if nt:
        return f"title:{nt}|{year}"
    return None


# ---------- WoS 检索 ----------
def query_wos(query, page=1, limit=50, retries=3):
    params = {"q": query, "db": "WOS", "limit": limit, "page": page, "detail": "full"}
    headers = {"Accept": "application/json", "X-ApiKey": WOS_API_KEY}
    for attempt in range(retries + 1):
        try:
            resp = session.get(WOS_URL, params=params, headers=headers, timeout=(15, 40))
            if resp.status_code in (401, 403):
                print("  WoS 权限不足或 Key 无效")
                return None
            if resp.status_code == 429:
                if attempt < retries:
                    time.sleep(5)
                    continue
                return None
            resp.raise_for_status()
            return resp.json()
        except Exception:
            if attempt < retries:
                time.sleep(3)
            else:
                return None
    return None


def fetch_wos_papers(author_query, years_back):
    current_year = datetime.now().year
    min_year = current_year - years_back
    full_query = f"{author_query} AND PY={min_year}-{current_year}"

    all_docs = []
    page = 1
    while True:
        print(f"  WoS 第 {page} 页...")
        data = query_wos(full_query, page=page, limit=50)
        if data is None:
            break
        hits = data.get("hits") or []
        if not hits:
            break
        all_docs.extend(hits)
        total = data.get("metadata", {}).get("total", 0)
        print(f"    本页 {len(hits)} 条，累计 {len(all_docs)}/{total}")
        if len(all_docs) >= total:
            break
        page += 1
        time.sleep(0.2)  # Institutional 档

    papers = []
    for doc in all_docs:
        source = doc.get("source") or {}
        names = doc.get("names") or {}
        title = re.sub(r"<[^>]+>", "", doc.get("title") or "").strip()
        authors = [a.get("displayName") or a.get("wosStandard") or ""
                   for a in (names.get("authors") or []) if a.get("displayName") or a.get("wosStandard")]
        year = source.get("publishYear") or ""
        doi = ""
        # WoS Starter API 的 DOI 可能在 identifiers 或 source 中
        for key in ("doi", "DOI"):
            if doc.get(key):
                doi = doc[key]
                break
        if not doi:
            ids = doc.get("identifiers") or {}
            doi = ids.get("doi") or ""
        papers.append({
            "title": title,
            "authors": authors,
            "journal": source.get("sourceTitle") or "",
            "year": year,
            "volume": source.get("volume") or "",
            "issue": source.get("issue") or "",
            "article_number": source.get("articleNumber") or "",
            "pages": _parse_pages(source),
            "doi": doi,
            "source": "WoS"
        })
    return papers


def _parse_pages(source):
    page_val = source.get("pages") or source.get("page") or ""
    if isinstance(page_val, dict):
        p = page_val.get("range") or page_val.get("start") or ""
        if not p and page_val.get("count"):
            p = f"{page_val['count']} pages"
        return p
    return str(page_val).strip() if page_val else ""


# ---------- ORCID 检索 ----------
def fetch_orcid_summary(orcid_id):
    url = f"{BASE_URL}/{orcid_id}/works"
    resp = session.get(url, timeout=(15, 30))
    resp.raise_for_status()
    data = resp.json()
    works = []
    for group in data.get("group", []):
        summaries = group.get("work-summary", [])
        if not summaries:
            continue
        s = summaries[0]
        pc = s.get("put-code")
        if not pc:
            continue
        title = ((s.get("title") or {}).get("title") or {}).get("value", "")
        journal = (s.get("journal-title") or {}).get("value", "")
        pub = s.get("publication-date") or {}
        year = None
        if pub.get("year"):
            try:
                year = int(pub["year"]["value"])
            except (ValueError, TypeError):
                pass
        if title and year:
            works.append({"put_code": pc, "title": title, "journal": journal,
                          "year": year, "authors": [], "doi": ""})
    return works


def fetch_orcid_details(orcid_id, put_codes, batch_size=50):
    result = {}
    codes = list(put_codes)
    total = (len(codes) + batch_size - 1) // batch_size
    for start in range(0, len(codes), batch_size):
        batch = codes[start:start + batch_size]
        url = f"{BASE_URL}/{orcid_id}/works/{','.join(str(c) for c in batch)}"
        print(f"  ORCID 批次 {start//batch_size+1}/{total}")
        data = None
        for attempt in range(3):
            try:
                resp = session.get(url, timeout=(15, 45))
                resp.raise_for_status()
                data = resp.json()
                break
            except Exception:
                if attempt < 2:
                    time.sleep(3)
        if data is None:
            continue
        for item in data.get("bulk") or []:
            work = item.get("work") or {}
            pc = work.get("put-code")
            if pc is None:
                continue
            contributors = (work.get("contributors") or {}).get("contributor") or []
            authors = [(c.get("credit-name") or {}).get("value")
                       for c in contributors if (c.get("credit-name") or {}).get("value")]
            doi = ""
            for eid in (work.get("external-ids") or {}).get("external-id") or []:
                if (eid.get("external-id-type") or "").lower() == "doi":
                    doi = (eid.get("external-id-value") or "").strip()
                    for p in ("https://doi.org/", "http://doi.org/", "doi:"):
                        if doi.lower().startswith(p):
                            doi = doi[len(p):]
                    break
            result[pc] = {"authors": authors, "doi": doi}
        time.sleep(1)
    return result


def fetch_orcid_papers(orcid_id, years_back):
    current_year = datetime.now().year
    min_year = current_year - years_back
    works = fetch_orcid_summary(orcid_id)
    recent = [w for w in works if w["year"] >= min_year]
    print(f"  ORCID 近 {years_back} 年有 {len(recent)} 篇")
    detail = fetch_orcid_details(orcid_id, [w["put_code"] for w in recent])
    papers = []
    for w in recent:
        info = detail.get(w["put_code"], {})
        papers.append({
            "title": w["title"],
            "authors": info.get("authors", []),
            "journal": w["journal"],
            "year": str(w["year"]),
            "volume": "",
            "issue": "",
            "article_number": "",
            "pages": "",
            "doi": info.get("doi", ""),
            "source": "ORCID"
        })
    return papers


# ---------- 合并去重 ----------
def merge_papers(wos_papers, orcid_papers):
    """按 DOI 优先、标题+年份兜底的键合并，保留并集"""
    merged = {}
    for p in wos_papers + orcid_papers:
        key = make_dedup_key(p.get("doi", ""), p.get("title", ""), p.get("year", ""))
        if not key:
            continue
        if key in merged:
            # 已存在：用 WoS 的卷期页码补全 ORCID 的记录
            existing = merged[key]
            for field in ("volume", "issue", "article_number", "pages"):
                if not existing.get(field) and p.get(field):
                    existing[field] = p[field]
            # 如果 existing 来源是 ORCID 而新的是 WoS，来源标记为两者
            if existing.get("source") != p.get("source"):
                existing["source"] = "WoS+ORCID"
        else:
            merged[key] = dict(p)
    return list(merged.values())


# ---------- 输出 ----------
def format_reference(i, p):
    authors = ", ".join(p["authors"]) if p["authors"] else "未提供作者"
    journal = p["journal"] or "未提供期刊"
    year = p["year"]
    vol_issue = ""
    if p["volume"] and p["issue"]:
        vol_issue = f"{p['volume']}({p['issue']})"
    elif p["volume"]:
        vol_issue = p["volume"]
    elif p["issue"]:
        vol_issue = f"({p['issue']})"
    parts = [f"[{i}] {authors}. {p['title']}. {journal}, {year}"]
    if vol_issue:
        parts.append(vol_issue)
    if p["article_number"]:
        parts.append(p["article_number"])
    if p["pages"]:
        parts.append(p["pages"])
    return ", ".join(parts) + "."


def write_references(papers, output_path, years_back):
    doc = Document()
    current_year = datetime.now().year
    doc.add_heading(f"WoS + ORCID 合并参考文献（近{years_back}年）", level=1)
    doc.add_paragraph(f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}")
    doc.add_paragraph(f"共 {len(papers)} 条（去重后并集）")
    for i, p in enumerate(papers, 1):
        para = doc.add_paragraph()
        run = para.add_run(format_reference(i, p))
        run.font.size = Pt(10.5)
        para.paragraph_format.space_after = Pt(6)
    doc.save(output_path)
    print(f"已写入 {len(papers)} 条 → {output_path}")


if __name__ == "__main__":
    print("=== 1. 从 WoS 检索 ===")
    wos_papers = fetch_wos_papers(WOS_AUTHOR_QUERY, YEARS_BACK)
    print(f"WoS 共 {len(wos_papers)} 篇")

    print("\n=== 2. 从 ORCID 检索 ===")
    orcid_papers = fetch_orcid_papers(ORCID_ID, YEARS_BACK)
    print(f"ORCID 共 {len(orcid_papers)} 篇")

    print("\n=== 3. 合并去重（保留并集）===")
    merged = merge_papers(wos_papers, orcid_papers)
    print(f"合并去重后共 {len(merged)} 篇")

    # 按年份降序
    merged.sort(key=lambda x: str(x.get("year", "")), reverse=True)

    print("\n=== 4. 写入 Word ===")
    write_references(merged, OUTPUT_FILE, YEARS_BACK)
