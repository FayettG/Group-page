import requests
import json
import re
from docx import Document
from docx.shared import Pt
from datetime import datetime
import time

# ========== 配置 ==========
ORCID_ID = "0000-0000-0000-0000"          # 替换为真实 ORCID ID
OUTPUT_FILE = "orcid_references_recent5year.docx"
YEARS_BACK = 5
BATCH_SIZE = 50
WOS_API_KEY = "替换为web of science api key"            # 替换为真实 Key
DEBUG_WOS = True
# ==========================

BASE_URL = "https://pub.orcid.org/v3.0"
WOS_URL = "https://api.clarivate.com/apis/wos-starter/v1/documents"
HEADERS = {"Accept": "application/json"}

session = requests.Session()
session.headers.update(HEADERS)
# session.trust_env = False


def fetch_works_summary(orcid_id):
    url = f"{BASE_URL}/{orcid_id}/works"
    resp = session.get(url, timeout=(15, 30))
    resp.raise_for_status()
    data = resp.json()

    works = []
    for group in data.get("group", []):
        summaries = group.get("work-summary", [])
        if not summaries:
            continue
        summary = summaries[0]
        put_code = summary.get("put-code")
        if not put_code:
            continue

        title = ((summary.get("title") or {}).get("title") or {}).get("value", "")
        journal = (summary.get("journal-title") or {}).get("value", "")

        pub_date = summary.get("publication-date") or {}
        year = None
        if pub_date.get("year"):
            yv = pub_date["year"].get("value")
            if yv:
                try:
                    year = int(yv)
                except ValueError:
                    pass

        if title and year:
            works.append({
                "put_code": put_code,
                "title": title,
                "journal": journal,
                "year": year,
                "authors": [],
                "doi": "",
                "volume": "",
                "issue": "",
                "article_number": "",
                "pages": ""
            })
    return works


def extract_doi(work):
    ext_ids = work.get("external-ids") or {}
    for eid in ext_ids.get("external-id") or []:
        if (eid.get("external-id-type") or "").lower() == "doi":
            doi = (eid.get("external-id-value") or "").strip()
            for prefix in ("https://doi.org/", "http://doi.org/", "doi:"):
                if doi.lower().startswith(prefix):
                    doi = doi[len(prefix):]
            return doi
    return ""


def parse_biblio_from_doc(doc):
    """从 WoS 文档对象中提取 volume / issue / articleNumber / pages。
    字段位于 doc['source'] 下。"""
    source = doc.get("source") or {}

    volume = source.get("volume") or ""
    issue = source.get("issue") or ""
    article_number = source.get("articleNumber") or source.get("article_number") or ""

    pages = ""
    page_val = source.get("pages") or source.get("page") or ""
    if isinstance(page_val, dict):
        pages = page_val.get("range") or page_val.get("start") or ""
        if not pages and page_val.get("count"):
            pages = f"{page_val['count']} pages"
    elif isinstance(page_val, str):
        pages = page_val

    return {
        "volume": str(volume).strip() if volume else "",
        "issue": str(issue).strip() if issue else "",
        "article_number": str(article_number).strip() if article_number else "",
        "pages": str(pages).strip() if pages else ""
    }


def title_matches(doc_title, target_title):
    if not doc_title or not target_title:
        return False
    a = re.sub(r"<[^>]+>", "", doc_title).lower().strip()
    b = re.sub(r"<[^>]+>", "", target_title).lower().strip()
    return a[:30] in b or b[:30] in a


def fetch_biblio_from_wos(title, doi, api_key, retries=2):
    empty = {"volume": "", "issue": "", "article_number": "", "pages": ""}
    if not api_key:
        return empty

    def query_wos(query, limit=5):
        params = {"q": query, "db": "WOS", "limit": limit, "page": 1, "detail": "full"}
        headers = {"Accept": "application/json", "X-ApiKey": api_key}
        for attempt in range(retries + 1):
            try:
                resp = session.get(WOS_URL, params=params, headers=headers, timeout=(10, 25))
                if resp.status_code in (401, 403):
                    print("    WoS 权限不足或 Key 无效")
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
                    time.sleep(2)
                else:
                    return None
        return None

    # DOI 路径
    if doi:
        data = query_wos(f"DO={doi}", limit=3)
        if data and DEBUG_WOS:
            print(f"    [DOI] total={data.get('metadata', {}).get('total')}, "
                  f"hits={len(data.get('hits') or [])}")
        if data and data.get("hits"):
            for doc in data["hits"]:
                if title_matches(doc.get("title", ""), title):
                    biblio = parse_biblio_from_doc(doc)
                    if any(biblio.values()):
                        return biblio
            biblio = parse_biblio_from_doc(data["hits"][0])
            if any(biblio.values()):
                return biblio

    # 标题兜底
    if title:
        clean = re.sub(r"<[^>]+>", "", title)
        clean = re.sub(r"[^\w\s]", " ", clean).strip()[:60]
        data = query_wos(f'TI="{clean}"', limit=5)
        if data and DEBUG_WOS:
            print(f"    [标题] query={clean!r} "
                  f"total={data.get('metadata', {}).get('total')}, "
                  f"hits={len(data.get('hits') or [])}")
        if data:
            for doc in data.get("hits") or []:
                if title_matches(doc.get("title", ""), title):
                    biblio = parse_biblio_from_doc(doc)
                    if any(biblio.values()):
                        return biblio
    return empty


def fetch_details_paginated(orcid_id, put_codes, batch_size=50):
    result = {}
    codes = list(put_codes)
    total_batches = (len(codes) + batch_size - 1) // batch_size

    for start in range(0, len(codes), batch_size):
        batch = codes[start:start + batch_size]
        batch_no = start // batch_size + 1
        codes_str = ",".join(str(c) for c in batch)
        url = f"{BASE_URL}/{orcid_id}/works/{codes_str}"
        print(f"  批次 {batch_no}/{total_batches}（{len(batch)} 篇）")

        data = None
        for attempt in range(3):
            try:
                resp = session.get(url, timeout=(15, 45))
                resp.raise_for_status()
                data = resp.json()
                break
            except Exception as e:
                print(f"    第 {attempt+1} 次失败：{type(e).__name__}")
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
            authors = []
            for c in contributors:
                name = (c.get("credit-name") or {}).get("value")
                if name:
                    authors.append(name)
            result[pc] = {"authors": authors, "doi": extract_doi(work)}

        time.sleep(1)
    return result


def filter_recent(works, years_back):
    current_year = datetime.now().year
    min_year = current_year - years_back
    return sorted(
        [w for w in works if w["year"] >= min_year],
        key=lambda x: x["year"],
        reverse=True,
    )


def format_authors(authors):
    if not authors:
        return "未提供作者"
    return ", ".join(authors)


def format_reference(i, p):
    authors = format_authors(p["authors"])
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


def write_references(papers, orcid_id, output_path, years_back):
    doc = Document()
    current_year = datetime.now().year
    doc.add_heading(
        f"ORCID {orcid_id} 近{years_back}年参考文献（{current_year-years_back}–{current_year}）",
        level=1,
    )
    doc.add_paragraph(f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}")
    doc.add_paragraph(f"共 {len(papers)} 条")

    for i, p in enumerate(papers, 1):
        ref_text = format_reference(i, p)
        para = doc.add_paragraph()
        run = para.add_run(ref_text)
        run.font.size = Pt(10.5)
        para.paragraph_format.space_after = Pt(6)

    doc.save(output_path)
    print(f"已写入 {len(papers)} 条参考文献 → {output_path}")


if __name__ == "__main__":
    print("正在获取作品摘要...")
    works = fetch_works_summary(ORCID_ID)
    print(f"共 {len(works)} 篇有年份的作品")

    recent = filter_recent(works, YEARS_BACK)
    print(f"其中近 {YEARS_BACK} 年有 {len(recent)} 篇")

    if not recent:
        print("未找到近五年的作品。")
        exit()

    print("正在分批获取作者与 DOI...")
    codes = [w["put_code"] for w in recent]
    detail_map = fetch_details_paginated(ORCID_ID, codes, BATCH_SIZE)

    for w in recent:
        info = detail_map.get(w["put_code"], {})
        w["authors"] = info.get("authors", [])
        w["doi"] = info.get("doi", "")

    print("正在通过 WoS API 查询卷期页码（DOI + 标题双路径）...")
    for idx, w in enumerate(recent, 1):
        print(f"  [{idx}/{len(recent)}] {w['title'][:60]}...")
        biblio = fetch_biblio_from_wos(w["title"], w["doi"], WOS_API_KEY)
        w["volume"] = biblio["volume"]
        w["issue"] = biblio["issue"]
        w["article_number"] = biblio["article_number"]
        w["pages"] = biblio["pages"]
        if idx % 20 == 0:
            print(f"  已处理 {idx}/{len(recent)}")
        time.sleep(0.5)

    write_references(recent, ORCID_ID, OUTPUT_FILE, YEARS_BACK)
