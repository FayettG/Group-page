import openpyxl
from docx import Document
from rapidfuzz import fuzz
import re
import unicodedata
import os


# ============================================================
# 工具函数
# ============================================================
def normalize_text(s):
    """规范化文本：全角→半角、压缩空白、去首尾空格"""
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def copy_paragraph_format(src_para, dst_para):
    dst_para.alignment = src_para.alignment
    try:
        if src_para.style:
            dst_para.style = src_para.style.name
    except Exception:
        pass


def copy_runs(src_para, dst_para):
    for run in src_para.runs:
        nr = dst_para.add_run(run.text)
        nr.bold = run.bold
        nr.italic = run.italic
        nr.underline = run.underline
        if run.font.size:
            nr.font.size = run.font.size
        if run.font.name:
            nr.font.name = run.font.name
        if run.font.color and run.font.color.rgb:
            nr.font.color.rgb = run.font.color.rgb


# ============================================================
# 模糊匹配核心
# ============================================================
def fuzzy_contains(title, text, threshold=0.85, partial=True):
    """
    判断 title 是否模糊地"包含"在 text 中（容忍字母缺失/拼写误差）

    参数:
        title     : Excel标题（规范化后）
        text      : Word reference（规范化后）
        threshold : 相似度阈值 0~100（默认85）
        partial   : True=用 partial_ratio 滑动窗口（推荐，reference比标题长）
                    False=用 ratio 整段比（只适合长度接近时）
    返回:
        (是否命中, 相似度分数)
    """
    if not title or not text:
        return False, 0

    t = title.lower()
    x = text.lower()

    # 先试快速子串匹配（精确包含直接返回满分）
    if t in x:
        return True, 100

    if partial:
        # partial_ratio: 在 x 中找与 t 最相似的等长窗口
        score = fuzz.partial_ratio(t, x)
    else:
        score = fuzz.ratio(t, x)

    return score >= threshold, score


# ============================================================
# 主函数
# ============================================================
def match_titles_fuzzy(
    excel_path,
    excel_column,
    word_path,
    output_path,
    threshold=85,
    strict_first=True,
    mark_hit=False,
    case_sensitive=False,
):
    """
    用Excel论文标题（允许部分字母缺失）模糊匹配Word reference，命中即提取整段

    参数:
        excel_path    : Excel文件路径
        excel_column  : 标题所在列（'A' 或 1）
        word_path     : 源Word文档路径
        output_path   : 输出Word文档路径
        threshold     : 相似度阈值 0~100，默认85（越高越严格）
        strict_first  : True=先做精确子串匹配，未命中再模糊匹配（更快）
        mark_hit      : True=每条前标注命中标题及分数
        case_sensitive: 是否区分大小写（默认False）
    返回:
        matched_count, hit_log, missed_titles
    """
    # ---------- 1. 读Excel标题 ----------
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Excel不存在: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    col_idx = (openpyxl.utils.column_index_from_string(excel_column)
               if isinstance(excel_column, str) else excel_column)

    titles = []
    for r in ws.iter_rows(min_row=1, min_col=col_idx, max_col=col_idx):
        v = r[0].value
        if v is not None and str(v).strip():
            t = normalize_text(str(v))
            if t:
                titles.append(t)
    titles = list(dict.fromkeys(titles))
    print(f"[Excel] 读取到 {len(titles)} 个论文标题")
    if titles:
        print(f"[Excel] 示例: {titles[:3]}")

    if not titles:
        print("⚠️ Excel中未读取到任何标题，退出。")
        return 0, [], []

    # ---------- 2. 扫描Word ----------
    if not os.path.exists(word_path):
        raise FileNotFoundError(f"Word不存在: {word_path}")

    src_doc = Document(word_path)
    new_doc = Document()

    matched = 0
    hit_log = []        # [(命中标题, 分数, reference前80字), ...]
    hit_titles = set()

    def process_para(para):
        nonlocal matched
        text = para.text.strip()
        if not text:
            return
        text_norm = normalize_text(text)

        hit_title = None
        hit_score = 0

        for title in titles:
            if strict_first:
                # 精确子串优先（忽略大小写）
                if (title.lower() in text_norm.lower()) if not case_sensitive \
                   else (title in text_norm):
                    hit_title = title
                    hit_score = 100
                    break

            ok, score = fuzzy_contains(
                title, text_norm,
                threshold=threshold,
                partial=True,
            )
            if ok:
                hit_title = title
                hit_score = score
                break

        if hit_title is not None:
            new_para = new_doc.add_paragraph()
            copy_paragraph_format(para, new_para)

            if mark_hit:
                new_para.add_run(
                    f"[命中: {hit_title} | 相似度{hit_score:.0f}] "
                ).bold = True

            copy_runs(para, new_para)

            matched += 1
            hit_titles.add(hit_title)
            hit_log.append((hit_title, hit_score, text_norm[:80]))

    # 段落
    for para in src_doc.paragraphs:
        process_para(para)

    # 表格（若reference在表格里）
    for table in src_doc.tables:
        for row in table.rows:
            row_text = normalize_text(" ".join(c.text for c in row.cells))
            if not row_text:
                continue
            hit_title = None
            hit_score = 0
            for title in titles:
                if strict_first and (
                    (title.lower() in row_text.lower()) if not case_sensitive
                    else (title in row_text)
                ):
                    hit_title = title
                    hit_score = 100
                    break
                ok, score = fuzzy_contains(title, row_text, threshold, partial=True)
                if ok:
                    hit_title = title
                    hit_score = score
                    break
            if hit_title is not None:
                new_doc.add_paragraph(row_text)
                matched += 1
                hit_titles.add(hit_title)
                hit_log.append((hit_title, hit_score, row_text[:80]))

    # ---------- 3. 保存 ----------
    new_doc.save(output_path)
    print(f"\n✅ 匹配段落数: {matched} → {output_path}")

    # ---------- 4. 未命中报告 ----------
    missed = [t for t in titles if t not in hit_titles]
    if missed:
        print(f"\n⚠️ 未命中的标题 ({len(missed)}):")
        for m in missed[:30]:
            print("  -", m[:120])
        if len(missed) > 30:
            print(f"  ... 还有 {len(missed) - 30} 条未显示")

    return matched, hit_log, missed


# ============================================================
# 入口
# ============================================================
if __name__ == "__main__":
    EXCEL_PATH   = "keyword-excel.xlsx"
    EXCEL_COLUMN = "A/B/C/..."
    WORD_PATH    = "mapping-word-file.docx"
    OUTPUT_PATH  = "matched_refs.docx"

    THRESHOLD    = 70          # 相似度阈值：85较稳，80更宽，90更严
    STRICT_FIRST = True        # 先精确子串，再模糊
    MARK_HIT     = True       # True=标注命中标题+相似度
    CASE_SENSITIVE = False

    match_titles_fuzzy(
        excel_path=EXCEL_PATH,
        excel_column=EXCEL_COLUMN,
        word_path=WORD_PATH,
        output_path=OUTPUT_PATH,
        threshold=THRESHOLD,
        strict_first=STRICT_FIRST,
        mark_hit=MARK_HIT,
        case_sensitive=CASE_SENSITIVE,
    )
