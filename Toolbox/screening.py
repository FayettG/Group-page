from docx import Document

SOURCE_FILE = "output.docx"

FILTERS = {
    "nature": (["nature"], "filtered_nature.docx"),
    "adv_mater": (["advanced materials", "adv mater"], "filtered_adv_mater.docx"),
    "angewandte": (["angewandte", "angew chem"], "filtered_angewandte.docx"),
    "jacs": (["jacs", "journal of the american chemical society"], "filtered_jacs.docx"),
    "advanced_functional_materials": (
        ["advanced functional materials", "adv funct mater"],
        "filtered_advanced_functional_materials.docx"
    ),
    "advanced_energy_materials": (
        ["advanced energy materials", "adv energy mater"],
        "filtered_advanced_energy_materials.docx"
    ),
    "national_science_review": (
        ["national science review", "natl sci rev"],
        "filtered_national_science_review.docx"
    ),
    "sci_bulletin": (
        ["science bulletin", "sci bull"],
        "filtered_sci_bulletin.docx"
    ),
    "pnas": (
        ["proceedings of the national academy of sciences", "pnas"],
        "filtered_pnas.docx"
    ),
}


def read_references(path):
    doc = Document(path)
    refs = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text.startswith("[") and "]" in text:
            refs.append(text)
    return refs


def write_filtered(refs, label, output_path):
    doc = Document()
    doc.add_heading(f"筛选结果：{label}", level=1)
    doc.add_paragraph(f"共 {len(refs)} 条")
    for ref in refs:
        doc.add_paragraph(ref)
    doc.save(output_path)
    print(f"{label} → {len(refs)} 条 → {output_path}")


if __name__ == "__main__":
    print(f"正在读取 {SOURCE_FILE} ...")
    all_refs = read_references(SOURCE_FILE)
    print(f"共读取 {len(all_refs)} 条参考文献")

    for label, (keywords, out_file) in FILTERS.items():
        matched = []
        for r in all_refs:
            rl = r.lower()
            if any(k.lower() in rl for k in keywords):
                matched.append(r)
        write_filtered(matched, label, out_file)

    print("筛选完成。")
