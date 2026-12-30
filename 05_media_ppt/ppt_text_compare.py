import os
import sys
import re
from collections import defaultdict

# pip install python-pptx openpyxl
from pptx import Presentation
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

SUPPORTED_EXTS = (".pptx", ".pptm")

def normalize_line(s: str) -> str:
    if s is None:
        return ""
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def extract_shape_text(shape) -> list[str]:
    lines = []

    if hasattr(shape, "has_text_frame") and shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            txt = normalize_line(p.text)
            if txt:
                lines.append(txt)

    if hasattr(shape, "has_table") and shape.has_table:
        tbl = shape.table
        for r in range(len(tbl.rows)):
            row_vals = []
            for c in range(len(tbl.columns)):
                cell_txt = normalize_line(tbl.cell(r, c).text)
                row_vals.append(cell_txt)
            if any(v for v in row_vals):
                lines.append(" | ".join(row_vals))

    return lines

def extract_slide_text(slide) -> list[str]:
    out = []
    for shape in slide.shapes:
        out.extend(extract_shape_text(shape))
    return out

def extract_notes_text(slide) -> list[str]:
    out = []
    try:
        if slide.has_notes_slide and slide.notes_slide is not None:
            ntf = slide.notes_slide.notes_text_frame
            if ntf is not None:
                for p in ntf.paragraphs:
                    txt = normalize_line(p.text)
                    if txt:
                        out.append(txt)
    except Exception:
        pass
    return out

def extract_ppt(ppt_path: str) -> dict[int, dict[str, list[str]]]:
    pres = Presentation(ppt_path)
    data = {}
    for i, slide in enumerate(pres.slides, start=1):
        slide_lines = extract_slide_text(slide)
        notes_lines = extract_notes_text(slide)

        data[i] = {
            "slide": slide_lines,
            "notes": notes_lines,
            "all_tagged": (
                [f"[SLIDE] {x}" for x in slide_lines] +
                [f"[NOTES] {x}" for x in notes_lines]
            )
        }
    return data

def list_ppt_files(folder: str) -> list[str]:
    files = []
    for fn in os.listdir(folder):
        if fn.lower().endswith(SUPPORTED_EXTS):
            files.append(os.path.join(folder, fn))
    files.sort()
    return files

def parse_tagged_line(tagged: str) -> tuple[str, str]:
    """
    Returns (source, text):
      source in {"SLIDE","NOTES","UNKNOWN"}
    """
    if tagged.startswith("[SLIDE] "):
        return "SLIDE", tagged[len("[SLIDE] "):]
    if tagged.startswith("[NOTES] "):
        return "NOTES", tagged[len("[NOTES] "):]
    return "UNKNOWN", tagged

def multiset_counts(lines: list[str]) -> dict[str, int]:
    counts = defaultdict(int)
    for ln in lines:
        counts[ln] += 1
    return counts

def diff_tagged_lines(a_lines: list[str], b_lines: list[str]):
    """
    Compute Added/Removed with multiplicity (handles duplicates).
    Returns:
      removed: list[str] (tagged lines)
      added: list[str] (tagged lines)
    """
    a_ct = multiset_counts(a_lines)
    b_ct = multiset_counts(b_lines)

    removed, added = [], []

    all_keys = set(a_ct.keys()) | set(b_ct.keys())
    for k in sorted(all_keys):
        da = a_ct.get(k, 0)
        db = b_ct.get(k, 0)
        if da > db:
            removed.extend([k] * (da - db))
        elif db > da:
            added.extend([k] * (db - da))

    return removed, added

def metrics(ppt_data: dict[int, dict[str, list[str]]]) -> tuple[int, int, int]:
    """
    Returns (slide_count, total_lines, total_chars) based on all_tagged.
    """
    slide_count = max(ppt_data.keys(), default=0)
    all_lines = []
    for i in range(1, slide_count + 1):
        all_lines.extend(ppt_data.get(i, {}).get("all_tagged", []))
    total_lines = len(all_lines)
    total_chars = sum(len(x) for x in all_lines)
    return slide_count, total_lines, total_chars

def autofit_columns(ws, max_width=80):
    # Simple autofit: compute max length per column.
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            v = cell.value
            if v is None:
                continue
            max_len = max(max_len, len(str(v)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)

def main():
    folder = input("请输入包含两个PPTX/PPTM文件的文件夹路径：").strip().strip('"')
    if not folder or not os.path.isdir(folder):
        print("不是有效文件夹路径。")
        sys.exit(1)

    ppt_files = list_ppt_files(folder)
    if len(ppt_files) != 2:
        print(f"该文件夹下找到 {len(ppt_files)} 个可用PPT（仅支持 .pptx/.pptm），需要刚好 2 个。")
        for f in ppt_files:
            print(" -", os.path.basename(f))
        print("如果你的文件是 .ppt 旧格式，请先用 PowerPoint 另存为 .pptx 再运行。")
        sys.exit(1)

    a_path, b_path = ppt_files
    a_name, b_name = os.path.basename(a_path), os.path.basename(b_path)

    print("读取并提取文字中：")
    print("A:", a_name)
    print("B:", b_name)

    A = extract_ppt(a_path)
    B = extract_ppt(b_path)

    a_slide_cnt, a_lines, a_chars = metrics(A)
    b_slide_cnt, b_lines, b_chars = metrics(B)

    max_slide = max(a_slide_cnt, b_slide_cnt)

    # Prepare report rows
    slide_summary_rows = []
    detail_rows = []

    diff_slide_count = 0
    total_diff_items = 0

    for i in range(1, max_slide + 1):
        a_tagged = A.get(i, {}).get("all_tagged", [])
        b_tagged = B.get(i, {}).get("all_tagged", [])

        if a_tagged == b_tagged:
            continue

        removed, added = diff_tagged_lines(a_tagged, b_tagged)
        if not removed and not added:
            # Edge: ordering only changed. We treat as changed slide, but no add/remove lines.
            removed, added = [], []

        # Determine whether change is only in notes or only in slide text
        a_slide = A.get(i, {}).get("slide", [])
        b_slide = B.get(i, {}).get("slide", [])
        a_notes = A.get(i, {}).get("notes", [])
        b_notes = B.get(i, {}).get("notes", [])

        slide_changed = ( [f"[SLIDE] {x}" for x in a_slide] != [f"[SLIDE] {x}" for x in b_slide] )
        notes_changed = ( [f"[NOTES] {x}" for x in a_notes] != [f"[NOTES] {x}" for x in b_notes] )

        diff_cnt = len(removed) + len(added)
        diff_slide_count += 1
        total_diff_items += diff_cnt

        slide_summary_rows.append([
            i,
            "YES" if slide_changed else "NO",
            "YES" if notes_changed else "NO",
            len(removed),
            len(added),
            diff_cnt
        ])

        # Details rows
        for ln in removed:
            src, txt = parse_tagged_line(ln)
            detail_rows.append([i, "Removed", src, txt, a_name, b_name])
        for ln in added:
            src, txt = parse_tagged_line(ln)
            detail_rows.append([i, "Added", src, txt, a_name, b_name])

        # If only reorder (no add/remove), still record a marker row to avoid “空差异”
        if diff_cnt == 0:
            detail_rows.append([i, "ReorderedOrSameContent", "MIXED", "(内容相同但顺序/结构可能变化)", a_name, b_name])

    # Build Excel
    out_path = os.path.join(folder, "PPT_COMPARE_REPORT.xlsx")
    wb = Workbook()

    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_slide = wb.create_sheet("Diff_By_Slide")
    ws_det = wb.create_sheet("Diff_Details")

    # Summary sheet
    ws_sum.append(["PPT Text Compare Report (Includes Notes)"])
    ws_sum.append(["File A", a_name])
    ws_sum.append(["File B", b_name])
    ws_sum.append(["A Slides", a_slide_cnt])
    ws_sum.append(["B Slides", b_slide_cnt])
    ws_sum.append(["A Total Lines", a_lines])
    ws_sum.append(["B Total Lines", b_lines])
    ws_sum.append(["A Total Chars", a_chars])
    ws_sum.append(["B Total Chars", b_chars])
    ws_sum.append(["Diff Slides", diff_slide_count])
    ws_sum.append(["Diff Items (Added+Removed)", total_diff_items])

    # Slide summary
    ws_slide.append(["Slide", "SlideTextChanged", "NotesChanged", "RemovedCount", "AddedCount", "TotalDiffItems"])
    for r in slide_summary_rows:
        ws_slide.append(r)
    ws_slide.freeze_panes = "A2"

    # Details
    ws_det.append(["Slide", "Type", "Source", "Text", "FileA", "FileB"])
    for r in detail_rows:
        ws_det.append(r)
    ws_det.freeze_panes = "A2"

    # Make readable
    autofit_columns(ws_sum, max_width=60)
    autofit_columns(ws_slide, max_width=25)
    autofit_columns(ws_det, max_width=90)

    wb.save(out_path)
    print(f"\n完成。Excel 对比报告已生成：{out_path}")

if __name__ == "__main__":
    main()
