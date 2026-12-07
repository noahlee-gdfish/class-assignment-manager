"""결과 엑셀 저장"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .assignment import build_report
from .utils import class_label, increment_grade, norm_text, parse_number, sort_key_code


def apply_header_filter(ws, num_cols, num_rows):
    if num_cols <= 0:
        return
    ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}{max(1, num_rows + 1)}"
    for col_idx in range(1, num_cols + 1):
        ws.cell(row=1, column=col_idx).font = Font(bold=True)


def align_column_right(ws, columns, col_name, start_row=2):
    if col_name not in columns:
        return
    col_idx = list(columns).index(col_name) + 1
    right = Alignment(horizontal="right", vertical="center")
    for row_idx in range(start_row, ws.max_row + 1):
        ws.cell(row=row_idx, column=col_idx).alignment = right


def autosize_columns(ws, min_width=8, max_width=60, start_row=1):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = 0
        for c in col:
            if c.value is None or c.row < start_row:
                continue
            text = str(c.value)
            width = sum(2 if ord(ch) > 127 else 1 for ch in text)
            longest = max(longest, width)
        ws.column_dimensions[letter].width = max(min_width, min(max_width, longest + 3))


def _pct(part, total):
    return f"{part / total * 100:.1f}%" if total else "0.0%"


def build_summary_lines(table, num_classes, student_name, cond_name):
    total = len(table)
    cols = set(table.columns)
    no_col = lambda name: f"(학생명단에 '{name}' 열이 없어 계산할 수 없습니다)"
    lines = [f"전체 학생수: {total}명"]

    if "성별" in cols:
        counts = {}
        for v in table["성별"]:
            t = norm_text(v)
            counts[t] = counts.get(t, 0) + 1
        blank = counts.pop("", 0)
        order = sorted(counts, key=lambda g: (0 if g.startswith("남") else 1 if g.startswith("여") else 2, g))
        counts_text = " / ".join(f"{g} {counts[g]}명" for g in order)
        ratio_text = " : ".join(f"{g} {_pct(counts[g], total)}" for g in order)
        text = f"남녀 학생수: {counts_text} (비율 {ratio_text})"
        if blank:
            text += f" / 성별 미입력 {blank}명"
        lines.append(text)
    else:
        lines.append(f"남녀 학생수: {no_col('성별')}")

    if "구분" in cols:
        special = sum(1 for v in table["구분"] if norm_text(v) == "특수")
        lines.append(f"특수학생수: {special}명 (전체의 {_pct(special, total)})")
    else:
        lines.append(f"특수학생수: {no_col('구분')}")

    name_counts = {}
    for v in table["이름"]:
        t = norm_text(v)
        if t:
            name_counts[t] = name_counts.get(t, 0) + 1
    same_name = sum(c for c in name_counts.values() if c >= 2)
    lines.append(f"동명이인 학생수: {same_name}명 (전체의 {_pct(same_name, total)})")

    multi = None
    if "다문화" in cols:
        no_words = {"x", "n", "no", "false", "0", "아니오", "아니요", "없음", "해당없음", "해당 없음", "-", "일반"}
        multi = sum(1 for v in table["다문화"] if norm_text(v) != "" and norm_text(v).lower() not in no_words)
    elif "구분" in cols and any("다문화" in norm_text(v) for v in table["구분"]):
        multi = sum(1 for v in table["구분"] if "다문화" in norm_text(v))
    if multi is None:
        lines.append("다문화 학생수: (학생명단에 '다문화' 열이나 구분 열의 '다문화' 값이 없어 계산할 수 없습니다)")
    else:
        lines.append(f"다문화 학생수: {multi}명 (전체의 {_pct(multi, total)})")

    if "진상" in cols:
        score_counts = {s: 0 for s in range(1, 6)}
        other = 0
        for v in table["진상"]:
            x = parse_number(v)
            s = int(round(x)) if x is not None else None
            if s in score_counts:
                score_counts[s] += 1
            else:
                other += 1
        text = "진상 점수별 학생수: " + " / ".join(
            f"{s}점 {score_counts[s]}명 ({_pct(score_counts[s], total)})" for s in range(1, 6)
        )
        if other:
            text += f" / 그 외(미입력 등) {other}명 ({_pct(other, total)})"
        lines.append(text)
    else:
        lines.append(f"진상 점수별 학생수: {no_col('진상')}")

    lines.append(f"편성 반 개수: {num_classes}개 ({', '.join(class_label(c) for c in range(num_classes))})")
    lines.append(f"학생명단 파일: {student_name}")
    lines.append(f"조건 파일: {cond_name}")
    return lines


def _build_assignment_lookup(table, result, num_classes):
    assign = result.assign
    class_student_indices = [[] for _ in range(num_classes)]
    for i, c in enumerate(assign):
        class_student_indices[c].append(i)

    def sort_members(idx_list):
        return sorted(
            idx_list,
            key=lambda i: (norm_text(table.value_at(i, "이름")), sort_key_code(table.value_at(i, "고유번호"))),
        )

    sorted_classes = [sort_members(class_student_indices[c]) for c in range(num_classes)]
    assigned_class_name = [""] * len(table)
    assigned_class_no = [0] * len(table)

    for c_idx, members in enumerate(sorted_classes):
        c_label = class_label(c_idx)
        for seq_no, student_i in enumerate(members, start=1):
            assigned_class_name[student_i] = c_label
            assigned_class_no[student_i] = seq_no

    return sorted_classes, assigned_class_name, assigned_class_no


def write_result_excel(save_path, table, result, num_classes, student_name="", cond_name=""):
    class_headers, class_rows, verify_headers, verify_rows, unresolved = build_report(
        table, result, num_classes
    )
    sorted_classes, assigned_class_name, assigned_class_no = _build_assignment_lookup(
        table, result, num_classes
    )

    total_headers = [
        "고유번호", "학년", "반", "번호", "이름", "성별", "생년월일",
        "구분", "진상", "다문화", "새학년", "배정반", "배정반번호", "비고",
    ]
    total_rows = []
    for i in sorted(range(len(table)), key=lambda i: sort_key_code(table.value_at(i, "고유번호"))):
        row = [
            table.value_at(i, "고유번호"),
            table.value_at(i, "학년"),
            table.value_at(i, "현재반"),
            table.value_at(i, "현재번호"),
            table.value_at(i, "이름"),
            table.value_at(i, "성별"),
            table.value_at(i, "생년월일"),
            table.value_at(i, "구분"),
            table.value_at(i, "진상"),
            table.value_at(i, "다문화"),
            increment_grade(table.value_at(i, "학년")),
            assigned_class_name[i],
            assigned_class_no[i],
            table.value_at(i, "비고"),
        ]
        total_rows.append(row)

    wb = Workbook()

    # 1. 결과장표
    ws = wb.active
    ws.title = "결과장표"
    ws["A1"] = "반 편성 완료 장표"
    ws["A1"].font = Font(bold=True, size=13)
    summary_lines = build_summary_lines(table, num_classes, student_name, cond_name)
    for offset, line in enumerate(summary_lines):
        cell = ws.cell(row=2 + offset, column=1, value=line)
        cell.font = Font(bold=True, size=10)
    header_row = 2 + len(summary_lines) + 1

    for col_idx, h in enumerate(class_headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    for r_offset, r_vals in enumerate(class_rows):
        row_idx = header_row + 1 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.alignment = Alignment(horizontal="center")
    autosize_columns(ws, start_row=header_row)

    # 2. 조건검증
    wv = wb.create_sheet("조건검증")
    for col_idx, h in enumerate(verify_headers, start=1):
        cell = wv.cell(row=1, column=col_idx, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")

    red = Font(bold=True, color="C00000")
    for r_offset, r_vals in enumerate(verify_rows):
        row_idx = 2 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            wv.cell(row=row_idx, column=col_idx, value=val)
        judge = wv.cell(row=row_idx, column=4)
        if judge.value == "확인 필요":
            judge.font = red
        if wv.cell(row=row_idx, column=1).value == "경고":
            wv.cell(row=row_idx, column=2).font = Font(color="B45309")
        for col_idx in (2, 3):
            wv.cell(row=row_idx, column=col_idx).alignment = Alignment(wrap_text=True, vertical="top")

    wv.column_dimensions["A"].width = 8
    wv.column_dimensions["B"].width = 56
    wv.column_dimensions["C"].width = 80
    wv.column_dimensions["D"].width = 12

    # 3. 전체편성결과
    wt = wb.create_sheet("전체편성결과")
    for col_idx, h in enumerate(total_headers, start=1):
        wt.cell(row=1, column=col_idx, value=h)
    for r_offset, r_vals in enumerate(total_rows):
        row_idx = 2 + r_offset
        for col_idx, val in enumerate(r_vals, start=1):
            wt.cell(row=row_idx, column=col_idx, value=val)

    last_col = len(total_headers)
    apply_header_filter(wt, last_col, len(total_rows))
    for target_col_name in ("배정반", "배정반번호"):
        t_idx = total_headers.index(target_col_name) + 1
        wt.cell(row=1, column=t_idx).fill = PatternFill(start_color="FDE047", end_color="FDE047", fill_type="solid")
        highlight = PatternFill(start_color="FEF08A", end_color="FEF08A", fill_type="solid")
        for row_idx in range(2, len(total_rows) + 2):
            wt.cell(row=row_idx, column=t_idx).fill = highlight
    align_column_right(wt, total_headers, "고유번호")
    autosize_columns(wt)

    # 4. 각반 시트 ('가', '나', '다', ...)
    sheet_cols = [
        "고유번호", "현재반", "배정반번호", "이름", "성별",
        "생년월일", "구분", "등수", "진상", "다문화", "비고",
    ]
    for c in range(num_classes):
        members = sorted_classes[c]
        name = class_label(c)
        wc = wb.create_sheet(name)
        for col_idx, h in enumerate(sheet_cols, start=1):
            wc.cell(row=1, column=col_idx, value=h)
        for idx, student_i in enumerate(members, start=1):
            row_idx = 1 + idx
            row_vals = [
                table.value_at(student_i, "고유번호"),
                table.value_at(student_i, "현재반"),
                idx,
                table.value_at(student_i, "이름"),
                table.value_at(student_i, "성별"),
                table.value_at(student_i, "생년월일"),
                table.value_at(student_i, "구분"),
                table.value_at(student_i, "등수"),
                table.value_at(student_i, "진상"),
                table.value_at(student_i, "다문화"),
                table.value_at(student_i, "비고"),
            ]
            for col_idx, val in enumerate(row_vals, start=1):
                wc.cell(row=row_idx, column=col_idx, value=val)
        apply_header_filter(wc, len(sheet_cols), len(members))
        align_column_right(wc, sheet_cols, "고유번호")
        autosize_columns(wc)

    wb.save(save_path)
    return unresolved
