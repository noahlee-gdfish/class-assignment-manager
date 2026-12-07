"""HWPX 아웃풋 생성 (한컴오피스 미설치 환경 지원 - 순수 표준 라이브러리)"""

import html
import os
import re
import sys
import zipfile

from .assignment import AssignmentResult
from .constants import HWPX_TEMPLATE_NAME
from .excel_writer import _build_assignment_lookup
from .students import StudentTable
from .utils import class_label, increment_grade, norm_text, parse_number, sort_key_code


def _resolve_hwpx_template_path() -> str:
    candidates = []
    if hasattr(sys, "_MEIPASS"):
        candidates.append(os.path.join(sys._MEIPASS, HWPX_TEMPLATE_NAME))
    here = os.path.dirname(os.path.abspath(__file__))
    candidates.append(os.path.join(here, HWPX_TEMPLATE_NAME))
    candidates.append(os.path.join(os.path.dirname(here), HWPX_TEMPLATE_NAME))  # 프로젝트 루트
    candidates.append(os.path.join(os.getcwd(), HWPX_TEMPLATE_NAME))
    for p in candidates:
        if p and os.path.isfile(p):
            return p
    raise FileNotFoundError(
        f"HWPX 템플릿 파일('{HWPX_TEMPLATE_NAME}')을 찾을 수 없습니다."
    )


def _hwpx_lineseg_xml(vertsize: int = 950, width: int = 40000) -> str:
    baseline = int(vertsize * 0.85)
    spacing = int(vertsize * 0.2)
    return (
        "<hp:linesegarray>"
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{vertsize}" textheight="{vertsize}" '
        f'baseline="{baseline}" spacing="{spacing}" horzpos="0" horzsize="{width}" flags="393216"/>'
        "</hp:linesegarray>"
    )


def _hwpx_para_xml(
    text: str,
    char_pr_id: int = 0,
    para_pr_id: int = 0,
    page_break: int = 0,
    para_id: int = 0,
) -> str:
    escaped = html.escape(text, quote=False)
    vertsize = 1400 if char_pr_id == 2 else 950
    return (
        f'<hp:p id="{para_id}" paraPrIDRef="{para_pr_id}" styleIDRef="0" '
        f'pageBreak="{page_break}" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="{char_pr_id}"><hp:t>{escaped}</hp:t></hp:run>'
        f"{_hwpx_lineseg_xml(vertsize=vertsize, width=51024)}"
        "</hp:p>"
    )


def _hwpx_tc_xml(
    text: str,
    col_addr: int,
    row_addr: int,
    width: int,
    height: int,
    border_fill_id: int,
    char_pr_id: int = 0,
    para_pr_id: int = 1,
    col_span: int = 1,
    row_span: int = 1,
    is_hdr: bool = False,
    para_id: int = 2147483648,
) -> str:
    escaped = html.escape(str(text), quote=False)
    vertsize = 950
    inner_w = max(1000, width - 282)
    return (
        f'<hp:tc name="" header="{"1" if is_hdr else "0"}" hasMargin="0" '
        f'protect="0" editable="0" dirty="0" borderFillIDRef="{border_fill_id}">'
        '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" '
        'linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" '
        'hasTextRef="0" hasNumRef="0">'
        f'<hp:p id="{para_id}" paraPrIDRef="{para_pr_id}" styleIDRef="0" '
        'pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="{char_pr_id}"><hp:t>{escaped}</hp:t></hp:run>'
        f"{_hwpx_lineseg_xml(vertsize=vertsize, width=inner_w)}"
        "</hp:p>"
        "</hp:subList>"
        f'<hp:cellAddr colAddr="{col_addr}" rowAddr="{row_addr}"/>'
        f'<hp:cellSpan colSpan="{col_span}" rowSpan="{row_span}"/>'
        f'<hp:cellSz width="{width}" height="{height}"/>'
        '<hp:cellMargin left="141" right="141" top="141" bottom="141"/>'
        "</hp:tc>"
    )


def _hwpx_roster_table_xml(
    student_rows: list[list[str]],
    col_widths_hwpunit: list[int],
    table_id: int = 1001,
    row_height: int = 1850,
    para_id: int = 10,
    group_by: str = "current",
) -> str:
    col_cnt = 10
    total_width = sum(col_widths_hwpunit)
    hdr_height = row_height
    total_rows = 2 + len(student_rows)
    total_height = total_rows * row_height
    tr_list = []

    top_group_label = "이전학적" if group_by == "assigned" else "진급학적"

    r0_specs = [
        ("학년", 0, col_widths_hwpunit[0], hdr_height * 2, 1, 2),
        ("반", 1, col_widths_hwpunit[1], hdr_height * 2, 1, 2),
        ("번호", 2, col_widths_hwpunit[2], hdr_height * 2, 1, 2),
        ("성명", 3, col_widths_hwpunit[3], hdr_height * 2, 1, 2),
        ("성별", 4, col_widths_hwpunit[4], hdr_height * 2, 1, 2),
        ("생년월일", 5, col_widths_hwpunit[5], hdr_height * 2, 1, 2),
        (top_group_label, 6, col_widths_hwpunit[6] + col_widths_hwpunit[7] + col_widths_hwpunit[8], hdr_height, 3, 1),
        ("비고", 9, col_widths_hwpunit[9], hdr_height * 2, 1, 2),
    ]
    r0_cells = [
        _hwpx_tc_xml(
            lbl, c_addr, 0, w, h,
            col_span=c_span, row_span=r_span,
            is_hdr=True, border_fill_id=19, char_pr_id=6,
        )
        for lbl, c_addr, w, h, c_span, r_span in r0_specs
    ]
    tr_list.append(f'<hp:tr>{"".join(r0_cells)}</hp:tr>')

    r1_cells = [
        _hwpx_tc_xml(
            sub_lbl, 6 + offset, 1, col_widths_hwpunit[6 + offset], hdr_height,
            is_hdr=True, border_fill_id=19, char_pr_id=6,
        )
        for offset, sub_lbl in enumerate(["학년", "반", "번호"])
    ]
    tr_list.append(f'<hp:tr>{"".join(r1_cells)}</hp:tr>')

    for s_idx, s_row in enumerate(student_rows):
        r_addr = 2 + s_idx
        cells = [
            _hwpx_tc_xml(
                s_row[c_idx] if c_idx < len(s_row) else "",
                c_idx, r_addr, col_widths_hwpunit[c_idx], row_height,
                is_hdr=False, border_fill_id=4, char_pr_id=0,
            )
            for c_idx in range(col_cnt)
        ]
        tr_list.append(f'<hp:tr>{"".join(cells)}</hp:tr>')

    return (
        f'<hp:p id="{para_id}" paraPrIDRef="1" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="0">'
        f'<hp:tbl id="{table_id}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
        f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" '
        f'rowCnt="{total_rows}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="4" noAdjust="0">'
        f'<hp:sz width="{total_width}" widthRelTo="ABSOLUTE" height="{total_height}" heightRelTo="ABSOLUTE" protect="0"/>'
        f'<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
        f'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" '
        f'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
        f'<hp:outMargin left="0" right="0" top="120" bottom="120"/>'
        f'<hp:inMargin left="80" right="80" top="40" bottom="40"/>'
        f'{"".join(tr_list)}'
        f'</hp:tbl>'
        f'</hp:run>'
        f'<hp:linesegarray>'
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{total_height}" textheight="{total_height}" '
        f'baseline="{int(total_height * 0.85)}" spacing="200" horzpos="0" horzsize="{total_width}" flags="393216"/>'
        f'</hp:linesegarray>'
        f'</hp:p>'
    )


def _hwpx_summary_table_xml(
    class_blocks: list[tuple[str, dict[int, dict[str, int]], bool]],
    col_widths_hwpunit: list[int],
    table_id: int = 2001,
    row_height: int = 1450,
    para_id: int = 500,
    bold_char_pr_id: int = 6,
    total_border_fill_id: int = 4,
) -> str:
    grades = [1, 2, 3, 4, 5, 6]
    col_cnt = 9
    total_width = sum(col_widths_hwpunit)
    total_rows = 1 + len(class_blocks) * 3
    total_height = total_rows * row_height
    tr_list = []

    hdr_labels = ["반", ""] + [f"{g}학년" for g in grades] + ["총계"]
    hdr_cells = [
        _hwpx_tc_xml(
            lbl, c_idx, 0, col_widths_hwpunit[c_idx], row_height,
            is_hdr=True, border_fill_id=19, char_pr_id=bold_char_pr_id,
        )
        for c_idx, lbl in enumerate(hdr_labels)
    ]
    tr_list.append(f'<hp:tr>{"".join(hdr_cells)}</hp:tr>')

    cur_row = 1
    for idx_b, (label_text, by_grade, is_total_row) in enumerate(class_blocks):
        is_final_total = bool(is_total_row) or (
            idx_b == len(class_blocks) - 1 and label_text.strip() == "계"
        )
        cell_bf_id = total_border_fill_id if is_final_total else 4
        c_pr_id = bold_char_pr_id if is_final_total else 0

        genders = [("남", "m"), ("여", "f"), ("계", "t")]
        for g_idx, (g_kor, g_key) in enumerate(genders):
            cells = []
            if g_idx == 0:
                cells.append(
                    _hwpx_tc_xml(
                        label_text, 0, cur_row, col_widths_hwpunit[0], row_height * 3,
                        row_span=3, is_hdr=is_final_total, border_fill_id=cell_bf_id,
                        char_pr_id=c_pr_id,
                    )
                )
            cells.append(
                _hwpx_tc_xml(
                    g_kor, 1, cur_row, col_widths_hwpunit[1], row_height,
                    is_hdr=is_final_total, border_fill_id=cell_bf_id,
                    char_pr_id=c_pr_id,
                )
            )
            for idx_g, g_num in enumerate(grades):
                c_addr = 2 + idx_g
                cnt = by_grade.get(g_num, {}).get(g_key, 0)
                cell_txt = str(cnt) if cnt > 0 else "."
                cells.append(
                    _hwpx_tc_xml(
                        cell_txt, c_addr, cur_row, col_widths_hwpunit[c_addr], row_height,
                        is_hdr=is_final_total, border_fill_id=cell_bf_id,
                        char_pr_id=c_pr_id,
                    )
                )
            cells.append(
                _hwpx_tc_xml(
                    "", 8, cur_row, col_widths_hwpunit[8], row_height,
                    is_hdr=is_final_total, border_fill_id=cell_bf_id,
                    char_pr_id=c_pr_id,
                )
            )
            tr_list.append(f'<hp:tr>{"".join(cells)}</hp:tr>')
            cur_row += 1

    return (
        f'<hp:p id="{para_id}" paraPrIDRef="1" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        f'<hp:run charPrIDRef="0">'
        f'<hp:tbl id="{table_id}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" '
        f'textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" '
        f'rowCnt="{total_rows}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="4" noAdjust="0">'
        f'<hp:sz width="{total_width}" widthRelTo="ABSOLUTE" height="{total_height}" heightRelTo="ABSOLUTE" protect="0"/>'
        f'<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" '
        f'holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" '
        f'horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
        f'<hp:outMargin left="0" right="0" top="120" bottom="120"/>'
        f'<hp:inMargin left="80" right="80" top="40" bottom="40"/>'
        f'{"".join(tr_list)}'
        f'</hp:tbl>'
        f'</hp:run>'
        f'<hp:linesegarray>'
        f'<hp:lineseg textpos="0" vertpos="0" vertsize="{total_height}" textheight="{total_height}" '
        f'baseline="{int(total_height * 0.85)}" spacing="200" horzpos="0" horzsize="{total_width}" flags="393216"/>'
        f'</hp:linesegarray>'
        f'</hp:p>'
    )


def _classify_gender(raw_gender: str) -> str:
    g = norm_text(raw_gender)
    if g.startswith("남") or g.upper() in ("M", "MALE"):
        return "남"
    if g.startswith("여") or g.upper() in ("F", "FEMALE"):
        return "여"
    return ""


def _parse_grade_num(raw_grade: str) -> int | None:
    num = parse_number(raw_grade)
    if num is None:
        return None
    val = int(round(num))
    return val if 1 <= val <= 6 else None


def _get_template_sec_open_tag(template_path: str) -> str:
    with zipfile.ZipFile(template_path, "r") as zin:
        sec0_text = zin.read("Contents/section0.xml").decode("utf-8")
    m = re.search(r"<hs:sec\b[^>]*>", sec0_text)
    if not m:
        raise ValueError("템플릿 section0.xml에서 <hs:sec> 태그를 찾지 못했습니다.")
    return m.group(0)


def _build_hwpx_section0_xml(
    table: StudentTable,
    result: AssignmentResult,
    num_classes: int,
    template_path: str | None = None,
    group_by: str = "current",
) -> bytes:
    tpl_path = template_path or _resolve_hwpx_template_path()
    sec_open_tag = _get_template_sec_open_tag(tpl_path)

    _, assigned_class_name, assigned_class_no = _build_assignment_lookup(
        table, result, num_classes
    )

    roster_widths = [3200, 3200, 3200, 5200, 3200, 6800, 3400, 3400, 3400, 10788]

    class_groups: dict[str, list[int]] = {}
    if group_by == "assigned":
        for i in range(len(table)):
            c_key = assigned_class_name[i] or "미지정"
            class_groups.setdefault(c_key, []).append(i)

        assigned_order = {class_label(c): c for c in range(num_classes)}
        sorted_group_keys = sorted(
            class_groups.keys(),
            key=lambda lbl: (0, assigned_order[lbl], lbl) if lbl in assigned_order else (1, 0, lbl),
        )
    else:
        has_current_class = table.has_col("현재반") and any(
            norm_text(table.value_at(i, "현재반")) != "" for i in range(len(table))
        )
        for i in range(len(table)):
            if has_current_class:
                c_key = norm_text(table.value_at(i, "현재반")) or "미지정"
            else:
                c_key = assigned_class_name[i] or "미지정"
            class_groups.setdefault(c_key, []).append(i)

        def _class_sort_key(label: str):
            num = parse_number(label)
            if num is not None and re.fullmatch(r"\d+\s*반?", label):
                return (0, int(num), label)
            return (1, 0, label)

        sorted_group_keys = sorted(class_groups.keys(), key=_class_sort_key)

    summary_class_labels = [class_label(c) for c in range(num_classes)]
    per_class_grade_gender: dict[str, dict[int, dict[str, int]]] = {
        lbl: {g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)}
        for lbl in summary_class_labels
    }
    total_grade_gender: dict[int, dict[str, int]] = {
        g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)
    }

    for i in range(len(table)):
        c_lbl = assigned_class_name[i]
        if c_lbl not in per_class_grade_gender:
            per_class_grade_gender[c_lbl] = {g: {"m": 0, "f": 0, "t": 0} for g in range(1, 7)}
            summary_class_labels.append(c_lbl)
        next_grade_str = increment_grade(table.value_at(i, "학년"))
        g_num = _parse_grade_num(next_grade_str)
        if g_num is None:
            continue
        g_kind = _classify_gender(table.value_at(i, "성별"))
        per_class_grade_gender[c_lbl][g_num]["t"] += 1
        total_grade_gender[g_num]["t"] += 1
        if g_kind == "남":
            per_class_grade_gender[c_lbl][g_num]["m"] += 1
            total_grade_gender[g_num]["m"] += 1
        elif g_kind == "여":
            per_class_grade_gender[c_lbl][g_num]["f"] += 1
            total_grade_gender[g_num]["f"] += 1

    all_summary_blocks: list[tuple[str, dict[int, dict[str, int]], bool]] = [
        (lbl, per_class_grade_gender[lbl], False) for lbl in summary_class_labels
    ]
    all_summary_blocks.append(("계", total_grade_gender, True))
    summary_widths = [6800, 4200, 5312, 5312, 5312, 5312, 5312, 5312, 6128]

    sec_pr = (
        '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0">'
        '<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" '
        'outlineShapeIDRef="0" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">'
        '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
        '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
        '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" '
        'border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/>'
        '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
        '<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
        '<hp:margin header="0" footer="0" gutter="0" left="4252" right="4252" top="4252" bottom="4252"/>'
        "</hp:pagePr>"
        "<hp:footNotePr>"
        '<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="283" belowLine="567" aboveLine="850"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="EACH_COLUMN" beneathText="0"/>'
        "</hp:footNotePr>"
        "<hp:endNotePr>"
        '<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
        '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
        '<hp:noteSpacing betweenNotes="0" belowLine="567" aboveLine="850"/>'
        '<hp:numbering type="CONTINUOUS" newNum="1"/>'
        '<hp:placement place="END_OF_DOCUMENT" beneathText="0"/>'
        "</hp:endNotePr>"
        '<hp:pageBorderFill type="BOTH" borderFillIDRef="1" textBorder="PAPER" headerInside="0" footerInside="0" fillArea="PAPER">'
        '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
        "</hp:pageBorderFill>"
        "</hp:secPr>"
        "</hp:run>"
        "</hp:p>"
    )

    body_parts = [sec_pr]
    para_id_counter = 1
    tbl_id_counter = 1001

    for c_idx, c_key in enumerate(sorted_group_keys):
        if group_by == "assigned":
            members = sorted(
                class_groups[c_key],
                key=lambda idx: (assigned_class_no[idx], sort_key_code(table.value_at(idx, "고유번호"))),
            )
            student_rows = [
                [
                    increment_grade(table.value_at(idx, "학년")),
                    assigned_class_name[idx],
                    str(assigned_class_no[idx]),
                    norm_text(table.value_at(idx, "이름")),
                    norm_text(table.value_at(idx, "성별")),
                    norm_text(table.value_at(idx, "생년월일")),
                    norm_text(table.value_at(idx, "학년")),
                    norm_text(table.value_at(idx, "현재반")),
                    norm_text(table.value_at(idx, "현재번호")),
                    norm_text(table.value_at(idx, "비고")),
                ]
                for idx in members
            ]
        else:
            members = sorted(
                class_groups[c_key],
                key=lambda idx: sort_key_code(table.value_at(idx, "고유번호")),
            )
            student_rows = [
                [
                    norm_text(table.value_at(idx, "학년")),
                    norm_text(table.value_at(idx, "현재반")),
                    norm_text(table.value_at(idx, "현재번호")),
                    norm_text(table.value_at(idx, "이름")),
                    norm_text(table.value_at(idx, "성별")),
                    norm_text(table.value_at(idx, "생년월일")),
                    increment_grade(table.value_at(idx, "학년")),
                    assigned_class_name[idx],
                    str(assigned_class_no[idx]),
                    norm_text(table.value_at(idx, "비고")),
                ]
                for idx in members
            ]

        body_parts.append(
            _hwpx_para_xml(
                f"{c_key} 반편성 명단",
                char_pr_id=3,
                para_pr_id=0,
                page_break=1 if c_idx > 0 else 0,
                para_id=para_id_counter,
            )
        )
        para_id_counter += 1

        body_parts.append(
            _hwpx_roster_table_xml(
                student_rows,
                roster_widths,
                table_id=tbl_id_counter,
                row_height=1850,
                para_id=para_id_counter,
                group_by=group_by,
            )
        )
        para_id_counter += 1
        tbl_id_counter += 1

    chunk_size = 12
    summary_chunks = [
        all_summary_blocks[i : i + chunk_size]
        for i in range(0, len(all_summary_blocks), chunk_size)
    ]
    summary_tbl_id = 2001

    for chunk_idx, chunk in enumerate(summary_chunks):
        if chunk_idx == 0:
            body_parts.append(
                _hwpx_para_xml(
                    "",
                    char_pr_id=0,
                    para_pr_id=0,
                    page_break=1 if sorted_group_keys else 0,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1
            body_parts.append(
                _hwpx_para_xml(
                    "학년학급 배정예정 학생수",
                    char_pr_id=3,
                    para_pr_id=1,
                    page_break=0,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1
        else:
            body_parts.append(
                _hwpx_para_xml(
                    "",
                    char_pr_id=0,
                    para_pr_id=0,
                    page_break=1,
                    para_id=para_id_counter,
                )
            )
            para_id_counter += 1

        body_parts.append(
            _hwpx_summary_table_xml(
                chunk,
                summary_widths,
                table_id=summary_tbl_id,
                row_height=1450,
                para_id=para_id_counter,
                bold_char_pr_id=6,
                total_border_fill_id=23,
            )
        )
        para_id_counter += 1
        summary_tbl_id += 1

    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{sec_open_tag}{"".join(body_parts)}</hs:sec>'.encode("utf-8")


def _build_minimal_empty_section_xml(sec_open_tag: str) -> bytes:
    empty_p = (
        '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0"><hp:t></hp:t></hp:run>'
        "</hp:p>"
    )
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{sec_open_tag}{empty_p}</hs:sec>'.encode(
        "utf-8"
    )


def _is_extra_section_entry(filename: str) -> bool:
    m = re.fullmatch(r"Contents/section(\d+)\.xml", filename)
    return bool(m and int(m.group(1)) >= 1)


def write_result_hwpx(
    save_path: str,
    table: StudentTable,
    result: AssignmentResult,
    num_classes: int,
    template_path: str | None = None,
    group_by: str = "current",
):
    tpl_path = template_path or _resolve_hwpx_template_path()
    sec_open_tag = _get_template_sec_open_tag(tpl_path)
    section0_bytes = _build_hwpx_section0_xml(
        table, result, num_classes, template_path=tpl_path, group_by=group_by
    )
    empty_section_bytes = _build_minimal_empty_section_xml(sec_open_tag)

    with zipfile.ZipFile(tpl_path, "r") as zin, zipfile.ZipFile(
        save_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename == "Contents/section0.xml":
                data = section0_bytes
            elif _is_extra_section_entry(item.filename):
                data = empty_section_bytes
            else:
                data = zin.read(item.filename)

            compress_type = (
                zipfile.ZIP_STORED if item.filename == "mimetype" else zipfile.ZIP_DEFLATED
            )
            zout.writestr(item.filename, data, compress_type=compress_type)
