"""반 편성 실행 작업 (백그라운드 스레드)"""

import os

from .assignment import assign_classes
from .conditions import load_pair_sheets_from_roster, read_condition_workbook
from .errors import ConditionError
from .excel_writer import write_result_excel
from .hwpx_writer import write_result_hwpx
from .students import load_student_table


def run_job(q, wait_retry, s_path, b_path, num_classes, out_dir, save_path, hwpx_paths):
    """백그라운드 스레드에서 실행한다. 진행 상황은 q로 전달한다.

    wait_retry(): 파일이 열려 있을 때 사용자의 재시도 여부를 기다려 돌려준다.
    """
    try:
        os.makedirs(out_dir, exist_ok=True)

        table = load_student_table(s_path)
        for col in ("학생개인번호", "이름"):
            if col not in table.columns:
                raise ConditionError([f"학생명단 엑셀에 '{col}' 열이 없습니다."])

        specs = read_condition_workbook(b_path)
        avoid_entries, together_entries = load_pair_sheets_from_roster(s_path)

        result = assign_classes(
            table,
            specs,
            avoid_entries,
            num_classes,
            progress=lambda f: q.put(("progress", f)),
            together_entries=together_entries,
        )
        q.put(("status", "결과 엑셀 파일을 만드는 중입니다..."))
        while True:
            try:
                unresolved = write_result_excel(
                    save_path,
                    table,
                    result,
                    num_classes,
                    os.path.basename(s_path),
                    os.path.basename(b_path),
                )
                break
            except PermissionError:
                q.put(("locked", save_path))
                if not wait_retry():
                    q.put(("cancelled",))
                    return

        saved_hwpx_list = []
        if hwpx_paths:
            for mode, label in (("current", "현재반 기준"), ("assigned", "진급반 기준")):
                h_path = hwpx_paths[mode]
                q.put(("status", f"이지에듀 HWPX 파일({label})을 만드는 중입니다..."))
                while True:
                    try:
                        write_result_hwpx(h_path, table, result, num_classes, group_by=mode)
                        saved_hwpx_list.append(h_path)
                        break
                    except PermissionError:
                        q.put(("locked", h_path))
                        if not wait_retry():
                            q.put(("cancelled",))
                            return

        q.put(("done", save_path, saved_hwpx_list, len(result.warnings), len(unresolved)))
    except ConditionError as e:
        q.put(("cond_error", e.messages))
    except Exception as e:
        q.put(("error", str(e)))
