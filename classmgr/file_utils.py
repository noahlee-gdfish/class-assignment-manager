"""파일 잠금 확인"""

import os


LOCKED_MSG = (
    "저장하려는 파일이 엑셀이나 다른 프로그램에서 열려 있습니다.\n\n{name}\n\n"
    "파일을 닫은 뒤 [다시 시도]를 눌러 주세요."
)


def is_file_locked(path):
    if not os.path.exists(path):
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False
