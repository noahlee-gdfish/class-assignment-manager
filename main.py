"""학급 반 편성 매니저 - 실행 진입점"""
from classmgr.gui import ClassAssignmentApp, tk

VERSION = "1.1.05"
DEVELOPER = "백수고등어"


if __name__ == "__main__":
    root = tk.Tk()
    app = ClassAssignmentApp(root, version=VERSION, developer=DEVELOPER)
    root.mainloop()
