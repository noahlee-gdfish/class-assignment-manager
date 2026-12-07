"""프로그램 전용 예외"""


class ConditionError(Exception):
    def __init__(self, messages):
        super().__init__("\n".join(messages))
        self.messages = list(messages)
