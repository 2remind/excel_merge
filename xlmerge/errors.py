"""사용자에게 그대로 보여 줄 오류."""


class AppError(Exception):
    def __init__(self, message: str, title: str = "오류"):
        super().__init__(message)
        self.title = title
