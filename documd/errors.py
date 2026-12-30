"""共用錯誤類別（不依賴任何第三方套件，令缺少依賴時伺服器仍可啟動並顯示原因）。"""


class ConversionError(Exception):
    """轉換失敗或結果不可用。message 會直接顯示給使用者；code 只供程式判斷。"""

    def __init__(self, code: str, message: str, http_status: int = 422):
        super().__init__(message)
        self.code = code
        self.message = message
        self.http_status = http_status
