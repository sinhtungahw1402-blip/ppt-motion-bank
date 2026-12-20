"""Single source of truth cho phiên bản hiện tại của PPT Motion Bank."""

APP_NAME = "PPT Motion Bank"
APP_VERSION = "2.0.0"
GITHUB_REPO = "sinhtungahw1402-blip/ppt-motion-bank"
# Tải thẳng latest.json từ Release mới nhất, KHÔNG qua GitHub API
# (API không đăng nhập bị giới hạn 60 lượt/giờ theo IP dùng chung).
DEFAULT_UPDATE_MANIFEST_URL = (
    f"https://github.com/{GITHUB_REPO}/releases/latest/download/latest.json"
)
