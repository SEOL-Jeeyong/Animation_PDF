"""PPT 애니메이션 단계 분할 PDF 변환 데스크톱 애플리케이션 실행 진입점."""

from __future__ import annotations

import sys

from animpdf.gui.main_window import run_app


if __name__ == "__main__":
    sys.exit(run_app())
