"""애플리케이션 전용 예외 계층 모듈."""

from __future__ import annotations


class AnimPdfError(Exception):
    """애니메이션 PDF 변환 과정에서 발생하는 기본 예외."""


class PowerPointNotFoundError(AnimPdfError):
    """로컬 시스템에 Microsoft PowerPoint 데스크톱 버전이 없거나 COM 연결에 실패할 때 발생한다."""


class SlideSplitError(AnimPdfError):
    """PowerPoint 슬라이드 애니메이션 분해 또는 벡터 PDF 내보내기 중 오류가 발생할 때 발생한다."""


class PdfPostProcessError(AnimPdfError):
    """pikepdf를 이용한 /Trans 및 /PageLabels 주입 중 오류가 발생할 때 발생한다."""


class ConversionCancelledError(AnimPdfError):
    """사용자가 변환 작업을 취소했을 때 발생한다."""
