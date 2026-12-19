"""Windows 다크/라이트 모드와 무관하게 일관된 가독성을 보장하는 Qt 팔레트 및 QSS 모듈."""

from __future__ import annotations

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication, QStyleFactory

APP_STYLESHEET = """
QMainWindow, QWidget#centralRoot {
    background-color: #F5F7FA;
    color: #181C24;
    font-family: "Malgun Gothic", "Segoe UI", sans-serif;
    font-size: 10pt;
}

QDialog, QMessageBox {
    background-color: #FFFFFF;
    color: #181C24;
    font-family: "Malgun Gothic", "Segoe UI", sans-serif;
    font-size: 10pt;
}

QFrame#cardFrame {
    background-color: #FFFFFF;
    border: 1px solid #DDE2EA;
    border-radius: 8px;
}

QLabel {
    background-color: transparent;
    color: #1E2430;
    font-size: 10pt;
}

QLabel#headerTitle {
    color: #11151C;
    font-size: 15pt;
    font-weight: 700;
}

QLabel#headerSubtitle {
    color: #556070;
    font-size: 9.5pt;
}

QLabel#sectionTitle {
    color: #1E2430;
    font-size: 10.5pt;
    font-weight: 700;
}

QLabel#mutedHint {
    color: #667285;
    font-size: 9pt;
}

QRadioButton {
    background-color: transparent;
    color: #1E2430;
    spacing: 8px;
    min-height: 24px;
    padding: 2px 4px;
    font-size: 10pt;
}

QRadioButton:disabled {
    color: #8C96A6;
}

QRadioButton::indicator {
    width: 13px;
    height: 13px;
    border-radius: 8px;
    border: 1.5px solid #8592A6;
    background-color: #FFFFFF;
}

QRadioButton::indicator:hover {
    border-color: #1D5BD6;
}

QRadioButton::indicator:checked {
    width: 7px;
    height: 7px;
    border-radius: 8px;
    border: 4.5px solid #1D5BD6;
    background-color: #FFFFFF;
}

QRadioButton::indicator:disabled {
    border-color: #CBD2DE;
    background-color: #F0F2F6;
}

QListWidget#pptxDropList {
    background-color: #FAFBFD;
    color: #1E2430;
    border: 1px dashed #B9C3D4;
    border-radius: 6px;
    padding: 6px;
    outline: none;
}

QListWidget#pptxDropList[dragActive="true"] {
    background-color: #EEF4FF;
    border: 2px dashed #1D5BD6;
}

QListWidget#pptxDropList::item {
    padding: 7px 10px;
    border-radius: 4px;
    color: #1E2430;
    background-color: transparent;
}

QListWidget#pptxDropList::item:hover {
    background-color: #F0F5FF;
}

QListWidget#pptxDropList::item:selected {
    background-color: #E6F0FF;
    color: #103A8C;
}

QLineEdit {
    background-color: #FFFFFF;
    color: #181C24;
    border: 1px solid #C8D0DC;
    border-radius: 6px;
    padding: 5px 10px;
    min-height: 24px;
    selection-background-color: #1D5BD6;
    selection-color: #FFFFFF;
}

QLineEdit:focus {
    border: 1.5px solid #1D5BD6;
}

QLineEdit:disabled {
    background-color: #F0F2F6;
    color: #8C96A6;
    border-color: #DCE1E9;
}

QComboBox, QDoubleSpinBox {
    min-height: 30px;
    padding-left: 8px;
    color: #181C24;
    background-color: #FFFFFF;
}

QComboBox:disabled, QDoubleSpinBox:disabled {
    color: #8C96A6;
    background-color: #F0F2F6;
}

QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #181C24;
    border: 1px solid #C8D0DC;
    selection-background-color: #E6F0FF;
    selection-color: #103A8C;
    outline: none;
    padding: 4px;
}

QComboBox QAbstractItemView::item {
    min-height: 30px;
    padding: 4px 10px;
    color: #181C24;
    background-color: #FFFFFF;
}

QComboBox QAbstractItemView::item:hover,
QComboBox QAbstractItemView::item:selected {
    background-color: #E6F0FF;
    color: #103A8C;
}

QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #C8D0DC;
    border-radius: 6px;
    padding: 6px 14px;
    min-height: 22px;
    color: #1E2430;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #F2F5FA;
    border-color: #B0BAC9;
}

QPushButton:pressed {
    background-color: #E6ECF5;
}

QPushButton:disabled {
    background-color: #F2F4F8;
    border-color: #DCE1E9;
    color: #9AA3B2;
}

QPushButton#primaryButton {
    background-color: #1D5BD6;
    border: 1px solid #184EB8;
    color: #FFFFFF;
    padding: 8px 20px;
    min-height: 26px;
    font-size: 10.5pt;
    font-weight: 700;
}

QPushButton#primaryButton:hover {
    background-color: #164BB5;
}

QPushButton#primaryButton:disabled {
    background-color: #9CB6EB;
    border-color: #9CB6EB;
    color: #F4F7FC;
}

QPushButton#dangerButton {
    background-color: #FFF5F5;
    border: 1px solid #E5B8B8;
    color: #B42318;
}

QPushButton#dangerButton:hover {
    background-color: #FEE4E2;
}

QProgressBar {
    background-color: #E8ECF2;
    border: none;
    border-radius: 5px;
    min-height: 10px;
    max-height: 10px;
    text-align: center;
}

QProgressBar::chunk {
    background-color: #1D5BD6;
    border-radius: 5px;
}

QPlainTextEdit#logConsole {
    background-color: #161B22;
    color: #DCE3EC;
    border: 1px solid #2D3542;
    border-radius: 6px;
    padding: 8px;
    font-family: "Consolas", "Malgun Gothic", monospace;
    font-size: 9pt;
}

QToolTip {
    background-color: #1E2430;
    color: #FFFFFF;
    border: 1px solid #343E52;
    padding: 4px 8px;
}
"""


def build_light_palette() -> QPalette:
    """OS 다크 모드 설정과 무관하게 모든 위젯·팝업의 전경/배경 대비를 보장하는 라이트 팔레트."""
    palette = QPalette()
    text_dark = QColor("#181C24")
    text_disabled = QColor("#8C96A6")
    white = QColor("#FFFFFF")
    window_bg = QColor("#F5F7FA")
    alt_bg = QColor("#FAFBFD")
    button_bg = QColor("#FFFFFF")
    mid_border = QColor("#B8C2D1")
    highlight_bg = QColor("#1D5BD6")
    highlight_fg = QColor("#FFFFFF")
    placeholder = QColor("#8C96A6")

    palette.setColor(QPalette.ColorRole.Window, window_bg)
    palette.setColor(QPalette.ColorRole.WindowText, text_dark)
    palette.setColor(QPalette.ColorRole.Base, white)
    palette.setColor(QPalette.ColorRole.AlternateBase, alt_bg)
    palette.setColor(QPalette.ColorRole.Text, text_dark)
    palette.setColor(QPalette.ColorRole.Button, button_bg)
    palette.setColor(QPalette.ColorRole.ButtonText, text_dark)
    palette.setColor(QPalette.ColorRole.BrightText, white)
    palette.setColor(QPalette.ColorRole.Light, white)
    palette.setColor(QPalette.ColorRole.Midlight, QColor("#EEF2F7"))
    palette.setColor(QPalette.ColorRole.Mid, mid_border)
    palette.setColor(QPalette.ColorRole.Dark, QColor("#98A4B8"))
    palette.setColor(QPalette.ColorRole.Shadow, QColor("#667285"))
    palette.setColor(QPalette.ColorRole.Highlight, highlight_bg)
    palette.setColor(QPalette.ColorRole.HighlightedText, highlight_fg)
    palette.setColor(QPalette.ColorRole.PlaceholderText, placeholder)
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#1E2430"))
    palette.setColor(QPalette.ColorRole.ToolTipText, white)

    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, text_disabled)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, text_disabled)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, text_disabled)
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Base, QColor("#F0F2F6"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Button, QColor("#F2F4F8"))
    return palette


def apply_light_theme(app: QApplication) -> None:
    """QApplication에 Fusion 스타일, 라이트 QPalette, 전역 QSS를 일괄 적용한다."""
    available = {name.lower(): name for name in QStyleFactory.keys()}
    if "fusion" in available:
        app.setStyle(QStyleFactory.create(available["fusion"]))
    app.setPalette(build_light_palette())
    app.setStyleSheet(APP_STYLESHEET)
