#Theme manager for light and dark modes.
# apply_theme(app, dark=True/False) sets the application palette and stylesheet.


from __future__ import annotations

import sys, os
from PyQt6.QtGui import QPalette, QColor
from PyQt6.QtWidgets import QApplication

def resource_path(name: str) -> str:
    if getattr(sys, "frozen", False):
        base = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name).replace("\\", "/")

# Catppuccin Macchiato-inspired dark theme
_DARK_BG = QColor("#1e1e2e")
_DARK_BG_ALT = QColor("#2a2a3c")
_DARK_FG = QColor("#f8f8f2")
_ACCENT = QColor("#89b4fa")
_POSITIVE = QColor("#a6e3a1")
_NEGATIVE = QColor("#f38ba8")
_GRAY = QColor("#6c7086")

# Modern light theme
_LIGHT_BG = QColor("#ffffff")
_LIGHT_BG_ALT = QColor("#f4f4f5")
_LIGHT_FG = QColor("#111827")
_ACCENT_LIGHT = QColor("#1d4ed8")
_POSITIVE_LIGHT = QColor("#16a34a")
_NEGATIVE_LIGHT = QColor("#dc2626")
_GRAY_LIGHT = QColor("#6b7280")


def _build_palette(dark: bool) -> QPalette:
    pal = QPalette()
    if dark:
        pal.setColor(QPalette.ColorRole.Window, _DARK_BG)
        pal.setColor(QPalette.ColorRole.AlternateBase, _DARK_BG_ALT)
        pal.setColor(QPalette.ColorRole.Base, QColor("#242436"))
        pal.setColor(QPalette.ColorRole.Text, _DARK_FG)
        pal.setColor(QPalette.ColorRole.WindowText, _DARK_FG)
        pal.setColor(QPalette.ColorRole.Button, _DARK_BG_ALT)
        pal.setColor(QPalette.ColorRole.ButtonText, _DARK_FG)
        pal.setColor(QPalette.ColorRole.Highlight, _ACCENT)
        pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#1e1e2e"))
        pal.setColor(QPalette.ColorRole.ToolTipBase, _DARK_BG_ALT)
        pal.setColor(QPalette.ColorRole.ToolTipText, _DARK_FG)
        pal.setColor(QPalette.ColorRole.Link, _ACCENT)
    else:
        pal.setColor(QPalette.ColorRole.Window, _LIGHT_BG)
        pal.setColor(QPalette.ColorRole.AlternateBase, _LIGHT_BG_ALT)
        pal.setColor(QPalette.ColorRole.Base, QColor("white"))
        pal.setColor(QPalette.ColorRole.Text, _LIGHT_FG)
        pal.setColor(QPalette.ColorRole.WindowText, _LIGHT_FG)
        pal.setColor(QPalette.ColorRole.Button, _LIGHT_BG_ALT)
        pal.setColor(QPalette.ColorRole.ButtonText, _LIGHT_FG)
        pal.setColor(QPalette.ColorRole.Highlight, _ACCENT_LIGHT)
        pal.setColor(QPalette.ColorRole.HighlightedText, QColor("white"))
        pal.setColor(QPalette.ColorRole.ToolTipBase, QColor("#ffffdc"))
        pal.setColor(QPalette.ColorRole.ToolTipText, _LIGHT_FG)
        pal.setColor(QPalette.ColorRole.Link, _ACCENT_LIGHT)
    return pal

_COMMON = f"""
QToolTip {{ border: 1px solid {_DARK_BG_ALT.name()}; padding: 5px; border-radius: 4px; }}
QStatusBar {{ font-size: 12px; }}
QSplitter::handle {{ background: transparent; }}
QSplitter::handle:horizontal {{ width: 4px; }}
QSplitter::handle:vertical {{ height: 4px; }}
"""

_DARK_SS = _COMMON + f"""
QWidget {{ background-color: {_DARK_BG.name()}; color: {_DARK_FG.name()}; }}
QMainWindow, QDialog {{ background-color: {_DARK_BG.name()}; }}

/* Menu Bar */
QMenuBar {{ background-color: {_DARK_BG.name()}; color: {_DARK_FG.name()}; }}
QMenuBar::item {{ padding: 6px 12px; background: transparent; color: {_DARK_FG.name()}; }}
QMenuBar::item:selected {{ background-color: #41415a; color: {_DARK_FG.name()}; }}
QMenuBar::item:pressed {{ background-color: #4b4b69; color: {_DARK_FG.name()}; }}

/* Sidebar */
#Sidebar {{ background-color: {_DARK_BG_ALT.name()}; border-right: 1px solid #36364f; }}

/* Buttons */
QPushButton {{
    background-color: #36364f; padding: 8px 14px;
    border-radius: 10px;
    border: 1px solid #44465e; /* subtle contrast border */
    font-weight: 500;
}}
QPushButton:hover {{ background-color: #41415a; border-color: #4b4d66; }}
QPushButton:pressed {{ background-color: #4b4b69; border-color: #565873; }}
QPushButton:checked {{ background-color: {_ACCENT.name()}; color: {_DARK_BG.name()}; border-color: {_ACCENT.name()}; }}
QPushButton:disabled {{
    background-color: #2b2b3c; color: {_GRAY.name()};
    border: 1px solid #35364a;
}}

/* Inputs */
QLineEdit, QComboBox {{
    background-color: #242436; border: 1px solid #36364f;
    padding: 6px 10px; border-radius: 10px;
}}
/* Ensure sidebar labels don't create square backgrounds */
#Sidebar QLabel {{ background: transparent; }}
QComboBox::drop-down {{
    border: none;
    width: 24px;
    subcontrol-position: center right;
    subcontrol-origin: padding;
    right: 4px;
}}
QComboBox::down-arrow {{
    image: url({resource_path("icons/arrow-down-white.svg")});
    width: 12px; height: 12px;
}}

/* Table and Tree */
QTableWidget, QTreeWidget {{
    gridline-color: transparent;
    background-color: {_DARK_BG_ALT.name()};
    border-radius: 12px;
    border: 1px solid #36364f;
}}
/* Round header corners */
QHeaderView::section:horizontal:first {{ border-top-left-radius: 12px; }}
QHeaderView::section:horizontal:last {{ border-top-right-radius: 12px; }}
QTableCornerButton::section {{ border-top-left-radius: 12px; }}
QTableWidget::item, QTreeWidget::item {{ padding: 5px 12px; }}
QTableWidget::item:alternate, QTreeWidget::item:alternate {{ background-color: #303042; }}
QHeaderView::section {{
    background-color: #36364f; font-weight: bold;
    padding: 6px; border: none; border-bottom: 1px solid #44465e;
}}
QHeaderView::down-arrow {{
    subcontrol-origin: padding;
    subcontrol-position: center right;
    image: url({resource_path("icons/arrow-down-white.svg")});
    width: 14px; height: 14px;
    right: 6px;
}}
QHeaderView::up-arrow {{
    subcontrol-origin: padding;
    subcontrol-position: center right;
    image: url({resource_path("icons/arrow-up-white.svg")});
    width: 14px; height: 14px;
    right: 6px;
}}
QTableCornerButton::section {{ background-color: #36364f; }}

/* GroupBox / Card */
QGroupBox {{
    font-weight: bold; border: 1px solid #36364f;
    margin-top: 1em; border-radius: 12px;
    padding: 6px;
}}
QGroupBox::title {{
    subcontrol-origin: margin; left: 10px; padding: 0 5px;
}}
#CompareCard {{
    background-color: {_DARK_BG_ALT.name()};
    border-radius: 14px;
    padding: 18px;
}}
#CompareCard QLabel {{ background-color: transparent; }}

/* Tabs */
QTabWidget::pane {{
    border: 1px solid #36364f;
    border-radius: 8px;
    background-color: {_DARK_BG.name()};
    top: -1px;
}}
QTabBar::tab {{
    background-color: #36364f;
    color: {_GRAY.name()};
    padding: 8px 18px;
    border: 1px solid #36364f;
    border-bottom: none;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 2px;
}}
QTabBar::tab:selected {{
    background-color: {_DARK_BG.name()};
    color: {_DARK_FG.name()};
    border-color: #36364f;
    border-bottom: 1px solid {_DARK_BG.name()};
}}
QTabBar::tab:hover:!selected {{
    background-color: #41415a;
    color: {_DARK_FG.name()};
}}

/* Positive/Negative/Neutral Colors */
.positive {{ color: {_POSITIVE.name()}; }}
.negative {{ color: {_NEGATIVE.name()}; }}
.neutral {{ color: {_GRAY.name()}; }}
"""

_LIGHT_SS = _COMMON + f"""
QWidget {{ background-color: {_LIGHT_BG.name()}; color: {_LIGHT_FG.name()}; }}
QMainWindow, QDialog {{ background-color: {_LIGHT_BG.name()}; }}

/* Sidebar */
#Sidebar {{ background-color: {_LIGHT_BG_ALT.name()}; border-right: 1px solid #e5e7eb; }}

/* Buttons */
QPushButton {{
    background-color: #e5e7eb; padding: 8px 14px;
    border-radius: 10px; color: #374151;
    border: 1px solid #d4d7dd; /* subtle depth border */
    font-weight: 500;
}}
QPushButton:hover {{ background-color: #d1d5db; border-color: #c7cbd2; }}
QPushButton:pressed {{ background-color: #9ca3af; border-color: #8b939f; }}
QPushButton:checked {{ background-color: {_ACCENT_LIGHT.name()}; color: white; border-color: {_ACCENT_LIGHT.name()}; }}
QPushButton:disabled {{
    background-color: #f1f2f4; color: #9ca3af;
    border: 1px solid #e2e5e9;
}}

/* Inputs */
QLineEdit, QComboBox {{
    background-color: white; border: 1px solid #d1d5db;
    padding: 6px 10px; border-radius: 10px;
}}
QComboBox::drop-down {{
    border: none;
    width: 24px;
    subcontrol-position: center right;
    subcontrol-origin: padding;
    right: 4px;
}}
QComboBox::down-arrow {{
    image: url({resource_path("icons/arrow-down-black.svg")});
    width: 12px; height: 12px;
}}

/* Table and Tree */
QTableWidget, QTreeWidget {{
    gridline-color: transparent;
    background-color: white;
    border: 1px solid #e5e7eb;
    border-radius: 12px;
}}
QHeaderView::section:horizontal:first {{ border-top-left-radius: 12px; }}
QHeaderView::section:horizontal:last {{ border-top-right-radius: 12px; }}
QTableCornerButton::section {{ border-top-left-radius: 12px; }}
QTableWidget::item, QTreeWidget::item {{ padding: 5px 12px; }}
QTableWidget::item:alternate, QTreeWidget::item:alternate {{ background-color: #f9fafb; }}
QHeaderView::section {{
    background-color: #f9fafb; font-weight: bold;
    padding: 6px; border: none; border-bottom: 1px solid #e5e7eb;
}}
QHeaderView::down-arrow {{
    subcontrol-origin: padding;
    subcontrol-position: center right;
    image: url({resource_path("icons/arrow-down-black.svg")});
    width: 14px; height: 14px;
    right: 6px;
}}
QHeaderView::up-arrow {{
    subcontrol-origin: padding;
    subcontrol-position: center right;
    image: url({resource_path("icons/arrow-up-black.svg")});
    width: 14px; height: 14px;
    right: 6px;
}}
QTableCornerButton::section {{ background-color: #f9fafb; }}

/* GroupBox / Card */
QGroupBox {{
    font-weight: bold; border: 1px solid #e5e7eb;
    margin-top: 1em; border-radius: 12px;
    padding: 6px;
}}
QGroupBox::title {{
    subcontrol-origin: margin; left: 10px; padding: 0 5px;
}}
#CompareCard {{
    background-color: white;
    border: 1px solid #e5e7eb;
    border-radius: 14px;
    padding: 18px;
}}
#CompareCard QLabel {{ background-color: transparent; }}

/* Tabs */
QTabWidget::pane {{
    border: 1px solid #e5e7eb;
    border-radius: 8px;
    background-color: {_LIGHT_BG.name()};
    top: -1px;
}}
QTabBar::tab {{
    background-color: #e5e7eb;
    color: {_GRAY_LIGHT.name()};
    padding: 8px 18px;
    border: 1px solid #e5e7eb;
    border-bottom: none;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 2px;
}}
QTabBar::tab:selected {{
    background-color: {_LIGHT_BG.name()};
    color: {_LIGHT_FG.name()};
    border-color: #e5e7eb;
    border-bottom: 1px solid {_LIGHT_BG.name()};
}}
QTabBar::tab:hover:!selected {{
    background-color: #d1d5db;
    color: {_LIGHT_FG.name()};
}}

/* Positive/Negative/Neutral Colors */
.positive {{ color: {_POSITIVE_LIGHT.name()}; }}
.negative {{ color: {_NEGATIVE_LIGHT.name()}; }}
.neutral {{ color: {_GRAY_LIGHT.name()}; }}
"""


def _bet_editor_style(dark: bool) -> str:
    if dark:
        card, border, muted = "#29293d", "#3c3e57", "#bfc5dc"
        accent, ink, hover, error = "#89b4fa", "#171927", "#aacbff", "#ff9ba9"
        field, edge = "#202032", "#494c67"
    else:
        card, border, muted = "#f6f8fc", "#dce2ed", "#495874"
        accent, ink, hover, error = "#1d4ed8", "#ffffff", "#173eae", "#b42339"
        field, edge = "#ffffff", "#c5cede"
    return f"""
    #BetSection {{ background: {card}; border: 1px solid {border}; border-radius: 14px; }}
    #BetEditor QLabel, #BetEditor #BetField {{ background: transparent; }}
    #BetEditor #EditorTitle {{ font-size: 22px; font-weight: bold; }}
    #BetEditor #SectionTitle {{ font-size: 16px; font-weight: bold; }}
    #BetEditor #Step {{ color: {accent}; background: {field}; border-radius: 12px; font-weight: bold; }}
    #BetEditor #Hint, #BetEditor #Caption {{ color: {muted}; }}
    #BetEditor #Potential {{ color: {accent}; font-weight: bold; }}
    #BetEditor #Fixture {{ font-size: 14px; font-weight: 600; }}
    #BetEditor QLineEdit, #BetEditor QComboBox, #BetEditor QDateEdit {{
        background: {field}; border: 1px solid {edge}; padding: 7px 10px; border-radius: 8px;
    }}
    #BetEditor QComboBox QLineEdit {{ border: none; padding: 0; }}
    #BetEditor QComboBox[noSuggestions="true"]::drop-down {{ width: 0; }}
    #BetEditor QComboBox[noSuggestions="true"]::down-arrow {{ image: none; }}
    #BetEditor QPushButton {{ padding: 7px 14px; border-radius: 8px; }}
    #BetEditor #QuietAction {{ background: transparent; border: 1px solid transparent; color: {muted}; }}
    #BetEditor #QuietAction:hover {{ border-color: {edge}; }}
    #BetEditor #PrimaryAction {{
        background: {accent}; color: {ink}; padding: 10px 24px; font-weight: bold; border: none;
    }}
    #BetEditor #PrimaryAction:hover {{ background: {hover}; }}
    #BetEditor QPushButton:checked {{ background: {accent}; color: {ink}; border-color: {accent}; }}
    #BetEditor QLineEdit:focus, #BetEditor QComboBox:focus, #BetEditor QDateEdit:focus,
    #BetEditor QPushButton:focus {{ border-color: {accent}; }}
    #BetEditor #Feedback {{ color: {error}; }}
    #BetEditor *[invalid="true"] {{ border: 1px solid {error}; }}
    """


def _workspace_style(dark):
    if dark:
        panel, edge, muted = "#29293d", "#424762", "#b6c1dc"
        accent, ink, hover, active = "#93baff", "#152037", "#363c54", "#364868"
        selected, selected_ink = "#414f70", "#ffffff"
    else:
        panel, edge, muted = "#f5f7fb", "#d4ddea", "#52617a"
        accent, ink, hover, active = "#1d4ed8", "#ffffff", "#e7edf7", "#dce8ff"
        selected, selected_ink = "#dce8ff", "#142f60"
    return f"""
    QMainWindow QWidget {{ font-size: 13px; }}
    #PageTitle {{ font-weight: 700; font-size: 23px; }}
    #EmptyTitle {{ font-size: 16px; font-weight: 600; padding: 8px; }}
    #Muted {{ color: {muted}; font-size: 12px; background: transparent; }}
    #Sidebar {{ background: {panel}; border-right: 1px solid {edge}; }}
    #Sidebar #Brand {{ background: transparent; font-weight: 700; font-size: 18px; padding-left: 6px; }}
    #Divider {{ background: {edge}; }}
    QCheckBox::indicator, #result_proposals::indicator {{ width: 15px; height: 15px; border-radius: 4px; border: 1px solid {muted}; }}
    QCheckBox::indicator:hover, #result_proposals::indicator:hover {{ border-color: {accent}; }}
    QCheckBox::indicator:checked, #result_proposals::indicator:checked {{
        background-color: #2351bc; border-color: #2351bc;
        image: url({resource_path("icons/tick.svg")});
    }}
    #Sidebar QPushButton {{
        text-align: left; padding: 6px 9px; font-size: 14px; border-radius: 8px;
        background: transparent; border: 1px solid transparent;
    }}
    #Sidebar QPushButton:hover {{ background: {hover}; border-color: {edge}; }}
    #Sidebar #NavItem:checked {{ background: {active}; color: {accent}; font-weight: 600; }}
    #Sidebar #NewBet, #BetBrowser QPushButton[primary="true"]:enabled {{
        background: {accent}; color: {ink}; font-weight: 600; border-color: {accent};
    }}
    #Sidebar #NewBet:hover, #BetBrowser QPushButton[primary="true"]:hover {{ border-color: {ink}; }}
    #Sidebar #NewBet:checked {{ border: 2px solid {ink}; }}
    QDialog #PrimaryAction:enabled {{
        background: {accent}; color: {ink}; font-weight: 600; border-color: {accent};
    }}
    QDialog #PrimaryAction:hover:enabled {{ border-color: {ink}; }}
    #Settings QTabBar::tab {{ padding: 9px 16px; }}
    #Settings QTabBar::tab:selected {{ color: {accent}; font-weight: 600; }}
    #Settings QScrollArea, #Settings QScrollArea > QWidget > QWidget {{ background: transparent; }}
    #Settings #DropArea {{ border: 1px dashed {muted}; border-radius: 8px; }}
    #Settings #DangerZone {{ background: {panel}; border: 1px solid #c75665; border-radius: 12px; }}
    #Settings #DangerZone QLabel {{ background: transparent; }}
    #Settings #Destructive:enabled {{ color: white; background: #b42339; font-weight: bold; }}
    #Settings #Destructive:hover:enabled {{ background: #941b2e; }}
    #Settings QComboBox QLineEdit {{ border: none; padding: 0; }}
    #Settings QPushButton:disabled {{ color: {muted}; background: transparent; border: 1px solid {edge}; }}
    #Sidebar QPushButton:disabled {{ color: {muted}; }}
    #Sidebar QPushButton:focus, QPushButton:focus, QComboBox:focus, QLineEdit:focus, QDateEdit:focus {{
        border-color: {accent};
    }}
    #Dashboard #StatCard {{ background: {panel}; border: 1px solid {edge}; border-radius: 12px; }}
    #Dashboard #StatLabel {{ color: {muted}; font-weight: 600; }}
    #Dashboard #StatValue {{ font-size: 22px; font-weight: 700; }}
    #Dashboard #ExtraValue {{ font-weight: 600; font-size: 14px; }}
    #Dashboard QTableWidget::item {{ padding: 4px 7px; }}
    #Dashboard QTableWidget::item:hover:!selected {{ background: {hover}; }}
    #Dashboard QDateEdit {{ padding: 7px; border: 1px solid {edge}; border-radius: 8px; }}
    #Dashboard QDateEdit:focus {{ border-color: {accent}; }}
    #OddsCard {{ background: {panel}; border: 1px solid {edge}; border-radius: 12px; }}
    #OddsCard QLabel {{ background: transparent; }}
    #PriceTitle {{ font-weight: 600; font-size: 15px; }}
    #OddsCard #EVValue {{ font-size: 21px; font-weight: 700; }}
    #OddsCard #Rate {{ font-size: 16px; font-weight: 600; }}
    #OddsCard #SampleNote {{ color: {muted}; font-size: 12px; }}
    #OddsCard QLineEdit {{ font-size: 15px; font-weight: 600; padding: 6px 9px; }}
    #PickTarget {{ padding: 6px 11px; border-radius: 7px; }}
    #OddsTable::item:hover {{ background: {hover}; }}
    #OddsEmpty {{ color: {muted}; background: {panel}; border-radius: 12px; padding: 16px; }}
    #OddsPanel {{ background: {panel}; border: 1px solid {edge}; border-radius: 12px; }}
    #OddsPanel QLabel, #StatCard QLabel {{ background: transparent; }}
    QTabBar::tab:!selected {{ color: {muted}; }}
    #BetBrowser QPushButton {{ padding: 7px 12px; border-radius: 8px; }}
    #BetBrowser QPushButton[group] {{ background: {panel}; border: 1px solid {edge}; padding: 9px 5px; }}
    #BetBrowser QPushButton[group]:hover {{ background: {hover}; border-color: {accent}; }}
    #BetBrowser QPushButton[group]:checked {{ background: {active}; color: {accent}; border-color: {accent}; font-weight: 600; }}
    #BetBrowser QDateEdit {{ border: 1px solid {edge}; border-radius: 7px; padding: 6px 8px; min-width: 108px; }}
    #BetBrowser QDateEdit:disabled {{ color: {muted}; background: {panel}; }}
    #BetBrowser QTableWidget::item {{ padding: 5px 7px; }}
    #BetBrowser QTableWidget::item:hover {{ background: {hover}; }}
    QTableWidget::item:selected, QTreeWidget::item:selected, #BetBrowser QTableWidget::item:selected {{
        color: {selected_ink}; background: {selected};
    }}
    #BetBrowser #RowAction {{ background: {active}; color: {accent}; padding: 1px; margin: 4px 6px; border: none; }}
    #BetBrowser #RowAction:hover, #BetBrowser #RowAction:focus {{ background: {accent}; color: {ink}; }}
    """


def apply_theme(app: QApplication, dark: bool):
    sheet = _LIGHT_SS
    if dark:
        sheet = _DARK_SS
    sheet += _workspace_style(dark) + _bet_editor_style(dark)
    if app.styleSheet() == sheet:
        return
    app.setPalette(_build_palette(dark))
    app.setStyleSheet(sheet)
    # Store colors for access in main app
    if dark:
        app.setProperty("comparedRow", QColor("#344563"))
        app.setProperty("sampleWarning", QColor("#f5c780"))
        app.setProperty("positiveColor", _POSITIVE)
        app.setProperty("negativeColor", _NEGATIVE)
        app.setProperty("neutralColor", _GRAY)
    else:
        app.setProperty("comparedRow", QColor("#e0edff"))
        app.setProperty("sampleWarning", QColor("#8b500a"))
        app.setProperty("positiveColor", _POSITIVE_LIGHT)
        app.setProperty("negativeColor", _NEGATIVE_LIGHT)
        app.setProperty("neutralColor", _GRAY_LIGHT)


__all__ = ["apply_theme"]
