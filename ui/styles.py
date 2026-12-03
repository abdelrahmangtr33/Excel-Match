"""Build the application stylesheet from the design tokens."""

from ui.theme import COLORS, FONT, MONO, RADIUS, TYPE

_TEMPLATE = """
QWidget { color: %(ink)s; font-family: %(font)s; font-size: %(t_body)spx; }
QWidget#appRoot { background: %(canvas)s; }
QLabel { background: transparent; border: none; }
QLabel#title { font-size: %(t_title)spx; font-weight: 700; }
QLabel#subtitle, QLabel#muted { color: %(muted)s; font-size: %(t_caption)spx; }
QLabel#sectionTitle { font-size: %(t_section)spx; font-weight: 700; }
QLabel#optionalSection { color: %(muted)s; font-size: %(t_body_small)spx; font-weight: 600; }
QLabel#brandMark { background: %(green)s; color: white; border-radius: 13px;
                    font-family: "Segoe UI Symbol"; font-size: 29px; }
QLabel#libraryState { color: %(green_dark)s; background: %(mint)s;
                     border-radius: %(r_inner)spx; padding: 5px %(r_inner)spx; font-size: %(t_caption)spx; }
QLabel#libraryState[state="bad"] { background: #FBECE9; color: #A33E39; }
QLabel#optional { color: %(muted)s; background: %(slate)s;
                 border-radius: %(r_control)spx; padding: 2px %(r_control)spx; font-size: %(t_hint)spx; }
QFrame#setupPanel, QFrame#resultsPanel { background: %(paper)s;
    border: 1px solid %(line)s; border-radius: %(r_card)spx; }
QScrollArea#setupScroll, QWidget#setupContent { background: %(paper)s; }
QFrame#dropZone { background: #F7FBF9; border: 1px solid #9CC9B7; border-radius: %(r_inner)spx; }
QFrame#dropZone[dragging="true"] { background: #DDF1E7; border: 2px solid %(green)s; }
QLabel#selectedFile { font-size: %(t_body_small)spx; font-weight: 600; }
QLabel#fileHint { color: %(muted)s; font-size: %(t_hint)spx; }
QLineEdit { background: %(paper)s; border: 1px solid %(line)s; border-radius: %(r_control)spx;
            padding: 7px 10px; min-height: 20px; selection-background-color: %(green)s; }
QLineEdit:hover { border-color: #A8C4BD; }
QLineEdit:focus { border: 1px solid %(green)s; background: #FAFDFB; }
QLineEdit:disabled { background: %(slate)s; color: %(muted)s; }
QLineEdit#path { font-size: %(t_hint)spx; color: %(muted)s; }
QPushButton { background: %(paper)s; border: 1px solid %(line)s; border-radius: %(r_control)spx;
              padding: 8px 14px; min-height: 20px; font-weight: 600; }
QPushButton:hover { background: %(mint)s; border-color: #A8C4BD; }
QPushButton:pressed { background: #DDEEE6; }
/* Qt mirrors button text alignment in RTL layouts. */
QPushButton#referenceToggle { text-align: left; padding: 4px 8px; color: %(muted)s; }
QPushButton#referenceToggle:checked { background: %(mint)s; }
QLabel#sourceStatus { color: %(green_dark)s; font-weight: 600; }
QTreeWidget#matchResults { background: %(paper)s; border: 1px solid %(line)s;
                          border-radius: %(r_control)spx; }
QTreeWidget#matchResults::item { height: 34px; border-bottom: 1px solid %(line)s; }
QTreeWidget#matchResults::item:selected { background: #E1F0EA; color: %(ink)s; }
QPushButton:focus { border: 2px solid %(green)s; padding: 7px 13px; }
QPushButton:disabled { color: #8D9D9F; background: %(slate)s; border-color: #E7EDEC; }
QPushButton#fillButton { background: %(green)s; color: white; border-color: %(green)s;
                        font-size: 15px; min-height: 26px; }
QPushButton#fillButton:hover { background: %(green_dark)s; }
QPushButton#fillButton:pressed { background: #0B5442; }
QPushButton#fillButton:focus { border: 2px solid #69C5A1; }
QPushButton#fillButton:disabled { background: #BDCEC7; color: #F8FBF9; border-color: #BDCEC7; }
QPushButton#browseButton, QPushButton#referenceBrowse { color: %(green_dark)s;
                        background: white; border-color: #C3DDD1; }
QPushButton#browseButton:hover, QPushButton#referenceBrowse:hover { background: %(mint)s; }
QPushButton#detailsButton { background: transparent; color: %(muted)s; border-color: %(line)s; }
QPushButton#detailsButton:hover { background: %(slate)s; color: %(ink)s; }
QPushButton#detailsButton:disabled { background: transparent; color: #8D9D9F; border-color: #E7EDEC; }
QLabel#trustNote { color: %(muted)s; font-size: %(t_hint)spx; }
QFrame#summary { background: %(slate)s; border-radius: %(r_inner)spx; border: none; }
QLabel[metric="true"] { font-family: %(font)s; font-size: 26px; font-weight: 600; }
QLabel[metric="true"][tier="HIGH"] { color: #14735B; }
QLabel[metric="true"][tier="MEDIUM"] { color: #8A590A; }
QLabel[metric="true"][tier="AMBIGUOUS"] { color: #A33E39; }
QLabel[metric="true"][tier="NO_MATCH"] { color: #566B77; }
QLabel#metricCaption { font-size: %(t_caption)spx; color: %(muted)s; }
QLabel#reviewGain { color: #15623F; background: #DCF7E5; border-radius: 6px;
                    padding: 2px 5px; font-size: %(t_caption)spx; font-weight: 700; }
QLabel#resultCount { color: %(muted)s; font-size: %(t_caption)spx; }
QLabel#emptyState { font-size: 20px; font-weight: 600; }
QLabel#emptyState[busy="true"] { font-size: 17px; }
QLabel#emptyHint { color: %(muted)s; font-size: %(t_body_small)spx; }
QLabel#errorDetail { color: %(muted)s; font-family: %(mono)s; font-size: 10px; }
QLabel#outputPath { color: %(muted)s; font-family: %(mono)s; font-size: %(t_hint)spx;
                   background: %(slate)s; border-radius: %(r_control)spx; padding: 6px 10px; }
QLabel#status { border-radius: 9px; background: %(slate)s; color: %(muted)s;
                padding: 9px %(r_inner)spx; font-size: %(t_caption)spx; }
QLabel#status[state="ok"] { background: %(mint)s; color: %(green_dark)s; }
QLabel#status[state="bad"] { background: #FBECE9; color: #A33E39; }
QLabel#status[state="busy"] { background: #EDF4F8; color: #365D72; }
QProgressBar { border: none; background: #DDEAE4; border-radius: 3px; max-height: 6px; }
QProgressBar::chunk { background: %(green)s; border-radius: 3px; }
QTextEdit { background: #FAFCFB; border: 1px solid %(line)s; border-radius: 9px;
            padding: %(r_inner)spx; font-family: %(font)s; font-size: %(t_body_small)spx; }
QScrollBar:vertical { background: %(slate)s; width: 10px; margin: 0; }
QScrollBar::handle:vertical { background: #C5D4D1; border-radius: 5px; min-height: 28px; }
QScrollBar::handle:vertical:hover { background: #9DB7AE; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
QScrollBar:horizontal { background: %(slate)s; height: 10px; margin: 0; }
QScrollBar::handle:horizontal { background: #C5D4D1; border-radius: 5px; min-width: 28px; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background: transparent; }
QLabel#footer, QLabel#chipKey { color: %(muted)s; font-size: %(t_hint)spx; }
QLabel#chipValue { font-size: %(t_caption)spx; font-weight: 700; }
QLabel#creatorCredit { color: #80560D; font-family: "Segoe UI Variable Text", "Segoe UI";
                       font-size: 10px; font-weight: 600; }
QFrame#libraryDetails { background: %(paper)s; border: 1px solid #C8DCD7; border-radius: 7px; }
QLabel#libraryDetailsTitle { color: #175343; font-size: 12px; font-weight: 600; }
QLabel#libraryDetailsSource { color: #496466; font-size: 11px; }
QToolTip { background: %(ink)s; color: white; border: none; padding: 6px; }
"""


def build_stylesheet():
    params = dict(COLORS, font=FONT, mono=MONO)
    params.update({f"t_{name}": size for name, size in TYPE.items()})
    params.update({f"r_{name}": size for name, size in RADIUS.items()})
    return _TEMPLATE % params
