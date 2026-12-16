import sys
import os
import json
import struct
import shutil
import zipfile
import ctypes
import traceback
from ctypes import wintypes

from PySide6.QtCore import (Qt, QDir, QUrl, QSettings, QModelIndex, QEvent, 
                            Signal, QMimeData, QPoint, QByteArray, QFileInfo, QTimer)
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QSplitter, QTreeView, QFileSystemModel, 
                             QLineEdit, QPushButton, QComboBox, QToolBar, 
                             QFileIconProvider, QHeaderView, QAbstractItemView,
                             QMenu, QMessageBox, QStyledItemDelegate,
                             QListWidget, QListWidgetItem, QLabel, QSizePolicy,
                             QDialog, QFormLayout, QFontDialog, QColorDialog, QFileDialog,
                             QScrollArea, QGridLayout, QInputDialog)
from PySide6.QtGui import QIcon, QKeySequence, QAction, QCursor, QDrag, QColor, QFont

# ----------------------------------------------------------------------
# Win32 Shell API 직접 호출 구조체 및 함수 정의
# ----------------------------------------------------------------------
import win32gui
import win32con
import win32api
import pythoncom
from win32com.shell import shell, shellcon


# ----------------------------------------------------------------------
# 1. 다국어 딕셔너리 (KO, EN, JA)
# ----------------------------------------------------------------------
TRANSLATIONS = {
    'KO': {
        'toggle_tree': '폴더 트리 숨기기/보이기',
        'layout_1': '1개 창',
        'layout_2h': '2분할 (가로)',
        'layout_2v': '2분할 (세로)',
        'layout_3v': '3분할 (세로)',
        'layout_3h': '3분할 (가로)',
        'layout_4': '4분할 (격자)',
        'back': '뒤로 (Alt+←)',
        'forward': '앞으로 (Alt+→)',
        'up': '상위 폴더 (Backspace)',
        'favorites': '즐겨찾기',
        'fav_open': '열기',
        'fav_remove': '즐겨찾기 해제',
        'fav_missing': '폴더를 찾을 수 없습니다:',
        'sort_by': '정렬 기준',
        'sort_name': '이름',
        'sort_date': '수정한 날짜',
        'sort_type': '종류',
        'sort_size': '크기',
        'sort_asc': '오름차순',
        'sort_desc': '내림차순',
        'refresh': '새로 고침 (F5)',
        'new_menu': '새로 만들기',
        'new_folder': '폴더',
        'new_txt': '텍스트 문서 (.txt)',
        'new_xlsx': 'Microsoft Excel 워크시트 (.xlsx)',
        'new_docx': 'Microsoft Word 문서 (.docx)',
        'new_pptx': 'Microsoft PowerPoint 프레젠테이션 (.pptx)',
        'new_py': 'Python 스크립트 (.py)',
        'new_md': 'Markdown 문서 (.md)',
        'new_json': 'JSON 파일 (.json)',
        'default_folder_name': '새 폴더',
        'default_txt_name': '새 텍스트 문서.txt',
        'default_xlsx_name': '새 Microsoft Excel 워크시트.xlsx',
        'default_docx_name': '새 Microsoft Word 문서.docx',
        'default_pptx_name': '새 Microsoft PowerPoint 프레젠테이션.pptx',
        'default_py_name': '새 Python 스크립트.py',
        'default_md_name': '새 Markdown 문서.md',
        'default_json_name': '새 JSON 파일.json',
        'settings': '설정',
        'settings_title': '환경 설정',
        'theme_select': '테마 선택:',
        'custom_theme': '커스텀 테마:',
        'create_custom_theme': '모든 색상 조정 / 테마 만들기...',
        'edit_custom_theme': '현재 테마 색상 편집...',
        'delete_custom_theme': '선택 테마 삭제',
        'export_theme': '테마 내보내기 (.json)',
        'import_theme': '테마 불러오기 (.json)',
        'font_setting': '글꼴 설정:',
        'change_font': '폰트 변경...',
        'reset_setting': '초기화:',
        'reset_all': '모든 설정 초기화',
        'backup_setting': '전체 설정 백업:',
        'export_setting': '설정 내보내기 (Export)',
        'import_setting': '설정 불러오기 (Import)',
        'language_setting': '언어 선택:',
        'apply_ok': '적용 및 확인',
        'cancel': '취소',
        'theme_editor_title': '커스텀 테마 색상 편집기',
        'theme_name_label': '테마 이름:',
        'theme_preview': '실시간 미리보기 적용',
        'theme_save': '테마 저장',
        'msg_success': '성공',
        'msg_error': '오류',
        'msg_theme_saved': '테마가 저장되었습니다.',
        'msg_theme_name_req': '테마 이름을 입력하세요.',
        'msg_builtin_no_del': '기본 내장 테마는 삭제할 수 없습니다.',
        'msg_reset_confirm': '모든 설정과 창 크기, 커스텀 테마가 초기화됩니다. 계속하시겠습니까?',
        'msg_reset_done': '설정이 초기화되었습니다.',
        'msg_export_ok': '성공적으로 내보냈습니다.',
        'msg_import_ok': '성공적으로 불러왔습니다.',
        'status_items': '항목 {total}개',
        'status_selected': ' | {count}개 선택됨 ({size})',
        'c_bg': '기본 창 배경',
        'c_fg': '기본 글자색',
        'c_tree_bg': '폴더 트리 배경',
        'c_tree_hover': '폴더 트리 호버',
        'c_tree_sel': '폴더 트리 선택 배경',
        'c_tree_sel_fg': '폴더 트리 선택 글자',
        'c_list_bg': '파일 목록 배경',
        'c_list_hover': '파일 목록 호버',
        'c_list_sel': '파일 목록 선택 배경',
        'c_list_sel_fg': '파일 목록 선택 글자',
        'c_menu_bg': '메뉴 배경',
        'c_menu_sel': '메뉴 선택 배경',
        'c_header_bg': '컬럼 헤더 배경',
        'c_header_fg': '컬럼 헤더 글자',
        'c_input_bg': '주소창/입력창 배경',
        'c_input_fg': '주소창/입력창 글자',
        'c_btn_bg': '버튼 배경',
        'c_btn_hover': '버튼 호버',
        'c_toolbar_bg': '상단 툴바 배경',
        'c_splitter': '분할선 색상',
        'c_border': '테두리 색상',
    },
    'EN': {
        'toggle_tree': 'Toggle Tree Panel',
        'layout_1': 'Single',
        'layout_2h': '2 Split (Horizontal)',
        'layout_2v': '2 Split (Vertical)',
        'layout_3v': '3 Split (Vertical)',
        'layout_3h': '3 Split (Horizontal)',
        'layout_4': '4 Split (Grid)',
        'back': 'Back (Alt+Left)',
        'forward': 'Forward (Alt+Right)',
        'up': 'Up Folder (Backspace)',
        'favorites': 'Favorites',
        'fav_open': 'Open',
        'fav_remove': 'Remove from favorites',
        'fav_missing': 'Folder not found:',
        'sort_by': 'Sort by',
        'sort_name': 'Name',
        'sort_date': 'Date modified',
        'sort_type': 'Type',
        'sort_size': 'Size',
        'sort_asc': 'Ascending',
        'sort_desc': 'Descending',
        'refresh': 'Refresh (F5)',
        'new_menu': 'New',
        'new_folder': 'Folder',
        'new_txt': 'Text Document (.txt)',
        'new_xlsx': 'Microsoft Excel Worksheet (.xlsx)',
        'new_docx': 'Microsoft Word Document (.docx)',
        'new_pptx': 'Microsoft PowerPoint Presentation (.pptx)',
        'new_py': 'Python Script (.py)',
        'new_md': 'Markdown Document (.md)',
        'new_json': 'JSON File (.json)',
        'default_folder_name': 'New Folder',
        'default_txt_name': 'New Text Document.txt',
        'default_xlsx_name': 'New Microsoft Excel Worksheet.xlsx',
        'default_docx_name': 'New Microsoft Word Document.docx',
        'default_pptx_name': 'New Microsoft PowerPoint Presentation.pptx',
        'default_py_name': 'New Python Script.py',
        'default_md_name': 'New Markdown Document.md',
        'default_json_name': 'New JSON File.json',
        'settings': 'Settings',
        'settings_title': 'Preferences',
        'theme_select': 'Select Theme:',
        'custom_theme': 'Custom Theme:',
        'create_custom_theme': 'Customize All Colors / New Theme...',
        'edit_custom_theme': 'Edit Current Theme Colors...',
        'delete_custom_theme': 'Delete Selected Theme',
        'export_theme': 'Export Theme (.json)',
        'import_theme': 'Import Theme (.json)',
        'font_setting': 'Font Setting:',
        'change_font': 'Change Font...',
        'reset_setting': 'Reset:',
        'reset_all': 'Reset All Settings',
        'backup_setting': 'Full Backup:',
        'export_setting': 'Export Settings',
        'import_setting': 'Import Settings',
        'language_setting': 'Language:',
        'apply_ok': 'Apply & OK',
        'cancel': 'Cancel',
        'theme_editor_title': 'Custom Theme Color Editor',
        'theme_name_label': 'Theme Name:',
        'theme_preview': 'Live Preview',
        'theme_save': 'Save Theme',
        'msg_success': 'Success',
        'msg_error': 'Error',
        'msg_theme_saved': 'Theme has been saved.',
        'msg_theme_name_req': 'Please enter a theme name.',
        'msg_builtin_no_del': 'Built-in themes cannot be deleted.',
        'msg_reset_confirm': 'All settings, window layout, and custom themes will be reset. Continue?',
        'msg_reset_done': 'Settings have been reset.',
        'msg_export_ok': 'Exported successfully.',
        'msg_import_ok': 'Imported successfully.',
        'status_items': '{total} items',
        'status_selected': ' | {count} selected ({size})',
        'c_bg': 'Main Background',
        'c_fg': 'Main Foreground Text',
        'c_tree_bg': 'Tree Background',
        'c_tree_hover': 'Tree Hover',
        'c_tree_sel': 'Tree Selection Bg',
        'c_tree_sel_fg': 'Tree Selection Text',
        'c_list_bg': 'File List Background',
        'c_list_hover': 'File List Hover',
        'c_list_sel': 'File List Selection Bg',
        'c_list_sel_fg': 'File List Selection Text',
        'c_menu_bg': 'Menu Background',
        'c_menu_sel': 'Menu Selection Bg',
        'c_header_bg': 'Header Background',
        'c_header_fg': 'Header Text',
        'c_input_bg': 'Input / Path Background',
        'c_input_fg': 'Input / Path Text',
        'c_btn_bg': 'Button Background',
        'c_btn_hover': 'Button Hover',
        'c_toolbar_bg': 'Toolbar Background',
        'c_splitter': 'Splitter Handle',
        'c_border': 'Border Color',
    },
    'JA': {
        'toggle_tree': 'ツリーパネルの切り替え',
        'layout_1': '1画面',
        'layout_2h': '2分割 (横)',
        'layout_2v': '2分割 (縦)',
        'layout_3v': '3分割 (縦)',
        'layout_3h': '3分割 (横)',
        'layout_4': '4分割 (グリッド)',
        'back': '戻る (Alt+←)',
        'forward': '進む (Alt+→)',
        'up': '上のフォルダへ (Backspace)',
        'favorites': 'お気に入り',
        'fav_open': '開く',
        'fav_remove': 'お気に入りから解除',
        'fav_missing': 'フォルダーが見つかりません:',
        'sort_by': '並べ替え',
        'sort_name': '名前',
        'sort_date': '更新日時',
        'sort_type': '種類',
        'sort_size': 'サイズ',
        'sort_asc': '昇順',
        'sort_desc': '降順',
        'refresh': '最新の情報に更新 (F5)',
        'new_menu': '新規作成',
        'new_folder': 'フォルダー',
        'new_txt': 'テキスト ドキュメント (.txt)',
        'new_xlsx': 'Microsoft Excel ワークシート (.xlsx)',
        'new_docx': 'Microsoft Word 文書 (.docx)',
        'new_pptx': 'Microsoft PowerPoint プレゼンテーション (.pptx)',
        'new_py': 'Python スクリプト (.py)',
        'new_md': 'Markdown ドキュメント (.md)',
        'new_json': 'JSON ファイル (.json)',
        'default_folder_name': '新しいフォルダー',
        'default_txt_name': '新しいテキスト ドキュメント.txt',
        'default_xlsx_name': '新しい Microsoft Excel ワークシート.xlsx',
        'default_docx_name': '新しい Microsoft Word 文書.docx',
        'default_pptx_name': '新しい Microsoft PowerPoint プレゼンテーション.pptx',
        'default_py_name': '新しい Python スクリプト.py',
        'default_md_name': '新しい Markdown ドキュメント.md',
        'default_json_name': '新しい JSON ファイル.json',
        'settings': '設定',
        'settings_title': '環境設定',
        'theme_select': 'テーマ選択:',
        'custom_theme': 'カスタムテーマ:',
        'create_custom_theme': '全配色カスタマイズ / 新規作成...',
        'edit_custom_theme': '現在のテーマ色を編集...',
        'delete_custom_theme': '選択テーマを削除',
        'export_theme': 'テーマをエクスポート (.json)',
        'import_theme': 'テーマをインポート (.json)',
        'font_setting': 'フォント設定:',
        'change_font': 'フォント変更...',
        'reset_setting': '初期化:',
        'reset_all': 'すべての設定をリセット',
        'backup_setting': '全体バックアップ:',
        'export_setting': '設定のエクスポート',
        'import_setting': '設定のインポート',
        'language_setting': '言語選択:',
        'apply_ok': '適用して保存',
        'cancel': 'キャンセル',
        'theme_editor_title': 'カスタムテーマカラーエディター',
        'theme_name_label': 'テーマ名:',
        'theme_preview': 'リアルタイムプレビュー',
        'theme_save': 'テーマを保存',
        'msg_success': '成功',
        'msg_error': 'エラー',
        'msg_theme_saved': 'テーマが保存されました。',
        'msg_theme_name_req': 'テーマ名を入力してください。',
        'msg_builtin_no_del': '標準テーマは削除できません。',
        'msg_reset_confirm': 'すべての設定、ウィンドウサイズ、カスタムテーマが初期化されます。続行しますか？',
        'msg_reset_done': '設定が初期化されました。',
        'msg_export_ok': 'エクスポートが完了しました。',
        'msg_import_ok': 'インポートが完了しました。',
        'status_items': '{total} 個の項目',
        'status_selected': ' | {count} 個選択中 ({size})',
        'c_bg': 'ウィンドウ背景色',
        'c_fg': '基本文字色',
        'c_tree_bg': 'ツリー背景色',
        'c_tree_hover': 'ツリーホバー色',
        'c_tree_sel': 'ツリー選択背景色',
        'c_tree_sel_fg': 'ツリー選択文字色',
        'c_list_bg': 'ファイル一覧背景色',
        'c_list_hover': 'ファイル一覧ホバー色',
        'c_list_sel': 'ファイル一覧選択背景色',
        'c_list_sel_fg': 'ファイル一覧選択文字色',
        'c_menu_bg': 'メニュー背景色',
        'c_menu_sel': 'メニュー選択背景色',
        'c_header_bg': 'ヘッダー背景色',
        'c_header_fg': 'ヘッダー文字色',
        'c_input_bg': 'アドレスバー背景色',
        'c_input_fg': 'アドレスバー文字色',
        'c_btn_bg': 'ボタン背景色',
        'c_btn_hover': 'ボタンホバー色',
        'c_toolbar_bg': 'ツールバー背景色',
        'c_splitter': '分割線色',
        'c_border': '境界線色',
    }
}

CURRENT_LANG = 'KO'

def tr(key):
    return TRANSLATIONS.get(CURRENT_LANG, TRANSLATIONS['KO']).get(key, key)


# ----------------------------------------------------------------------
# 테마 정의 딕셔너리
# ----------------------------------------------------------------------
BUILTIN_THEMES = {
    "기본 (Dark Gray)": {
        "bg": "#1e1e1e", "fg": "#dcdcdc",
        "tree_bg": "#252526", "tree_hover": "#2a2d2e", "tree_sel": "#094771", "tree_sel_fg": "#ffffff",
        "list_bg": "#252526", "list_hover": "#2a2d2e", "list_sel": "#094771", "list_sel_fg": "#ffffff",
        "menu_bg": "#2d2d30", "menu_sel": "#094771", "header_bg": "#333337", "header_fg": "#f1f1f1",
        "input_bg": "#333337", "input_fg": "#ffffff", "btn_bg": "#333337", "btn_hover": "#434346",
        "splitter": "#333337", "toolbar_bg": "#2d2d30", "border": "#3e3e42"
    },
    "light": {
        "bg": "#f5f5f5", "fg": "#333333",
        "tree_bg": "#ffffff", "tree_hover": "#f0f0f0", "tree_sel": "#0078d7", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#f0f0f0", "list_sel": "#0078d7", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#0078d7", "header_bg": "#e1e1e1", "header_fg": "#333333",
        "input_bg": "#ffffff", "input_fg": "#000000", "btn_bg": "#e1e1e1", "btn_hover": "#d1d1d1",
        "splitter": "#cccccc", "toolbar_bg": "#f0f0f0", "border": "#dcdcdc"
    },
    "Latte": {
        "bg": "#eff1f5", "fg": "#4c4f69",
        "tree_bg": "#e6e9ef", "tree_hover": "#ccd0da", "tree_sel": "#1e66f5", "tree_sel_fg": "#eff1f5",
        "list_bg": "#e6e9ef", "list_hover": "#ccd0da", "list_sel": "#1e66f5", "list_sel_fg": "#eff1f5",
        "menu_bg": "#eff1f5", "menu_sel": "#1e66f5", "header_bg": "#ccd0da", "header_fg": "#4c4f69",
        "input_bg": "#ffffff", "input_fg": "#4c4f69", "btn_bg": "#ccd0da", "btn_hover": "#bcc0cc",
        "splitter": "#bcc0cc", "toolbar_bg": "#e6e9ef", "border": "#bcc0cc"
    },
    "Tokyo Night": {
        "bg": "#1a1b26", "fg": "#c0caf5",
        "tree_bg": "#24283b", "tree_hover": "#2f3549", "tree_sel": "#3d59a1", "tree_sel_fg": "#c0caf5",
        "list_bg": "#24283b", "list_hover": "#2f3549", "list_sel": "#3d59a1", "list_sel_fg": "#c0caf5",
        "menu_bg": "#1f2335", "menu_sel": "#3d59a1", "header_bg": "#1f2335", "header_fg": "#7aa2f7",
        "input_bg": "#24283b", "input_fg": "#c0caf5", "btn_bg": "#24283b", "btn_hover": "#414868",
        "splitter": "#414868", "toolbar_bg": "#1f2335", "border": "#414868"
    },
    "Frappé": {
        "bg": "#303446", "fg": "#c6d0f5",
        "tree_bg": "#292c3c", "tree_hover": "#414559", "tree_sel": "#8caaee", "tree_sel_fg": "#303446",
        "list_bg": "#292c3c", "list_hover": "#414559", "list_sel": "#8caaee", "list_sel_fg": "#303446",
        "menu_bg": "#303446", "menu_sel": "#8caaee", "header_bg": "#414559", "header_fg": "#c6d0f5",
        "input_bg": "#292c3c", "input_fg": "#c6d0f5", "btn_bg": "#414559", "btn_hover": "#51576d",
        "splitter": "#51576d", "toolbar_bg": "#292c3c", "border": "#51576d"
    },
    "Macchiato": {
        "bg": "#24273a", "fg": "#cad3f5",
        "tree_bg": "#1e2030", "tree_hover": "#363a4f", "tree_sel": "#8aadf4", "tree_sel_fg": "#24273a",
        "list_bg": "#1e2030", "list_hover": "#363a4f", "list_sel": "#8aadf4", "list_sel_fg": "#24273a",
        "menu_bg": "#24273a", "menu_sel": "#8aadf4", "header_bg": "#363a4f", "header_fg": "#cad3f5",
        "input_bg": "#1e2030", "input_fg": "#cad3f5", "btn_bg": "#363a4f", "btn_hover": "#494d64",
        "splitter": "#494d64", "toolbar_bg": "#1e2030", "border": "#494d64"
    },
    "pastel mint": {
        "bg": "#eafaf1", "fg": "#2c3e50",
        "tree_bg": "#ffffff", "tree_hover": "#d4efdf", "tree_sel": "#52be80", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#d4efdf", "list_sel": "#52be80", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#52be80", "header_bg": "#abebc6", "header_fg": "#196f3d",
        "input_bg": "#ffffff", "input_fg": "#2c3e50", "btn_bg": "#abebc6", "btn_hover": "#82e0aa",
        "splitter": "#abebc6", "toolbar_bg": "#d4efdf", "border": "#abebc6"
    },
    "pastel pink": {
        "bg": "#fdf2f4", "fg": "#5a3d40",
        "tree_bg": "#ffffff", "tree_hover": "#fce8eb", "tree_sel": "#e5989b", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#fce8eb", "list_sel": "#e5989b", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#e5989b", "header_bg": "#f8b195", "header_fg": "#5a3d40",
        "input_bg": "#ffffff", "input_fg": "#5a3d40", "btn_bg": "#f8b195", "btn_hover": "#f69370",
        "splitter": "#f8b195", "toolbar_bg": "#fce8eb", "border": "#f8b195"
    },
    "retro": {
        "bg": "#2b2b2b", "fg": "#ffb000",
        "tree_bg": "#1a1a1a", "tree_hover": "#333333", "tree_sel": "#ffb000", "tree_sel_fg": "#1a1a1a",
        "list_bg": "#1a1a1a", "list_hover": "#333333", "list_sel": "#ffb000", "list_sel_fg": "#1a1a1a",
        "menu_bg": "#2b2b2b", "menu_sel": "#ffb000", "header_bg": "#333333", "header_fg": "#ffb000",
        "input_bg": "#1a1a1a", "input_fg": "#ffb000", "btn_bg": "#333333", "btn_hover": "#444444",
        "splitter": "#444444", "toolbar_bg": "#1a1a1a", "border": "#ffb000"
    },
    "cyberpunk": {
        "bg": "#0d0221", "fg": "#00f0ff",
        "tree_bg": "#190b28", "tree_hover": "#2d1244", "tree_sel": "#ff007f", "tree_sel_fg": "#ffffff",
        "list_bg": "#190b28", "list_hover": "#2d1244", "list_sel": "#ff007f", "list_sel_fg": "#ffffff",
        "menu_bg": "#190b28", "menu_sel": "#ff007f", "header_bg": "#2d1244", "header_fg": "#00f0ff",
        "input_bg": "#190b28", "input_fg": "#00f0ff", "btn_bg": "#ff007f", "btn_hover": "#d9006b",
        "splitter": "#ff007f", "toolbar_bg": "#190b28", "border": "#00f0ff"
    },
    "classic windows": {
        "bg": "#c0c0c0", "fg": "#000000",
        "tree_bg": "#ffffff", "tree_hover": "#e0e0e0", "tree_sel": "#000080", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#e0e0e0", "list_sel": "#000080", "list_sel_fg": "#ffffff",
        "menu_bg": "#c0c0c0", "menu_sel": "#000080", "header_bg": "#c0c0c0", "header_fg": "#000000",
        "input_bg": "#ffffff", "input_fg": "#000000", "btn_bg": "#c0c0c0", "btn_hover": "#d4d0c8",
        "splitter": "#808080", "toolbar_bg": "#c0c0c0", "border": "#808080"
    },
    "Sage green": {
        "bg": "#f4f6f4", "fg": "#3a4d39",
        "tree_bg": "#ffffff", "tree_hover": "#eef2ee", "tree_sel": "#739072", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#eef2ee", "list_sel": "#739072", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#739072", "header_bg": "#b4c3b3", "header_fg": "#3a4d39",
        "input_bg": "#ffffff", "input_fg": "#3a4d39", "btn_bg": "#b4c3b3", "btn_hover": "#a3b4a2",
        "splitter": "#b4c3b3", "toolbar_bg": "#eef2ee", "border": "#b4c3b3"
    },
    "Dark academia": {
        "bg": "#221f1e", "fg": "#d4c5b9",
        "tree_bg": "#2c2826", "tree_hover": "#3d3734", "tree_sel": "#5c4033", "tree_sel_fg": "#d4c5b9",
        "list_bg": "#2c2826", "list_hover": "#3d3734", "list_sel": "#5c4033", "list_sel_fg": "#d4c5b9",
        "menu_bg": "#221f1e", "menu_sel": "#5c4033", "header_bg": "#3d3734", "header_fg": "#d4c5b9",
        "input_bg": "#2c2826", "input_fg": "#d4c5b9", "btn_bg": "#3d3734", "btn_hover": "#4e4642",
        "splitter": "#4e4642", "toolbar_bg": "#2c2826", "border": "#5c4033"
    },
    "Japanese Cherry Blossom": {
        "bg": "#fff0f3", "fg": "#5c3a42",
        "tree_bg": "#ffffff", "tree_hover": "#ffccd5", "tree_sel": "#ff758f", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#ffccd5", "list_sel": "#ff758f", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#ff758f", "header_bg": "#ffb3c1", "header_fg": "#5c3a42",
        "input_bg": "#ffffff", "input_fg": "#5c3a42", "btn_bg": "#ffb3c1", "btn_hover": "#ff8fa3",
        "splitter": "#ffb3c1", "toolbar_bg": "#ffccd5", "border": "#ffb3c1"
    },
    "Nordic Forest": {
        "bg": "#2e3440", "fg": "#eceff4",
        "tree_bg": "#3b4252", "tree_hover": "#434c5e", "tree_sel": "#88c0d0", "tree_sel_fg": "#2e3440",
        "list_bg": "#3b4252", "list_hover": "#434c5e", "list_sel": "#88c0d0", "list_sel_fg": "#2e3440",
        "menu_bg": "#2e3440", "menu_sel": "#88c0d0", "header_bg": "#4c566a", "header_fg": "#eceff4",
        "input_bg": "#3b4252", "input_fg": "#eceff4", "btn_bg": "#4c566a", "btn_hover": "#5e687d",
        "splitter": "#4c566a", "toolbar_bg": "#3b4252", "border": "#4c566a"
    },
    "Mountain Lake": {
        "bg": "#263238", "fg": "#cfd8dc",
        "tree_bg": "#37474f", "tree_hover": "#455a64", "tree_sel": "#00acc1", "tree_sel_fg": "#ffffff",
        "list_bg": "#37474f", "list_hover": "#455a64", "list_sel": "#00acc1", "list_sel_fg": "#ffffff",
        "menu_bg": "#263238", "menu_sel": "#00acc1", "header_bg": "#455a64", "header_fg": "#cfd8dc",
        "input_bg": "#37474f", "input_fg": "#cfd8dc", "btn_bg": "#455a64", "btn_hover": "#546e7a",
        "splitter": "#546e7a", "toolbar_bg": "#37474f", "border": "#455a64"
    },
    "Ocean": {
        "bg": "#001e2b", "fg": "#8892b0",
        "tree_bg": "#0a2537", "tree_hover": "#113248", "tree_sel": "#00b4d8", "tree_sel_fg": "#ffffff",
        "list_bg": "#0a2537", "list_hover": "#113248", "list_sel": "#00b4d8", "list_sel_fg": "#ffffff",
        "menu_bg": "#001e2b", "menu_sel": "#00b4d8", "header_bg": "#113248", "header_fg": "#ffffff",
        "input_bg": "#0a2537", "input_fg": "#ffffff", "btn_bg": "#113248", "btn_hover": "#1b4965",
        "splitter": "#1b4965", "toolbar_bg": "#0a2537", "border": "#1b4965"
    },
    "Blue sky": {
        "bg": "#f0f8ff", "fg": "#104e8b",
        "tree_bg": "#ffffff", "tree_hover": "#e0f0ff", "tree_sel": "#1e90ff", "tree_sel_fg": "#ffffff",
        "list_bg": "#ffffff", "list_hover": "#e0f0ff", "list_sel": "#1e90ff", "list_sel_fg": "#ffffff",
        "menu_bg": "#ffffff", "menu_sel": "#1e90ff", "header_bg": "#bfefff", "header_fg": "#104e8b",
        "input_bg": "#ffffff", "input_fg": "#104e8b", "btn_bg": "#bfefff", "btn_hover": "#9ac0cd",
        "splitter": "#bfefff", "toolbar_bg": "#e0f0ff", "border": "#bfefff"
    },
    "Deep blue": {
        "bg": "#03045e", "fg": "#caf0f8",
        "tree_bg": "#023e8a", "tree_hover": "#0077b6", "tree_sel": "#00b4d8", "tree_sel_fg": "#ffffff",
        "list_bg": "#023e8a", "list_hover": "#0077b6", "list_sel": "#00b4d8", "list_sel_fg": "#ffffff",
        "menu_bg": "#03045e", "menu_sel": "#00b4d8", "header_bg": "#0077b6", "header_fg": "#caf0f8",
        "input_bg": "#023e8a", "input_fg": "#caf0f8", "btn_bg": "#0077b6", "btn_hover": "#0096c7",
        "splitter": "#0077b6", "toolbar_bg": "#023e8a", "border": "#0096c7"
    },
    "discord": {
        "bg": "#313338", "fg": "#dbdee1",
        "tree_bg": "#2b2d31", "tree_hover": "#35373c", "tree_sel": "#404249", "tree_sel_fg": "#ffffff",
        "list_bg": "#2b2d31", "list_hover": "#35373c", "list_sel": "#404249", "list_sel_fg": "#ffffff",
        "menu_bg": "#111214", "menu_sel": "#5865f2", "header_bg": "#2b2d31", "header_fg": "#949ba4",
        "input_bg": "#1e1f22", "input_fg": "#dbdee1", "btn_bg": "#5865f2", "btn_hover": "#4752c4",
        "splitter": "#1f2023", "toolbar_bg": "#2b2d31", "border": "#1f2023"
    },
    "Pokémon": {
        "bg": "#ffcc00", "fg": "#1a1a1a",
        "tree_bg": "#ffffff", "tree_hover": "#fff0b3", "tree_sel": "#3b4cca", "tree_sel_fg": "#ffcc00",
        "list_bg": "#ffffff", "list_hover": "#fff0b3", "list_sel": "#3b4cca", "list_sel_fg": "#ffcc00",
        "menu_bg": "#ffcc00", "menu_sel": "#3b4cca", "header_bg": "#ffde59", "header_fg": "#1a1a1a",
        "input_bg": "#ffffff", "input_fg": "#1a1a1a", "btn_bg": "#ff0000", "btn_hover": "#cc0000",
        "splitter": "#3b4cca", "toolbar_bg": "#ffde59", "border": "#3b4cca"
    },
    "ark": {
        "bg": "#121212", "fg": "#e0e0e0",
        "tree_bg": "#1e1e1e", "tree_hover": "#2c2c2c", "tree_sel": "#bb86fc", "tree_sel_fg": "#121212",
        "list_bg": "#1e1e1e", "list_hover": "#2c2c2c", "list_sel": "#bb86fc", "list_sel_fg": "#121212",
        "menu_bg": "#1e1e1e", "menu_sel": "#bb86fc", "header_bg": "#2c2c2c", "header_fg": "#bb86fc",
        "input_bg": "#2c2c2c", "input_fg": "#e0e0e0", "btn_bg": "#2c2c2c", "btn_hover": "#3c3c3c",
        "splitter": "#2c2c2c", "toolbar_bg": "#1e1e1e", "border": "#3c3c3c"
    },
    "Atom one dark": {
        "bg": "#21252b", "fg": "#abb2bf",
        "tree_bg": "#282c34", "tree_hover": "#2c313a", "tree_sel": "#3e4451", "tree_sel_fg": "#ffffff",
        "list_bg": "#282c34", "list_hover": "#2c313a", "list_sel": "#3e4451", "list_sel_fg": "#ffffff",
        "menu_bg": "#21252b", "menu_sel": "#3e4451", "header_bg": "#21252b", "header_fg": "#abb2bf",
        "input_bg": "#1b1d23", "input_fg": "#abb2bf", "btn_bg": "#282c34", "btn_hover": "#3e4451",
        "splitter": "#1b1d23", "toolbar_bg": "#21252b", "border": "#1b1d23"
    },
    "black mint": {
        "bg": "#121212", "fg": "#a3e4d7",
        "tree_bg": "#1a1a1a", "tree_hover": "#262626", "tree_sel": "#1abc9c", "tree_sel_fg": "#121212",
        "list_bg": "#1a1a1a", "list_hover": "#262626", "list_sel": "#1abc9c", "list_sel_fg": "#121212",
        "menu_bg": "#1a1a1a", "menu_sel": "#1abc9c", "header_bg": "#262626", "header_fg": "#1abc9c",
        "input_bg": "#262626", "input_fg": "#a3e4d7", "btn_bg": "#262626", "btn_hover": "#333333",
        "splitter": "#262626", "toolbar_bg": "#1a1a1a", "border": "#1abc9c"
    }
}

THEMES = {k: v.copy() for k, v in BUILTIN_THEMES.items()}

THEME_COLOR_KEYS = [
    ("bg", "c_bg"),
    ("fg", "c_fg"),
    ("toolbar_bg", "c_toolbar_bg"),
    ("tree_bg", "c_tree_bg"),
    ("tree_hover", "c_tree_hover"),
    ("tree_sel", "c_tree_sel"),
    ("tree_sel_fg", "c_tree_sel_fg"),
    ("list_bg", "c_list_bg"),
    ("list_hover", "c_list_hover"),
    ("list_sel", "c_list_sel"),
    ("list_sel_fg", "c_list_sel_fg"),
    ("header_bg", "c_header_bg"),
    ("header_fg", "c_header_fg"),
    ("input_bg", "c_input_bg"),
    ("input_fg", "c_input_fg"),
    ("btn_bg", "c_btn_bg"),
    ("btn_hover", "c_btn_hover"),
    ("menu_bg", "c_menu_bg"),
    ("menu_sel", "c_menu_sel"),
    ("splitter", "c_splitter"),
    ("border", "c_border"),
]


# ----------------------------------------------------------------------
# 1-1. Win32 전용 Shell 컨텍스트 메뉴 메시지 윈도우
# ----------------------------------------------------------------------
class _ShellContextMenuHost:
    _CLASS_NAME = "FolderNaviShellMenuHost"
    _registered = False

    def __init__(self):
        self.cm2 = None
        self.cm3 = None
        hinst = win32api.GetModuleHandle(None)
        if not _ShellContextMenuHost._registered:
            wc = win32gui.WNDCLASS()
            wc.lpfnWndProc = self._wnd_proc
            wc.hInstance = hinst
            wc.lpszClassName = self._CLASS_NAME
            try:
                win32gui.RegisterClass(wc)
            except Exception:
                pass
            _ShellContextMenuHost._registered = True

        self.hwnd = win32gui.CreateWindow(
            self._CLASS_NAME, "", 0, 0, 0, 0, 0, 0, 0, hinst, None
        )

    def bind_context_menu(self, context_menu):
        self.cm2 = None
        self.cm3 = None
        iid3 = getattr(shell, 'IID_IContextMenu3', None)
        iid2 = getattr(shell, 'IID_IContextMenu2', None)
        if iid3 is not None:
            try:
                self.cm3 = context_menu.QueryInterface(iid3)
            except Exception:
                self.cm3 = None
        if self.cm3 is None and iid2 is not None:
            try:
                self.cm2 = context_menu.QueryInterface(iid2)
            except Exception:
                self.cm2 = None

    def _wnd_proc(self, hwnd, msg, wparam, lparam):
        if msg in (win32con.WM_INITMENUPOPUP, win32con.WM_DRAWITEM,
                   win32con.WM_MEASUREITEM, win32con.WM_MENUCHAR):
            try:
                if self.cm3 is not None:
                    res = self.cm3.HandleMenuMsg2(msg, wparam, lparam)
                    if msg == win32con.WM_MENUCHAR:
                        return int(res or 0)
                    if msg == win32con.WM_INITMENUPOPUP:
                        return 0
                    return 1
                elif self.cm2 is not None:
                    self.cm2.HandleMenuMsg(msg, wparam, lparam)
                    if msg == win32con.WM_INITMENUPOPUP:
                        return 0
                    return 1
            except Exception:
                pass
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def destroy(self):
        self.cm2 = None
        self.cm3 = None
        if self.hwnd:
            try:
                win32gui.DestroyWindow(self.hwnd)
            except Exception:
                pass
            self.hwnd = None


# ----------------------------------------------------------------------
# 2. ExplorerTreeView
# ----------------------------------------------------------------------
class ExplorerTreeView(QTreeView):
    def __init__(self, panel, parent=None):
        super().__init__(parent)
        self.panel = panel

    def mousePressEvent(self, event):
        super().mousePressEvent(event)
        self.panel.panel_focused.emit(self.panel)

    def keyPressEvent(self, event):
        key = event.key()
        modifiers = event.modifiers()

        if key == Qt.Key_Backspace:
            self.panel.go_up_level()
            event.accept()
        elif modifiers == Qt.AltModifier and key == Qt.Key_Left:
            self.panel.go_back()
            event.accept()
        elif modifiers == Qt.AltModifier and key == Qt.Key_Right:
            self.panel.go_forward()
            event.accept()
        elif key == Qt.Key_F5:
            self.panel.refresh()
            event.accept()
        elif modifiers == (Qt.ControlModifier | Qt.ShiftModifier) and key == Qt.Key_N:
            self.panel._create_new_entry(self.panel.ID_NEW_FOLDER)
            event.accept()
        elif modifiers == Qt.ControlModifier and key == Qt.Key_L:
            self.panel.path_edit.setFocus()
            self.panel.path_edit.selectAll()
            event.accept()
        elif key in (Qt.Key_Return, Qt.Key_Enter) and \
                self.state() != QAbstractItemView.EditingState:
            self.panel.open_selected()
            event.accept()
        elif key == Qt.Key_F2:
            indexes = self.selectedIndexes()
            if indexes:
                self.edit(indexes[0])
            event.accept()
        elif modifiers == Qt.ControlModifier and key == Qt.Key_C:
            self.panel.copy_files()
            event.accept()
        elif modifiers == Qt.ControlModifier and key == Qt.Key_X:
            self.panel.cut_files()
            event.accept()
        elif modifiers == Qt.ControlModifier and key == Qt.Key_V:
            self.panel.paste_files()
            event.accept()
        elif key == Qt.Key_Delete:
            self.panel.delete_files()
            event.accept()
        elif modifiers == Qt.ControlModifier and key == Qt.Key_D:
            self.panel.add_selected_to_favorites()
            event.accept()
        else:
            super().keyPressEvent(event)

    def _drop_target_dir(self, pos):
        index = self.indexAt(pos)
        if index.isValid():
            path = self.panel.model.filePath(index)
            if os.path.isdir(path):
                return path
        return self.panel.model.filePath(self.rootIndex())

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            super().dragMoveEvent(event)
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        mime = event.mimeData()
        if not mime.hasUrls():
            super().dropEvent(event)
            return

        sources = [u.toLocalFile() for u in mime.urls() if u.isLocalFile()]
        target = self._drop_target_dir(event.position().toPoint())

        mods = QApplication.keyboardModifiers()
        if mods & Qt.ControlModifier:
            move = False
        elif mods & Qt.ShiftModifier:
            move = True
        else:
            move = all(os.path.splitdrive(os.path.abspath(sp))[0].lower() ==
                       os.path.splitdrive(os.path.abspath(target))[0].lower()
                       for sp in sources)

        self.panel.transfer_files(sources, target, move)
        event.setDropAction(Qt.CopyAction)
        event.accept()


class FavoritesListWidget(QListWidget):
    folder_dropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.hint_h = 100
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Preferred)
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.DropOnly)

    def sizeHint(self):
        sh = super().sizeHint()
        sh.setHeight(self.hint_h)
        return sh

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        for u in event.mimeData().urls():
            path = u.toLocalFile()
            if path and os.path.isdir(path):
                self.folder_dropped.emit(path)
        event.setDropAction(Qt.LinkAction)
        event.accept()


class RenameDelegate(QStyledItemDelegate):
    def eventFilter(self, editor, event):
        if event.type() == QEvent.KeyPress:
            if event.key() == Qt.Key_Up:
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
                tree_view = self.parent()
                if isinstance(tree_view, QTreeView):
                    current = tree_view.currentIndex()
                    above = tree_view.indexAbove(current)
                    if above.isValid():
                        tree_view.setCurrentIndex(above)
                        tree_view.edit(above)
                return True
            elif event.key() == Qt.Key_Down:
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
                tree_view = self.parent()
                if isinstance(tree_view, QTreeView):
                    current = tree_view.currentIndex()
                    below = tree_view.indexBelow(current)
                    if below.isValid():
                        tree_view.setCurrentIndex(below)
                        tree_view.edit(below)
                return True
        return super().eventFilter(editor, event)


# ----------------------------------------------------------------------
# 3. 파일 탐색 패널
# ----------------------------------------------------------------------
class FilePanelWidget(QWidget):
    favorite_add_requested = Signal(str)
    favorite_remove_requested = Signal(str)
    panel_focused = Signal(object)
    status_updated = Signal(object)

    ID_REFRESH = 0x8001
    ID_SORT_ASC = 0x8002
    ID_SORT_DESC = 0x8003
    ID_SORT_COL = 0x8010

    ID_NEW_FOLDER = 0x8100
    ID_NEW_TXT = 0x8101
    ID_NEW_XLSX = 0x8102
    ID_NEW_DOCX = 0x8103
    ID_NEW_PPTX = 0x8104
    ID_NEW_PY = 0x8105
    ID_NEW_MD = 0x8106
    ID_NEW_JSON = 0x8107

    PREFERRED_DROPEFFECT = 'application/x-qt-windows-mime;value="Preferred DropEffect"'

    def __init__(self, initial_path=None, parent=None):
        super().__init__(parent)

        self._history = []
        self._history_index = -1

        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(2, 2, 2, 2)
        self.layout.setSpacing(2)

        self.top_bar = QHBoxLayout()
        self.top_bar.setSpacing(2)

        self.btn_back = QPushButton("←")
        self.btn_back.setFixedWidth(28)
        self.btn_back.setToolTip(tr('back'))
        self.btn_back.clicked.connect(self.go_back)

        self.btn_forward = QPushButton("→")
        self.btn_forward.setFixedWidth(28)
        self.btn_forward.setToolTip(tr('forward'))
        self.btn_forward.clicked.connect(self.go_forward)

        self.btn_up = QPushButton("↑")
        self.btn_up.setFixedWidth(28)
        self.btn_up.setToolTip(tr('up'))
        self.btn_up.clicked.connect(self.go_up_level)

        self.path_edit = QLineEdit()
        self.path_edit.returnPressed.connect(self.on_path_entered)

        self.top_bar.addWidget(self.btn_back)
        self.top_bar.addWidget(self.btn_forward)
        self.top_bar.addWidget(self.btn_up)
        self.top_bar.addWidget(self.path_edit)
        self.layout.addLayout(self.top_bar)

        self.model = QFileSystemModel()
        self.model.setReadOnly(False)
        self.model.setIconProvider(QFileIconProvider())
        self.model.setRootPath(QDir.rootPath())
        self.model.directoryLoaded.connect(lambda _: self.status_updated.emit(self))

        self.tree = ExplorerTreeView(self)
        self.tree.setModel(self.model)
        self.tree.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tree.setDragEnabled(True)
        self.tree.setAcceptDrops(True)
        self.tree.setDropIndicatorShown(True)
        self.tree.setDragDropMode(QAbstractItemView.DragDrop)
        self.tree.setDefaultDropAction(Qt.MoveAction)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self.show_native_context_menu)
        self.tree.doubleClicked.connect(self.on_double_click)
        self.tree.selectionModel().selectionChanged.connect(lambda *_: self.status_updated.emit(self))
        self.tree.setSortingEnabled(True)
        self.tree.sortByColumn(0, Qt.AscendingOrder)

        self.delegate = RenameDelegate(self.tree)
        self.tree.setItemDelegateForColumn(0, self.delegate)

        self.tree.header().resizeSection(0, 480)
        self.tree.header().setStretchLastSection(True)

        self.layout.addWidget(self.tree)

        start_path = initial_path if (initial_path and os.path.exists(initial_path)) else QDir.currentPath()
        self.navigate_to(start_path)

    def update_tooltips(self):
        self.btn_back.setToolTip(tr('back'))
        self.btn_forward.setToolTip(tr('forward'))
        self.btn_up.setToolTip(tr('up'))

    def _update_nav_buttons(self):
        self.btn_back.setEnabled(self._history_index > 0)
        self.btn_forward.setEnabled(self._history_index < len(self._history) - 1)

    def navigate_to(self, path, record_history=True):
        if os.path.exists(path):
            norm_path = os.path.abspath(path)
            index = self.model.setRootPath(norm_path)
            self.tree.setRootIndex(index)
            self.path_edit.setText(norm_path)
            if record_history:
                if self._history_index < len(self._history) - 1:
                    self._history = self._history[:self._history_index + 1]
                if not self._history or os.path.normcase(self._history[-1]) != os.path.normcase(norm_path):
                    self._history.append(norm_path)
                    self._history_index = len(self._history) - 1
            self._update_nav_buttons()
            self.status_updated.emit(self)

    def go_back(self):
        if self._history_index > 0:
            self._history_index -= 1
            self.navigate_to(self._history[self._history_index], record_history=False)

    def go_forward(self):
        if self._history_index < len(self._history) - 1:
            self._history_index += 1
            self.navigate_to(self._history[self._history_index], record_history=False)

    def on_path_entered(self):
        path = self.path_edit.text().strip()
        if os.path.exists(path):
            self.navigate_to(path)

    def go_up_level(self):
        current_path = self.model.filePath(self.tree.rootIndex())
        parent_path = os.path.dirname(current_path)
        if parent_path and os.path.exists(parent_path):
            self.navigate_to(parent_path)

    def on_double_click(self, index):
        self.open_path(self.model.filePath(index))

    @staticmethod
    def _unique_dest(dest_dir, basename):
        dest = os.path.join(dest_dir, basename)
        if not os.path.exists(dest):
            return dest
        base, ext = os.path.splitext(basename)
        counter = 1
        while True:
            dest = os.path.join(dest_dir, f"{base} ({counter}){ext}")
            if not os.path.exists(dest):
                return dest
            counter += 1

    def transfer_files(self, sources, dest_dir, move=True):
        dest_dir = os.path.abspath(dest_dir)
        for src in sources:
            src = os.path.abspath(src)
            if not os.path.exists(src):
                continue
            src_parent = os.path.dirname(src)
            if os.path.isdir(src):
                try:
                    if os.path.commonpath([src, dest_dir]) == src:
                        continue
                except ValueError:
                    pass
            if move and os.path.normcase(src_parent) == os.path.normcase(dest_dir):
                continue

            dest = self._unique_dest(dest_dir, os.path.basename(src))
            try:
                if move:
                    shutil.move(src, dest)
                elif os.path.isdir(src):
                    shutil.copytree(src, dest)
                else:
                    shutil.copy2(src, dest)
            except Exception as e:
                QMessageBox.warning(self, tr('msg_error'), f"{os.path.basename(src)}\n{e}")

    def open_path(self, path):
        if os.path.isdir(path):
            self.navigate_to(path)
        elif os.path.exists(path):
            try:
                os.startfile(path)
            except OSError:
                pass

    def open_selected(self):
        paths = self.get_selected_paths()
        if not paths:
            current = self.tree.currentIndex()
            if current.isValid():
                paths = [self.model.filePath(current)]
        if not paths:
            return

        folders = [p for p in paths if os.path.isdir(p)]
        if folders:
            self.navigate_to(sorted(folders)[0])
            return

        for p in sorted(paths):
            self.open_path(p)

    def get_selected_paths(self):
        indexes = self.tree.selectedIndexes()
        return list(set([self.model.filePath(idx) for idx in indexes if idx.column() == 0]))

    def _set_clipboard(self, paths, cut):
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(p) for p in paths])
        effect = 2 if cut else 5
        mime.setData(self.PREFERRED_DROPEFFECT, QByteArray(struct.pack('<I', effect)))
        QApplication.clipboard().setMimeData(mime)

    def copy_files(self):
        paths = self.get_selected_paths()
        if paths:
            self._set_clipboard(paths, cut=False)

    def cut_files(self):
        paths = self.get_selected_paths()
        if paths:
            self._set_clipboard(paths, cut=True)

    def paste_files(self):
        current_dir = self.model.filePath(self.tree.rootIndex())
        clipboard = QApplication.clipboard()
        mime = clipboard.mimeData()
        if mime is None or not mime.hasUrls():
            return
        source_paths = [u.toLocalFile() for u in mime.urls() if u.isLocalFile()]

        is_cut = False
        if mime.hasFormat(self.PREFERRED_DROPEFFECT):
            data = bytes(mime.data(self.PREFERRED_DROPEFFECT))
            if len(data) >= 4:
                is_cut = bool(struct.unpack('<I', data[:4])[0] & 2)

        for src in source_paths:
            if not os.path.exists(src):
                continue
            if is_cut and os.path.normcase(os.path.dirname(os.path.abspath(src))) == \
                    os.path.normcase(os.path.abspath(current_dir)):
                continue
            dest = self._unique_dest(current_dir, os.path.basename(src))
            try:
                if is_cut:
                    shutil.move(src, dest)
                elif os.path.isdir(src):
                    shutil.copytree(src, dest)
                else:
                    shutil.copy2(src, dest)
            except Exception:
                pass

        if is_cut:
            clipboard.clear()

    def add_selected_to_favorites(self):
        paths = [p for p in self.get_selected_paths() if os.path.isdir(p)]
        if not paths:
            paths = [self.model.filePath(self.tree.rootIndex())]
        for p in paths:
            self.favorite_add_requested.emit(p)

    def refresh(self):
        path = self.model.filePath(self.tree.rootIndex())
        self.model.setRootPath(QDir.rootPath())
        self.navigate_to(path, record_history=False)
        self.tree.viewport().update()

    def delete_files(self):
        paths = self.get_selected_paths()
        if not paths:
            return
        try:
            class SHFILEOPSTRUCTW(ctypes.Structure):
                _fields_ = [
                    ('hwnd', wintypes.HWND), ('wFunc', wintypes.UINT),
                    ('pFrom', wintypes.LPCWSTR), ('pTo', wintypes.LPCWSTR),
                    ('fFlags', wintypes.WORD), ('fAnyOperationsAborted', wintypes.BOOL),
                    ('hNameMappings', ctypes.c_void_p), ('lpszTitle', wintypes.LPCWSTR)
                ]
            FO_DELETE = 3
            FOF_ALLOWUNDO = 0x0040
            
            for p in paths:
                sh_file = SHFILEOPSTRUCTW()
                sh_file.wFunc = FO_DELETE
                sh_file.pFrom = os.path.abspath(p) + '\0\0'
                sh_file.fFlags = FOF_ALLOWUNDO
                ctypes.windll.shell32.SHFileOperationW(ctypes.byref(sh_file))
        except Exception:
            for p in paths:
                if os.path.isfile(p):
                    os.remove(p)
                elif os.path.isdir(p):
                    shutil.rmtree(p)

    def _clean_shell_background_menu(self, hmenu, context_menu=None):
        """
        1) 펼쳐지지 않는 Shell 오너드로우 '새로 만들기(W)' 서브메뉴 제거
        2) 중복된 '새 폴더(N)' 항목 제거
        """
        count = win32gui.GetMenuItemCount(hmenu)
        seen_new_folder = False
        to_delete = []

        for i in range(count):
            sub = 0
            try:
                sub = win32gui.GetSubMenu(hmenu, i)
            except Exception:
                sub = 0

            text = ""
            try:
                text = win32gui.GetMenuString(hmenu, i, win32con.MF_BYPOSITION) or ""
            except Exception:
                text = ""

            clean = text.replace('&', '').split('(')[0].split('\t')[0].strip().lower()

            if sub:
                if clean == '' or clean in ('새로 만들기', 'new', '新規作成'):
                    to_delete.append(i)
                    continue

            cmd_id = -1
            try:
                cmd_id = win32gui.GetMenuItemID(hmenu, i)
            except Exception:
                cmd_id = -1

            if cmd_id > 0 and context_menu is not None:
                verb = self._get_verb(context_menu, cmd_id - 1)
                if verb in ('new', 'newmenu'):
                    to_delete.append(i)
                    continue

            if clean in ('새 폴더', 'new folder', '新しいフォルダー'):
                if seen_new_folder:
                    to_delete.append(i)
                    continue
                seen_new_folder = True

        for i in reversed(to_delete):
            try:
                win32gui.DeleteMenu(hmenu, i, win32con.MF_BYPOSITION)
            except Exception:
                pass

        i = 0
        prev_sep = True
        while i < win32gui.GetMenuItemCount(hmenu):
            state = win32gui.GetMenuState(hmenu, i, win32con.MF_BYPOSITION)
            is_sep = (state != -1) and bool(state & win32con.MF_SEPARATOR)
            if is_sep and prev_sep:
                win32gui.DeleteMenu(hmenu, i, win32con.MF_BYPOSITION)
            else:
                prev_sep = is_sep
                i += 1
        last = win32gui.GetMenuItemCount(hmenu) - 1
        if last >= 0:
            state = win32gui.GetMenuState(hmenu, last, win32con.MF_BYPOSITION)
            if state != -1 and (state & win32con.MF_SEPARATOR):
                win32gui.DeleteMenu(hmenu, last, win32con.MF_BYPOSITION)

    def _insert_background_items(self, hmenu, context_menu=None):
        self._clean_shell_background_menu(hmenu, context_menu)

        header = self.tree.header()
        sort_col = header.sortIndicatorSection()
        ascending = header.sortIndicatorOrder() == Qt.AscendingOrder

        sub_sort = win32gui.CreatePopupMenu()
        for col, key in ((0, 'sort_name'), (3, 'sort_date'), (2, 'sort_type'), (1, 'sort_size')):
            flags = win32con.MF_STRING | (win32con.MF_CHECKED if col == sort_col else 0)
            win32gui.AppendMenu(sub_sort, flags, self.ID_SORT_COL + col, tr(key))
        win32gui.AppendMenu(sub_sort, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(sub_sort, win32con.MF_STRING | (win32con.MF_CHECKED if ascending else 0),
                            self.ID_SORT_ASC, tr('sort_asc'))
        win32gui.AppendMenu(sub_sort, win32con.MF_STRING | (0 if ascending else win32con.MF_CHECKED),
                            self.ID_SORT_DESC, tr('sort_desc'))

        win32gui.InsertMenu(hmenu, 0, win32con.MF_BYPOSITION | win32con.MF_SEPARATOR, 0, "")
        win32gui.InsertMenu(hmenu, 0, win32con.MF_BYPOSITION | win32con.MF_STRING,
                            self.ID_REFRESH, tr('refresh'))
        win32gui.InsertMenu(hmenu, 0, win32con.MF_BYPOSITION | win32con.MF_POPUP | win32con.MF_STRING,
                            sub_sort, tr('sort_by'))

        sub_new = win32gui.CreatePopupMenu()
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_FOLDER, "📁  " + tr('new_folder'))
        win32gui.AppendMenu(sub_new, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_TXT, "📄  " + tr('new_txt'))
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_XLSX, "📊  " + tr('new_xlsx'))
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_DOCX, "📝  " + tr('new_docx'))
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_PPTX, "📽️  " + tr('new_pptx'))
        win32gui.AppendMenu(sub_new, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_PY, "🐍  " + tr('new_py'))
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_MD, "📝  " + tr('new_md'))
        win32gui.AppendMenu(sub_new, win32con.MF_STRING, self.ID_NEW_JSON, "📋  " + tr('new_json'))

        count = win32gui.GetMenuItemCount(hmenu)
        insert_pos = max(0, count - 1) if count > 0 else 0
        win32gui.InsertMenu(hmenu, insert_pos, win32con.MF_BYPOSITION | win32con.MF_SEPARATOR, 0, "")
        win32gui.InsertMenu(hmenu, insert_pos, win32con.MF_BYPOSITION | win32con.MF_POPUP | win32con.MF_STRING,
                            sub_new, tr('new_menu'))
        win32gui.InsertMenu(hmenu, insert_pos, win32con.MF_BYPOSITION | win32con.MF_SEPARATOR, 0, "")

    @staticmethod
    def _write_minimal_ooxml(dest_path, kind):
        with zipfile.ZipFile(dest_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            if kind == 'xlsx':
                zf.writestr('[Content_Types].xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                    '<Default Extension="xml" ContentType="application/xml"/>'
                    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                    '</Types>')
                zf.writestr('_rels/.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                    '</Relationships>')
                zf.writestr('xl/workbook.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
                    '</workbook>')
                zf.writestr('xl/_rels/workbook.xml.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                    '</Relationships>')
                zf.writestr('xl/worksheets/sheet1.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')
            elif kind == 'docx':
                zf.writestr('[Content_Types].xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                    '<Default Extension="xml" ContentType="application/xml"/>'
                    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                    '</Types>')
                zf.writestr('_rels/.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                    '</Relationships>')
                zf.writestr('word/document.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>')
            elif kind == 'pptx':
                zf.writestr('[Content_Types].xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                    '<Default Extension="xml" ContentType="application/xml"/>'
                    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                    '</Types>')
                zf.writestr('_rels/.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                    '</Relationships>')
                zf.writestr('ppt/presentation.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')

    def _create_new_entry(self, cmd):
        folder_path = os.path.abspath(self.model.filePath(self.tree.rootIndex()))
        if not os.path.isdir(folder_path):
            return

        defaults = {
            self.ID_NEW_FOLDER: (tr('default_folder_name'), "folder"),
            self.ID_NEW_TXT: (tr('default_txt_name'), "text"),
            self.ID_NEW_XLSX: (tr('default_xlsx_name'), "xlsx"),
            self.ID_NEW_DOCX: (tr('default_docx_name'), "docx"),
            self.ID_NEW_PPTX: (tr('default_pptx_name'), "pptx"),
            self.ID_NEW_PY: (tr('default_py_name'), "text"),
            self.ID_NEW_MD: (tr('default_md_name'), "text"),
            self.ID_NEW_JSON: (tr('default_json_name'), "json"),
        }
        if cmd not in defaults:
            return

        default_name, kind = defaults[cmd]
        dest = self._unique_dest(folder_path, default_name)

        try:
            if kind == "folder":
                os.makedirs(dest, exist_ok=False)
            elif kind in ("xlsx", "docx", "pptx"):
                self._write_minimal_ooxml(dest, kind)
            elif kind == "json":
                with open(dest, "w", encoding="utf-8") as f:
                    f.write("{\n}\n")
            else:
                with open(dest, "w", encoding="utf-8") as f:
                    f.write("")

            QTimer.singleShot(80, lambda p=dest: self._edit_newly_created_item(p))
        except Exception as e:
            QMessageBox.warning(self, tr('msg_error'), str(e))

    def _handle_custom_command(self, cmd):
        header = self.tree.header()
        if cmd == self.ID_REFRESH:
            self.refresh()
        elif cmd == self.ID_SORT_ASC:
            self.tree.sortByColumn(header.sortIndicatorSection(), Qt.AscendingOrder)
        elif cmd == self.ID_SORT_DESC:
            self.tree.sortByColumn(header.sortIndicatorSection(), Qt.DescendingOrder)
        elif self.ID_SORT_COL <= cmd < self.ID_SORT_COL + 4:
            self.tree.sortByColumn(cmd - self.ID_SORT_COL, header.sortIndicatorOrder())
        elif self.ID_NEW_FOLDER <= cmd <= self.ID_NEW_JSON:
            self._create_new_entry(cmd)

    @staticmethod
    def _get_verb(context_menu, cmd_id):
        for gcs in (getattr(shellcon, 'GCS_VERBW', 4), getattr(shellcon, 'GCS_VERBA', 0)):
            try:
                v = context_menu.GetCommandString(cmd_id, gcs)
                if isinstance(v, bytes):
                    v = v.decode('mbcs', 'ignore')
                if v:
                    return v.strip('\x00').lower()
            except Exception:
                continue
        return ''

    @staticmethod
    def _invoke_command_unicode(context_menu, hwnd, cmd_offset, folder_path):
        class CMINVOKECOMMANDINFOEX(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.DWORD),
                ("fMask", wintypes.DWORD),
                ("hwnd", wintypes.HWND),
                ("lpVerb", ctypes.c_void_p),
                ("lpParameters", ctypes.c_char_p),
                ("lpDirectory", ctypes.c_char_p),
                ("nShow", ctypes.c_int),
                ("dwHotKey", wintypes.DWORD),
                ("hIcon", wintypes.HANDLE),
                ("lpTitle", ctypes.c_char_p),
                ("lpVerbW", ctypes.c_void_p),
                ("lpParametersW", wintypes.LPCWSTR),
                ("lpDirectoryW", wintypes.LPCWSTR),
                ("lpTitleW", wintypes.LPCWSTR),
                ("ptInvoke", wintypes.POINT),
            ]

        CMIC_MASK_UNICODE = 0x00004000
        ici = CMINVOKECOMMANDINFOEX()
        ici.cbSize = ctypes.sizeof(CMINVOKECOMMANDINFOEX)
        ici.fMask = CMIC_MASK_UNICODE
        ici.hwnd = hwnd
        ici.lpVerb = cmd_offset
        ici.lpVerbW = cmd_offset
        ici.lpDirectoryW = folder_path
        ici.nShow = win32con.SW_SHOWNORMAL

        unk_addr = int(repr(context_menu).split("at ")[1].rstrip(">"), 16)
        com_ptr = ctypes.c_void_p.from_address(unk_addr + ctypes.sizeof(ctypes.c_void_p) * 2).value
        vtable = ctypes.cast(com_ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        invoke_fn = ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, ctypes.POINTER(CMINVOKECOMMANDINFOEX))(vtable[4])
        hr = invoke_fn(com_ptr, ctypes.byref(ici))
        if hr < 0:
            raise OSError(f"InvokeCommand failed: HRESULT 0x{hr & 0xFFFFFFFF:08X}")

    def _edit_newly_created_item(self, new_path, retries=12):
        if not os.path.exists(new_path):
            if retries > 0:
                QTimer.singleShot(80, lambda: self._edit_newly_created_item(new_path, retries - 1))
            return

        idx = self.model.index(new_path)
        if idx.isValid():
            self.tree.setCurrentIndex(idx)
            self.tree.scrollTo(idx)
            self.tree.edit(idx)
        elif retries > 0:
            QTimer.singleShot(80, lambda: self._edit_newly_created_item(new_path, retries - 1))

    def show_native_context_menu(self, pos: QPoint):
        index = self.tree.indexAt(pos)
        if index.isValid() and index.column() != 0:
            index = QModelIndex()

        if not index.isValid():
            self.tree.clearSelection()

        selected_paths = self.get_selected_paths()
        folder_path = os.path.abspath(self.model.filePath(self.tree.rootIndex()))

        is_background = (not index.isValid()) or (not selected_paths)
        if is_background:
            selected_paths = [folder_path]
        else:
            clicked = self.model.filePath(index)
            if clicked not in selected_paths:
                selected_paths = [clicked]

        hmenu = None
        host = None
        try:
            pythoncom.CoInitialize()
            host = _ShellContextMenuHost()
            owner = host.hwnd
            desktop = shell.SHGetDesktopFolder()

            if is_background:
                _, pidl, _ = desktop.ParseDisplayName(0, None, folder_path, shellcon.SFGAO_FOLDER)
                folder = desktop.BindToObject(pidl, None, shell.IID_IShellFolder)
                context_menu = folder.CreateViewObject(owner, shell.IID_IContextMenu)
            else:
                parent_path = os.path.dirname(os.path.abspath(selected_paths[0]))
                if not parent_path or parent_path == os.path.abspath(selected_paths[0]):
                    parent_folder = desktop
                else:
                    _, p_pidl, _ = desktop.ParseDisplayName(0, None, parent_path)
                    parent_folder = desktop.BindToObject(p_pidl, None, shell.IID_IShellFolder)

                rel_pidls = []
                for p in selected_paths:
                    filename = os.path.basename(os.path.abspath(p))
                    _, c_pidl, _ = parent_folder.ParseDisplayName(0, None, filename)
                    rel_pidls.append(c_pidl)

                context_menu = parent_folder.GetUIObjectOf(owner, rel_pidls, shell.IID_IContextMenu, 0)[1]

            host.bind_context_menu(context_menu)

            flags = shellcon.CMF_NORMAL | getattr(shellcon, 'CMF_EXPLORE', 0x00000004)
            if not is_background:
                flags |= shellcon.CMF_CANRENAME
            if QApplication.keyboardModifiers() & Qt.ShiftModifier:
                flags |= getattr(shellcon, 'CMF_EXTENDEDVERBS', 0x100)

            hmenu = win32gui.CreatePopupMenu()
            context_menu.QueryContextMenu(hmenu, 0, 1, 0x7FFF, flags)
            if is_background:
                self._insert_background_items(hmenu, context_menu)

            global_pos = self.tree.viewport().mapToGlobal(pos)
            try:
                win32gui.SetForegroundWindow(owner)
            except Exception:
                pass

            cmd = win32gui.TrackPopupMenu(
                hmenu,
                win32con.TPM_LEFTALIGN | win32con.TPM_RETURNCMD | win32con.TPM_RIGHTBUTTON,
                global_pos.x(), global_pos.y(),
                0, owner, None
            )
            win32gui.PostMessage(owner, win32con.WM_NULL, 0, 0)

            if cmd <= 0:
                return
            if cmd >= 0x8000:
                self._handle_custom_command(cmd)
                return

            verb = self._get_verb(context_menu, cmd - 1)

            if verb == 'rename' and index.isValid():
                target = index.sibling(index.row(), 0)
                self.tree.setCurrentIndex(target)
                self.tree.edit(target)
            elif verb == 'pintohome':
                for p in selected_paths:
                    if os.path.isdir(p):
                        self.favorite_add_requested.emit(p)
            elif verb == 'unpinfromhome':
                for p in selected_paths:
                    if os.path.isdir(p):
                        self.favorite_remove_requested.emit(p)
            else:
                prev_cwd = os.getcwd()
                try:
                    os.chdir(folder_path)
                    try:
                        self._invoke_command_unicode(context_menu, owner, cmd - 1, folder_path)
                    except Exception:
                        info = (0, owner, cmd - 1, None, None,
                                win32con.SW_SHOWNORMAL, 0, 0)
                        context_menu.InvokeCommand(info)
                finally:
                    try:
                        os.chdir(prev_cwd)
                    except Exception:
                        pass
        except Exception:
            traceback.print_exc()
        finally:
            if hmenu:
                try:
                    win32gui.DestroyMenu(hmenu)
                except Exception:
                    pass
            if host:
                host.destroy()


# ----------------------------------------------------------------------
# 4. 커스텀 테마 상세 색상 편집기 다이얼로그
# ----------------------------------------------------------------------
class CustomThemeEditorDialog(QDialog):
    def __init__(self, main_window, base_theme_name, edit_existing=False, parent=None):
        super().__init__(parent)
        self.main_window = main_window
        self.setWindowTitle(tr('theme_editor_title'))
        self.resize(520, 640)

        base_colors = THEMES.get(base_theme_name, THEMES["기본 (Dark Gray)"]).copy()
        self.working_colors = base_colors.copy()
        self.color_buttons = {}

        root_layout = QVBoxLayout(self)

        # 테마 이름 입력
        name_row = QHBoxLayout()
        name_row.addWidget(QLabel(tr('theme_name_label')))
        self.name_edit = QLineEdit()
        if edit_existing and base_theme_name not in BUILTIN_THEMES:
            self.name_edit.setText(base_theme_name)
        else:
            self.name_edit.setText(f"{base_theme_name} Custom")
        name_row.addWidget(self.name_edit)
        root_layout.addLayout(name_row)

        # 색상 항목 스크롤 영역 (모든 색상 개별 지정)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        container = QWidget()
        grid = QGridLayout(container)
        grid.setSpacing(6)

        for row_idx, (key, label_key) in enumerate(THEME_COLOR_KEYS):
            lbl = QLabel(tr(label_key))
            hex_edit = QLineEdit(self.working_colors.get(key, "#000000"))
            hex_edit.setFixedWidth(90)

            pick_btn = QPushButton()
            pick_btn.setFixedWidth(70)
            self._apply_swatch_style(pick_btn, self.working_colors.get(key, "#000000"))

            def make_picker(k=key, btn=pick_btn, edit=hex_edit):
                def on_pick():
                    initial = QColor(self.working_colors.get(k, "#000000"))
                    c = QColorDialog.getColor(initial, self, tr(label_key))
                    if c.isValid():
                        hex_val = c.name()
                        self.working_colors[k] = hex_val
                        edit.setText(hex_val)
                        self._apply_swatch_style(btn, hex_val)
                        self.main_window.preview_theme_dict(self.working_colors)
                return on_pick

            def make_hex_changed(k=key, btn=pick_btn, edit=hex_edit):
                def on_text_changed(txt):
                    c = QColor(txt.strip())
                    if c.isValid():
                        hex_val = c.name()
                        self.working_colors[k] = hex_val
                        self._apply_swatch_style(btn, hex_val)
                        self.main_window.preview_theme_dict(self.working_colors)
                return on_text_changed

            pick_btn.clicked.connect(make_picker())
            hex_edit.textChanged.connect(make_hex_changed())

            grid.addWidget(lbl, row_idx, 0)
            grid.addWidget(hex_edit, row_idx, 1)
            grid.addWidget(pick_btn, row_idx, 2)
            self.color_buttons[key] = (hex_edit, pick_btn)

        scroll.setWidget(container)
        root_layout.addWidget(scroll, 1)

        # 하단 버튼 (저장 / 취소)
        btn_row = QHBoxLayout()
        self.btn_save = QPushButton(tr('theme_save'))
        self.btn_save.clicked.connect(self.save_and_accept)
        self.btn_cancel = QPushButton(tr('cancel'))
        self.btn_cancel.clicked.connect(self.reject)
        btn_row.addWidget(self.btn_save)
        btn_row.addWidget(self.btn_cancel)
        root_layout.addLayout(btn_row)

        # 열자마자 실시간 미리보기 반영
        self.main_window.preview_theme_dict(self.working_colors)

    @staticmethod
    def _apply_swatch_style(btn, hex_color):
        c = QColor(hex_color)
        text_color = "#000000" if c.lightness() > 128 else "#ffffff"
        btn.setText(hex_color.upper())
        btn.setStyleSheet(
            f"background-color: {hex_color}; color: {text_color}; "
            f"border: 1px solid #888888; padding: 3px;"
        )

    def save_and_accept(self):
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, tr('msg_error'), tr('msg_theme_name_req'))
            return
        THEMES[name] = self.working_colors.copy()
        self.main_window.save_custom_themes()
        self.saved_theme_name = name
        self.accept()


# ----------------------------------------------------------------------
# 5. 설정 다이얼로그 (언어, 테마, 모든 색상 편집, 내보내기/불러오기, 폰트, 초기화)
# ----------------------------------------------------------------------
class SettingsDialog(QDialog):
    def __init__(self, main_window, parent=None):
        super().__init__(parent)
        self.main_window = main_window
        self.orig_theme = self.main_window.current_theme_name
        self.orig_lang = CURRENT_LANG
        self.resize(480, 500)

        self.layout_form = QFormLayout(self)

        # 언어 선택 드롭다운 (즉시 미리보기 전환 지원)
        self.lbl_lang = QLabel()
        self.lang_combo = QComboBox()
        self.lang_combo.addItem("한국어 (KO)", "KO")
        self.lang_combo.addItem("English (EN)", "EN")
        self.lang_combo.addItem("日本語 (JA)", "JA")
        for i in range(self.lang_combo.count()):
            if self.lang_combo.itemData(i) == CURRENT_LANG:
                self.lang_combo.setCurrentIndex(i)
                break
        self.lang_combo.currentIndexChanged.connect(self.on_lang_preview)
        self.layout_form.addRow(self.lbl_lang, self.lang_combo)

        # 테마 드롭다운 (즉시 미리보기 전환 지원)
        self.lbl_theme = QLabel()
        self.theme_combo = QComboBox()
        self.reload_theme_combo(self.main_window.current_theme_name)
        self.theme_combo.currentTextChanged.connect(self.on_theme_preview)
        self.layout_form.addRow(self.lbl_theme, self.theme_combo)

        # 커스텀 테마 상세 색상 생성/편집/삭제/내보내기/불러오기
        self.lbl_custom = QLabel()
        self.btn_create_theme = QPushButton()
        self.btn_create_theme.clicked.connect(lambda: self.open_theme_editor(edit_existing=False))
        self.layout_form.addRow(self.lbl_custom, self.btn_create_theme)

        theme_ops_row = QHBoxLayout()
        self.btn_edit_theme = QPushButton()
        self.btn_edit_theme.clicked.connect(lambda: self.open_theme_editor(edit_existing=True))
        self.btn_del_theme = QPushButton()
        self.btn_del_theme.clicked.connect(self.delete_selected_theme)
        theme_ops_row.addWidget(self.btn_edit_theme)
        theme_ops_row.addWidget(self.btn_del_theme)
        self.layout_form.addRow("", theme_ops_row)

        theme_io_row = QHBoxLayout()
        self.btn_export_theme = QPushButton()
        self.btn_export_theme.clicked.connect(self.export_single_theme)
        self.btn_import_theme = QPushButton()
        self.btn_import_theme.clicked.connect(self.import_single_theme)
        theme_io_row.addWidget(self.btn_export_theme)
        theme_io_row.addWidget(self.btn_import_theme)
        self.layout_form.addRow("", theme_io_row)

        # 폰트 변경 버튼
        self.lbl_font = QLabel()
        self.font_btn = QPushButton()
        self.font_btn.clicked.connect(self.change_font)
        self.layout_form.addRow(self.lbl_font, self.font_btn)

        # 전체 설정 내보내기 / 불러오기 버튼
        self.lbl_backup = QLabel()
        backup_row = QHBoxLayout()
        self.export_btn = QPushButton()
        self.export_btn.clicked.connect(self.main_window.export_settings)
        self.import_btn = QPushButton()
        self.import_btn.clicked.connect(self.handle_import_settings)
        backup_row.addWidget(self.export_btn)
        backup_row.addWidget(self.import_btn)
        self.layout_form.addRow(self.lbl_backup, backup_row)

        # 설정 초기화 버튼
        self.lbl_reset = QLabel()
        self.reset_btn = QPushButton()
        self.reset_btn.setStyleSheet("background-color: #a93226; color: white;")
        self.reset_btn.clicked.connect(self.reset_settings)
        self.layout_form.addRow(self.lbl_reset, self.reset_btn)

        # 확인/취소 버튼
        btn_box = QHBoxLayout()
        self.ok_btn = QPushButton()
        self.ok_btn.clicked.connect(self.apply_and_accept)
        self.cancel_btn = QPushButton()
        self.cancel_btn.clicked.connect(self.cancel_and_revert)
        btn_box.addWidget(self.ok_btn)
        btn_box.addWidget(self.cancel_btn)
        self.layout_form.addRow(btn_box)

        self.update_texts()

    def update_texts(self):
        self.setWindowTitle(tr('settings_title'))
        self.lbl_lang.setText(tr('language_setting'))
        self.lbl_theme.setText(tr('theme_select'))
        self.lbl_custom.setText(tr('custom_theme'))
        self.btn_create_theme.setText(tr('create_custom_theme'))
        self.btn_edit_theme.setText(tr('edit_custom_theme'))
        self.btn_del_theme.setText(tr('delete_custom_theme'))
        self.btn_export_theme.setText(tr('export_theme'))
        self.btn_import_theme.setText(tr('import_theme'))
        self.lbl_font.setText(tr('font_setting'))
        self.font_btn.setText(tr('change_font'))
        self.lbl_backup.setText(tr('backup_setting'))
        self.export_btn.setText(tr('export_setting'))
        self.import_btn.setText(tr('import_setting'))
        self.lbl_reset.setText(tr('reset_setting'))
        self.reset_btn.setText(tr('reset_all'))
        self.ok_btn.setText(tr('apply_ok'))
        self.cancel_btn.setText(tr('cancel'))

    def reload_theme_combo(self, select_name=None):
        self.theme_combo.blockSignals(True)
        self.theme_combo.clear()
        self.theme_combo.addItems(list(THEMES.keys()))
        if select_name:
            idx = self.theme_combo.findText(select_name)
            if idx >= 0:
                self.theme_combo.setCurrentIndex(idx)
        self.theme_combo.blockSignals(False)

    def on_lang_preview(self, index):
        code = self.lang_combo.itemData(index)
        if code:
            self.main_window.change_language_by_code(code)
            self.update_texts()

    def on_theme_preview(self, theme_name):
        if theme_name in THEMES:
            self.main_window.current_theme_name = theme_name
            self.main_window.apply_theme_and_font()

    def open_theme_editor(self, edit_existing=False):
        base_name = self.theme_combo.currentText()
        dlg = CustomThemeEditorDialog(self.main_window, base_name, edit_existing=edit_existing, parent=self)
        if dlg.exec() == QDialog.Accepted:
            saved_name = dlg.saved_theme_name
            self.reload_theme_combo(saved_name)
            self.main_window.current_theme_name = saved_name
            self.main_window.apply_theme_and_font()
            QMessageBox.information(self, tr('msg_success'), f"'{saved_name}' {tr('msg_theme_saved')}")
        else:
            # 취소 시 편집 전 테마로 복원
            self.main_window.current_theme_name = base_name
            self.main_window.apply_theme_and_font()

    def delete_selected_theme(self):
        name = self.theme_combo.currentText()
        if name in BUILTIN_THEMES:
            QMessageBox.warning(self, tr('msg_error'), tr('msg_builtin_no_del'))
            return
        if name in THEMES:
            del THEMES[name]
            self.main_window.save_custom_themes()
            self.reload_theme_combo("기본 (Dark Gray)")
            self.main_window.current_theme_name = "기본 (Dark Gray)"
            self.main_window.apply_theme_and_font()

    def export_single_theme(self):
        name = self.theme_combo.currentText()
        if name not in THEMES:
            return
        safe_name = "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in name).strip()
        file_path, _ = QFileDialog.getSaveFileName(
            self, tr('export_theme'), f"{safe_name}_theme.json", "JSON Files (*.json)"
        )
        if file_path:
            payload = {
                "theme_name": name,
                "colors": THEMES[name]
            }
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(payload, f, ensure_ascii=False, indent=4)
                QMessageBox.information(self, tr('msg_success'), tr('msg_export_ok'))
            except Exception as e:
                QMessageBox.warning(self, tr('msg_error'), str(e))

    def import_single_theme(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, tr('import_theme'), "", "JSON Files (*.json)"
        )
        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                # 단일 테마 포맷 또는 전체 설정 백업 포맷 모두 지원
                if "theme_name" in data and "colors" in data and isinstance(data["colors"], dict):
                    merged = THEMES["기본 (Dark Gray)"].copy()
                    merged.update(data["colors"])
                    t_name = str(data["theme_name"]).strip() or "Imported Theme"
                    THEMES[t_name] = merged
                    self.main_window.save_custom_themes()
                    self.reload_theme_combo(t_name)
                    self.main_window.current_theme_name = t_name
                    self.main_window.apply_theme_and_font()
                    QMessageBox.information(self, tr('msg_success'), tr('msg_import_ok'))
                elif "custom_themes" in data and isinstance(data["custom_themes"], dict):
                    for t_name, cols in data["custom_themes"].items():
                        if isinstance(cols, dict):
                            merged = THEMES["기본 (Dark Gray)"].copy()
                            merged.update(cols)
                            THEMES[t_name] = merged
                    self.main_window.save_custom_themes()
                    self.reload_theme_combo(self.theme_combo.currentText())
                    QMessageBox.information(self, tr('msg_success'), tr('msg_import_ok'))
            except Exception as e:
                QMessageBox.warning(self, tr('msg_error'), str(e))

    def handle_import_settings(self):
        self.main_window.import_settings()
        self.reload_theme_combo(self.main_window.current_theme_name)
        for i in range(self.lang_combo.count()):
            if self.lang_combo.itemData(i) == CURRENT_LANG:
                self.lang_combo.blockSignals(True)
                self.lang_combo.setCurrentIndex(i)
                self.lang_combo.blockSignals(False)
                break
        self.update_texts()

    def change_font(self):
        current_font = self.main_window.current_font
        font, ok = QFontDialog.getFont(current_font, self)
        if ok:
            self.main_window.current_font = font
            self.main_window.apply_theme_and_font()

    def reset_settings(self):
        res = QMessageBox.question(
            self, tr('reset_all'), tr('msg_reset_confirm'),
            QMessageBox.Yes | QMessageBox.No
        )
        if res == QMessageBox.Yes:
            self.main_window.clear_all_settings()
            self.accept()

    def apply_and_accept(self):
        lang_code = self.lang_combo.currentData()
        if lang_code:
            self.main_window.change_language_by_code(lang_code)
        selected_theme = self.theme_combo.currentText()
        if selected_theme in THEMES:
            self.main_window.current_theme_name = selected_theme
        self.main_window.save_settings()
        self.main_window.apply_theme_and_font()
        self.accept()

    def cancel_and_revert(self):
        self.main_window.change_language_by_code(self.orig_lang)
        self.main_window.current_theme_name = self.orig_theme
        self.main_window.apply_theme_and_font()
        self.reject()


# ----------------------------------------------------------------------
# 6. 메인 윈도우 UI
# ----------------------------------------------------------------------
class QDirLiteMainWindow(QMainWindow):
    TREE_MIN_HEIGHT = 160

    def __init__(self):
        super().__init__()
        self.setWindowTitle("FolderNavi")
        self.resize(1200, 800)

        self.settings = QSettings("QDirLite", "LayoutSettings")
        self.favorites = []
        self.current_theme_name = "기본 (Dark Gray)"
        self.current_font = QFont('Segoe UI', 10)
        self.active_panel = None

        self.main_splitter = QSplitter(Qt.Horizontal)
        self.setCentralWidget(self.main_splitter)

        # 1) 좌측 폴더 트리
        self.tree_widget = QWidget()
        tree_layout = QVBoxLayout(self.tree_widget)
        tree_layout.setContentsMargins(0, 0, 0, 0)
        tree_layout.setSpacing(2)

        # 1-a) 즐겨찾기
        self.fav_widget = QWidget()
        fav_layout = QVBoxLayout(self.fav_widget)
        fav_layout.setContentsMargins(0, 0, 0, 0)
        fav_layout.setSpacing(2)
        self.fav_label = QLabel("★ " + tr('favorites'))
        self.fav_label.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self.fav_widget.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        self.fav_list = FavoritesListWidget()
        self.fav_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.fav_list.customContextMenuRequested.connect(self.on_fav_context_menu)
        self.fav_list.itemDoubleClicked.connect(self.on_fav_double_click)
        self.fav_list.folder_dropped.connect(self.add_favorite)
        fav_layout.addWidget(self.fav_label)
        fav_layout.addWidget(self.fav_list)
        self.fav_widget.setVisible(False)
        tree_layout.addWidget(self.fav_widget)

        self.tree_model = QFileSystemModel()
        self.tree_model.setFilter(QDir.AllDirs | QDir.NoDotAndDotDot)
        self.tree_model.setRootPath(QDir.rootPath())

        self.left_tree = QTreeView()
        self.left_tree.setModel(self.tree_model)
        for i in range(1, 4):
            self.left_tree.setColumnHidden(i, True)
        self.left_tree.header().setVisible(False)
        self.left_tree.doubleClicked.connect(self.on_left_tree_double_click)

        self.left_tree.setMinimumHeight(self.TREE_MIN_HEIGHT)
        tree_layout.addWidget(self.left_tree, 1)
        self.main_splitter.addWidget(self.tree_widget)

        # 2) 우측 탐색 패널 컨테이너
        self.panels_container = QWidget()
        self.panels_layout = QVBoxLayout(self.panels_container)
        self.panels_layout.setContentsMargins(0, 0, 0, 0)
        self.main_splitter.addWidget(self.panels_container)

        self.panels = []
        self.current_layout_type = "4"

        self.status_label = QLabel()
        self.statusBar().addWidget(self.status_label, 1)

        self.init_toolbar()
        self.load_settings()
        self.apply_theme_and_font()

    def init_toolbar(self):
        self.toolbar = QToolBar("Main Toolbar")
        self.toolbar.setObjectName("MainToolbar")
        self.addToolBar(self.toolbar)

        self.btn_toggle_tree = QPushButton(tr('toggle_tree'))
        self.btn_toggle_tree.clicked.connect(self.toggle_left_tree)
        self.toolbar.addWidget(self.btn_toggle_tree)

        self.toolbar.addSeparator()

        self.cb_layout = QComboBox()
        self.update_layout_combo_items()
        self.cb_layout.currentIndexChanged.connect(self.on_layout_changed)
        self.toolbar.addWidget(self.cb_layout)

        self.toolbar.addSeparator()

        self.btn_settings = QPushButton(tr('settings'))
        self.btn_settings.clicked.connect(self.open_settings_dialog)
        self.toolbar.addWidget(self.btn_settings)

    def open_settings_dialog(self):
        dlg = SettingsDialog(self, self)
        dlg.exec()

    def update_toolbar_texts(self):
        self.btn_toggle_tree.setText(tr('toggle_tree'))
        self.btn_settings.setText(tr('settings'))
        self.fav_label.setText("★ " + tr('favorites'))
        self.update_layout_combo_items()
        for p in self.panels:
            p.update_tooltips()
        if self.active_panel:
            self.update_status_bar(self.active_panel)

    def update_layout_combo_items(self):
        current_data = self.cb_layout.currentData()
        self.cb_layout.blockSignals(True)
        self.cb_layout.clear()
        self.cb_layout.addItem(tr('layout_1'), "1")
        self.cb_layout.addItem(tr('layout_2h'), "2h")
        self.cb_layout.addItem(tr('layout_2v'), "2v")
        self.cb_layout.addItem(tr('layout_3v'), "3v")
        self.cb_layout.addItem(tr('layout_3h'), "3h")
        self.cb_layout.addItem(tr('layout_4'), "4")
        
        if current_data:
            for i in range(self.cb_layout.count()):
                if self.cb_layout.itemData(i) == current_data:
                    self.cb_layout.setCurrentIndex(i)
                    break
        self.cb_layout.blockSignals(False)

    @staticmethod
    def _format_size(size_bytes):
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 ** 2:
            return f"{size_bytes / 1024:.1f} KB"
        elif size_bytes < 1024 ** 3:
            return f"{size_bytes / (1024 ** 2):.2f} MB"
        return f"{size_bytes / (1024 ** 3):.2f} GB"

    def on_panel_focused(self, panel):
        self.active_panel = panel
        self.update_status_bar(panel)

    def update_status_bar(self, panel):
        if panel is None or panel not in self.panels:
            return
        if self.active_panel is None:
            self.active_panel = panel
        if panel is not self.active_panel:
            return

        root_idx = panel.tree.rootIndex()
        total = panel.model.rowCount(root_idx)
        text = tr('status_items').format(total=total)

        selected = panel.get_selected_paths()
        if selected:
            total_size = 0
            for p in selected:
                try:
                    if os.path.isfile(p):
                        total_size += os.path.getsize(p)
                except OSError:
                    pass
            text += tr('status_selected').format(
                count=len(selected),
                size=self._format_size(total_size)
            )
        self.status_label.setText(text)

    @staticmethod
    def _norm(path):
        return os.path.normpath(path)

    def _fav_index(self, path):
        key = os.path.normcase(self._norm(path))
        for i, p in enumerate(self.favorites):
            if os.path.normcase(p) == key:
                return i
        return -1

    def add_favorite(self, path):
        if not path or not os.path.isdir(path):
            return
        if self._fav_index(path) >= 0:
            return
        self.favorites.append(self._norm(path))
        self.save_favorites()
        self.refresh_favorites_view()

    def remove_favorite(self, path):
        i = self._fav_index(path)
        if i < 0:
            return
        del self.favorites[i]
        self.save_favorites()
        self.refresh_favorites_view()

    def save_favorites(self):
        self.settings.setValue("favorites", json.dumps(self.favorites, ensure_ascii=False))
        self.settings.sync()

    def load_favorites(self):
        raw = self.settings.value("favorites", "", type=str)
        try:
            data = json.loads(raw) if raw else []
        except (ValueError, TypeError):
            data = []
        self.favorites = [self._norm(p) for p in data if isinstance(p, str)]
        self.refresh_favorites_view()

    def refresh_favorites_view(self):
        self.fav_list.clear()
        provider = QFileIconProvider()
        for p in self.favorites:
            name = os.path.basename(p.rstrip("\\/")) or p
            item = QListWidgetItem(provider.icon(QFileInfo(p)), name)
            item.setData(Qt.UserRole, p)
            item.setToolTip(p)
            self.fav_list.addItem(item)

        self.fav_widget.setVisible(len(self.favorites) > 0)
        self.update_favorites_height()

    def update_favorites_height(self):
        count = len(self.favorites)
        if count == 0:
            return
        row_h = self.fav_list.sizeHintForRow(0)
        if row_h <= 0:
            row_h = 22
        label_h = self.fav_label.sizeHint().height()
        gap = 4

        wanted = count * row_h + 6
        total = self.main_splitter.height()
        if total > 100:
            avail = total - self.TREE_MIN_HEIGHT - label_h - gap
            list_h = max(row_h + 6, min(wanted, avail))
        else:
            list_h = wanted
        self.fav_list.hint_h = list_h
        self.fav_list.setMinimumHeight(row_h + 6)
        self.fav_list.setMaximumHeight(list_h)
        self.fav_list.updateGeometry()
        self.fav_widget.setMaximumHeight(label_h + 2 + list_h)
        self.fav_widget.updateGeometry()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.update_favorites_height()

    def showEvent(self, event):
        super().showEvent(event)
        self.update_favorites_height()

    def on_fav_double_click(self, item):
        path = item.data(Qt.UserRole)
        self.open_favorite(path)

    def open_favorite(self, path):
        if not os.path.isdir(path):
            QMessageBox.warning(self, "FolderNavi", f"{tr('fav_missing')}\n{path}")
            return
        target = self.active_panel if (self.active_panel in self.panels) else (self.panels[0] if self.panels else None)
        if target:
            target.navigate_to(path)

    def on_fav_context_menu(self, pos):
        item = self.fav_list.itemAt(pos)
        if item is None:
            return
        path = item.data(Qt.UserRole)
        menu = QMenu(self.fav_list)
        act_open = menu.addAction(tr('fav_open'))
        act_remove = menu.addAction(tr('fav_remove'))
        chosen = menu.exec(self.fav_list.viewport().mapToGlobal(pos))
        if chosen == act_open:
            self.open_favorite(path)
        elif chosen == act_remove:
            self.remove_favorite(path)

    def toggle_left_tree(self):
        visible = self.tree_widget.isVisible()
        self.tree_widget.setVisible(not visible)

    def on_left_tree_double_click(self, index):
        path = self.tree_model.filePath(index)
        target = self.active_panel if (self.active_panel in self.panels) else (self.panels[0] if self.panels else None)
        if target:
            target.navigate_to(path)

    def on_layout_changed(self, index):
        mode = self.cb_layout.itemData(index)
        if mode:
            self.set_layout_mode(mode)

    def set_layout_mode(self, mode, saved_paths=None, splitter_state=None):
        self.current_layout_type = mode

        current_paths = []
        if saved_paths:
            current_paths = saved_paths
        else:
            for p in self.panels:
                current_paths.append(p.model.filePath(p.tree.rootIndex()))

        count_map = {"1": 1, "2h": 2, "2v": 2, "3v": 3, "3h": 3, "4": 4}
        required_count = count_map.get(mode, 4)

        default_path = current_paths[0] if current_paths else QDir.currentPath()
        while len(current_paths) < required_count:
            current_paths.append(default_path)

        self.panels = [FilePanelWidget(current_paths[i]) for i in range(required_count)]
        for p in self.panels:
            p.favorite_add_requested.connect(self.add_favorite)
            p.favorite_remove_requested.connect(self.remove_favorite)
            p.panel_focused.connect(self.on_panel_focused)
            p.status_updated.connect(self.update_status_bar)

        self.active_panel = self.panels[0] if self.panels else None

        while self.panels_layout.count() > 0:
            item = self.panels_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        if mode == "1":
            self.panels_layout.addWidget(self.panels[0])
        elif mode == "2h":
            self.layout_splitter = QSplitter(Qt.Vertical)
            self.layout_splitter.addWidget(self.panels[0])
            self.layout_splitter.addWidget(self.panels[1])
            self.panels_layout.addWidget(self.layout_splitter)
        elif mode == "2v":
            self.layout_splitter = QSplitter(Qt.Horizontal)
            self.layout_splitter.addWidget(self.panels[0])
            self.layout_splitter.addWidget(self.panels[1])
            self.panels_layout.addWidget(self.layout_splitter)
        elif mode == "3v":
            self.layout_splitter = QSplitter(Qt.Horizontal)
            self.layout_splitter.addWidget(self.panels[0])
            self.layout_splitter.addWidget(self.panels[1])
            self.layout_splitter.addWidget(self.panels[2])
            self.panels_layout.addWidget(self.layout_splitter)
        elif mode == "3h":
            self.layout_splitter = QSplitter(Qt.Vertical)
            self.layout_splitter.addWidget(self.panels[0])
            self.layout_splitter.addWidget(self.panels[1])
            self.layout_splitter.addWidget(self.panels[2])
            self.panels_layout.addWidget(self.layout_splitter)
        elif mode == "4":
            self.layout_v_split = QSplitter(Qt.Vertical)
            self.h_split1 = QSplitter(Qt.Horizontal)
            self.h_split2 = QSplitter(Qt.Horizontal)
            self.h_split1.addWidget(self.panels[0])
            self.h_split1.addWidget(self.panels[1])
            self.h_split2.addWidget(self.panels[2])
            self.h_split2.addWidget(self.panels[3])
            self.layout_v_split.addWidget(self.h_split1)
            self.layout_v_split.addWidget(self.h_split2)
            self.panels_layout.addWidget(self.layout_v_split)

        if splitter_state:
            try:
                if mode in ("2h", "2v", "3v", "3h") and hasattr(self, 'layout_splitter'):
                    self.layout_splitter.restoreState(splitter_state)
                elif mode == "4" and isinstance(splitter_state, list) and len(splitter_state) == 3:
                    self.layout_v_split.restoreState(splitter_state[0])
                    self.h_split1.restoreState(splitter_state[1])
                    self.h_split2.restoreState(splitter_state[2])
            except Exception:
                pass

        if self.active_panel:
            self.update_status_bar(self.active_panel)

    def preview_theme_dict(self, t):
        base = THEMES["기본 (Dark Gray)"]
        c = {k: t.get(k, base[k]) for k in base}
        font_family = self.current_font.family()
        font_size = self.current_font.pointSize()

        style = f"""
            QMainWindow, QWidget, QDialog, QScrollArea {{
                background-color: {c['bg']};
                color: {c['fg']};
                font-family: '{font_family}', sans-serif;
                font-size: {font_size}pt;
            }}
            QTreeView {{
                background-color: {c['tree_bg']};
                color: {c['fg']};
                border: 1px solid {c['border']};
                gridline-color: {c['border']};
            }}
            QTreeView::item:hover {{
                background-color: {c['tree_hover']};
            }}
            QTreeView::item:selected {{
                background-color: {c['tree_sel']};
                color: {c['tree_sel_fg']};
            }}
            QListWidget {{
                background-color: {c['list_bg']};
                color: {c['fg']};
                border: 1px solid {c['border']};
            }}
            QListWidget::item:hover {{
                background-color: {c['list_hover']};
            }}
            QListWidget::item:selected {{
                background-color: {c['list_sel']};
                color: {c['list_sel_fg']};
            }}
            QMenu {{
                background-color: {c['menu_bg']};
                color: {c['fg']};
                border: 1px solid {c['border']};
            }}
            QMenu::item {{
                padding: 5px 24px;
            }}
            QMenu::item:selected {{
                background-color: {c['menu_sel']};
            }}
            QHeaderView::section {{
                background-color: {c['header_bg']};
                color: {c['header_fg']};
                padding: 4px;
                border: 1px solid {c['border']};
            }}
            QLineEdit {{
                background-color: {c['input_bg']};
                border: 1px solid {c['border']};
                color: {c['input_fg']};
                padding: 3px;
                border-radius: 2px;
            }}
            QPushButton {{
                background-color: {c['btn_bg']};
                border: 1px solid {c['border']};
                color: {c['fg']};
                padding: 4px 8px;
                border-radius: 2px;
            }}
            QPushButton:hover {{
                background-color: {c['btn_hover']};
            }}
            QComboBox {{
                background-color: {c['input_bg']};
                border: 1px solid {c['border']};
                color: {c['input_fg']};
                padding: 3px;
            }}
            QComboBox QAbstractItemView {{
                background-color: {c['menu_bg']};
                color: {c['fg']};
                selection-background-color: {c['menu_sel']};
            }}
            QSplitter::handle {{
                background-color: {c['splitter']};
            }}
            QToolBar {{
                background-color: {c['toolbar_bg']};
                border-bottom: 1px solid {c['border']};
                spacing: 5px;
            }}
            QStatusBar {{
                background-color: {c['toolbar_bg']};
                color: {c['fg']};
                border-top: 1px solid {c['border']};
            }}
        """
        self.setStyleSheet(style)

    def apply_theme_and_font(self):
        t = THEMES.get(self.current_theme_name, THEMES["기본 (Dark Gray)"])
        self.preview_theme_dict(t)

    def change_language_by_code(self, lang_code):
        global CURRENT_LANG
        if lang_code in ('KO', 'EN', 'JA'):
            CURRENT_LANG = lang_code
            self.update_toolbar_texts()
            self.settings.setValue("lang_code", lang_code)
            self.settings.sync()

    def get_custom_themes_dict(self):
        return {
            name: colors for name, colors in THEMES.items()
            if name not in BUILTIN_THEMES or colors != BUILTIN_THEMES[name]
        }

    def save_custom_themes(self):
        custom = self.get_custom_themes_dict()
        self.settings.setValue("custom_themes", json.dumps(custom, ensure_ascii=False))
        self.settings.sync()

    def load_custom_themes(self):
        THEMES.clear()
        THEMES.update({k: v.copy() for k, v in BUILTIN_THEMES.items()})
        raw = self.settings.value("custom_themes", "", type=str)
        if not raw:
            return
        try:
            custom = json.loads(raw)
            if isinstance(custom, dict):
                for name, colors in custom.items():
                    if isinstance(colors, dict):
                        merged = BUILTIN_THEMES["기본 (Dark Gray)"].copy()
                        merged.update(colors)
                        THEMES[name] = merged
        except (ValueError, TypeError):
            pass

    def save_settings(self):
        self.save_favorites()
        self.save_custom_themes()

        self.settings.setValue("geometry", self.saveGeometry())
        self.settings.setValue("windowState", self.saveState())
        self.settings.setValue("main_splitter_state", self.main_splitter.saveState())
        
        self.settings.setValue("layout_mode", self.current_layout_type)
        self.settings.setValue("tree_visible", self.tree_widget.isVisible())
        self.settings.setValue("lang_code", CURRENT_LANG)
        self.settings.setValue("theme_name", self.current_theme_name)
        self.settings.setValue("font", self.current_font)

        mode = self.current_layout_type
        if mode in ("2h", "2v", "3v", "3h") and hasattr(self, 'layout_splitter'):
            self.settings.setValue("layout_splitter_state", self.layout_splitter.saveState())
        elif mode == "4" and hasattr(self, 'layout_v_split'):
            states = [
                self.layout_v_split.saveState(),
                self.h_split1.saveState(),
                self.h_split2.saveState()
            ]
            self.settings.setValue("layout_splitter_state", states)

        for i, panel in enumerate(self.panels):
            path = panel.model.filePath(panel.tree.rootIndex())
            self.settings.setValue(f"panel_{i}_path", path)
            col_0_width = panel.tree.header().sectionSize(0)
            self.settings.setValue(f"panel_{i}_col0_width", col_0_width)

        self.settings.sync()

    def load_settings(self):
        self.load_custom_themes()
        self.load_favorites()
        
        global CURRENT_LANG
        lang_code = self.settings.value("lang_code", type=str)
        if lang_code in ['KO', 'EN', 'JA']:
            CURRENT_LANG = lang_code

        if self.settings.contains("geometry"):
            self.restoreGeometry(self.settings.value("geometry"))
        if self.settings.contains("windowState"):
            self.restoreState(self.settings.value("windowState"))
        
        if self.settings.contains("main_splitter_state"):
            self.main_splitter.restoreState(self.settings.value("main_splitter_state"))

        tree_vis = self.settings.value("tree_visible", type=bool)
        if tree_vis is not None:
            self.tree_widget.setVisible(tree_vis)

        theme_name = self.settings.value("theme_name", type=str)
        if theme_name and theme_name in THEMES:
            self.current_theme_name = theme_name

        font = self.settings.value("font")
        if isinstance(font, QFont):
            self.current_font = font

        saved_paths = []
        for i in range(4):
            path = self.settings.value(f"panel_{i}_path", type=str)
            if path and os.path.exists(path):
                saved_paths.append(path)

        layout_mode = self.settings.value("layout_mode", type=str)
        if not layout_mode:
            layout_mode = "4"

        for i in range(self.cb_layout.count()):
            if self.cb_layout.itemData(i) == layout_mode:
                self.cb_layout.blockSignals(True)
                self.cb_layout.setCurrentIndex(i)
                self.cb_layout.blockSignals(False)
                break

        splitter_state = self.settings.value("layout_splitter_state")
        self.set_layout_mode(layout_mode, saved_paths if saved_paths else None, splitter_state)

        for i, panel in enumerate(self.panels):
            col_width = self.settings.value(f"panel_{i}_col0_width", type=int)
            if col_width:
                panel.tree.header().resizeSection(0, col_width)
                
        self.update_toolbar_texts()

    def clear_all_settings(self):
        self.settings.clear()
        THEMES.clear()
        THEMES.update({k: v.copy() for k, v in BUILTIN_THEMES.items()})
        self.current_theme_name = "기본 (Dark Gray)"
        self.current_font = QFont('Segoe UI', 10)
        global CURRENT_LANG
        CURRENT_LANG = 'KO'
        self.favorites = []
        self.refresh_favorites_view()
        self.apply_theme_and_font()
        self.resize(1200, 800)
        self.update_toolbar_texts()
        QMessageBox.information(self, tr('msg_success'), tr('msg_reset_done'))

    def export_settings(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self, tr('export_setting'), "foldernavi_settings.json", "JSON Files (*.json)"
        )
        if file_path:
            data = {
                "theme": self.current_theme_name,
                "custom_themes": self.get_custom_themes_dict(),
                "font_family": self.current_font.family(),
                "font_size": self.current_font.pointSize(),
                "favorites": self.favorites,
                "layout": self.current_layout_type,
                "lang_code": CURRENT_LANG
            }
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(data, f, ensure_ascii=False, indent=4)
                QMessageBox.information(self, tr('msg_success'), tr('msg_export_ok'))
            except Exception as e:
                QMessageBox.warning(self, tr('msg_error'), str(e))

    def import_settings(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, tr('import_setting'), "", "JSON Files (*.json)"
        )
        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                if "custom_themes" in data and isinstance(data["custom_themes"], dict):
                    for t_name, cols in data["custom_themes"].items():
                        if isinstance(cols, dict):
                            merged = BUILTIN_THEMES["기본 (Dark Gray)"].copy()
                            merged.update(cols)
                            THEMES[t_name] = merged
                    self.save_custom_themes()
                if "theme" in data and data["theme"] in THEMES:
                    self.current_theme_name = data["theme"]
                if "font_family" in data and "font_size" in data:
                    self.current_font = QFont(data["font_family"], data["font_size"])
                if "favorites" in data:
                    self.favorites = data["favorites"]
                    self.refresh_favorites_view()
                if "lang_code" in data and data["lang_code"] in ['KO', 'EN', 'JA']:
                    self.change_language_by_code(data["lang_code"])
                self.save_settings()
                self.apply_theme_and_font()
                self.update_toolbar_texts()
                QMessageBox.information(self, tr('msg_success'), tr('msg_import_ok'))
            except Exception as e:
                QMessageBox.warning(self, tr('msg_error'), str(e))

    def closeEvent(self, event):
        self.save_settings()
        super().closeEvent(event)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setOrganizationName("QDirLiteStudio")
    app.setApplicationName("QDirLiteExplorer")

    window = QDirLiteMainWindow()
    window.show()

    sys.exit(app.exec())