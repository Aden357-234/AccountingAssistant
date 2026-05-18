"""
随身记账小助手 - 单文件桌面应用
PySide6 + Excel (openpyxl) + matplotlib
"""

import sys
import os
from pathlib import Path
from datetime import date, datetime
from dataclasses import dataclass, fields

# ── matplotlib 后端必须在 import pyplot 前设置 ──
import matplotlib
matplotlib.use("Qt5Agg")

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QTabWidget,
    QVBoxLayout, QHBoxLayout, QGridLayout, QFormLayout,
    QGroupBox, QLabel, QLineEdit, QDateEdit, QComboBox,
    QDoubleSpinBox, QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QStatusBar, QAbstractItemView,
    QFrame, QSizePolicy, QSpacerItem, QDialog, QDialogButtonBox, QCalendarWidget,
)
from PySide6.QtCore import Qt, Signal, QDate, QEvent, QPoint
from PySide6.QtGui import QFont, QIcon, QColor, QPalette, QDoubleValidator

from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font as XlFont, Alignment, PatternFill
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════
# 全局配置
# ═══════════════════════════════════════════════════════════════

# 中文字体支持
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

# 数据文件路径（与程序同目录）
DATA_FILE = Path(__file__).parent / "expenses.xlsx"

# 分类与账户选项
CATEGORIES = ["餐饮", "交通", "购物", "娱乐", "人情往来", "住房", "医疗", "教育", "其他"]
ACCOUNTS = ["微信", "支付宝", "银行卡", "现金", "信用卡"]

# ═══════════════════════════════════════════════════════════════
# 马卡龙配色常量
# ═══════════════════════════════════════════════════════════════
MACARON = {
    "bg_main":        "#FFF5F0",
    "bg_white":       "#FFFFFF",
    "tab_selected":   "#FFB5C2",
    "tab_unselected": "#FDE2E7",
    "btn_primary":    "#FFB5C2",
    "btn_primary_h":  "#FF99AA",
    "btn_primary_p":  "#E88899",
    "btn_secondary":  "#C9E4DE",
    "btn_secondary_h":"#B5D8CC",
    "btn_danger":     "#FF8A80",
    "btn_danger_h":   "#FF5252",
    "input_border":   "#E8D5D0",
    "input_focus":    "#FFB5C2",
    "header_bg":      "#FFE0E5",
    "row_alt":        "#FFF5F7",
    "row_selected":   "#FFD1DC",
    "text_primary":   "#5D5C61",
    "text_secondary": "#9A8F94",
    "divider":        "#F0E0DD",
    "scrollbar":      "#FFD1DC",
    "chart_line1":    "#FFB5C2",
    "chart_line2":    "#A7D8DE",
    "chart_fill":     "#FFB5C2",
    "status_bar":     "#FFE0E5",
}

# ═══════════════════════════════════════════════════════════════
# QSS 样式表
# ═══════════════════════════════════════════════════════════════
STYLESHEET = f"""
QMainWindow {{
    background-color: {MACARON['bg_main']};
}}
QTabWidget::pane {{
    background-color: {MACARON['bg_white']};
    border: 1px solid {MACARON['divider']};
    border-radius: 10px;
    padding: 16px;
}}
QTabBar::tab {{
    background-color: {MACARON['tab_unselected']};
    color: {MACARON['text_primary']};
    padding: 10px 28px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 3px;
    font-size: 13px;
}}
QTabBar::tab:selected {{
    background-color: {MACARON['tab_selected']};
    color: #FFFFFF;
    font-weight: bold;
}}
QTabBar::tab:hover:!selected {{
    background-color: {MACARON['row_selected']};
}}
QGroupBox {{
    font-size: 14px;
    font-weight: bold;
    color: {MACARON['text_primary']};
    border: 1px solid {MACARON['divider']};
    border-radius: 10px;
    margin-top: 14px;
    padding: 24px 20px 16px 20px;
    background-color: {MACARON['bg_white']};
}}
QGroupBox::title {{
    subcontrol-origin: margin;
    left: 16px;
    padding: 0 8px;
    color: {MACARON['text_primary']};
}}
QLabel {{
    color: {MACARON['text_primary']};
    font-size: 13px;
}}
QLineEdit::placeholder {{
    color: {MACARON['text_secondary']};
}}
QLineEdit, QDateEdit, QComboBox, QDoubleSpinBox {{
    background-color: {MACARON['bg_white']};
    border: 1.5px solid {MACARON['input_border']};
    border-radius: 8px;
    padding: 7px 12px;
    color: {MACARON['text_primary']};
    font-size: 13px;
    min-height: 20px;
}}
QLineEdit:focus, QDateEdit:focus, QComboBox:focus, QDoubleSpinBox:focus {{
    border: 1.5px solid {MACARON['input_focus']};
}}
QComboBox::drop-down {{
    border: none;
    padding-right: 8px;
}}
QComboBox QAbstractItemView {{
    background-color: {MACARON['bg_white']};
    selection-background-color: {MACARON['row_selected']};
    color: {MACARON['text_primary']};
    border: 1px solid {MACARON['divider']};
    border-radius: 4px;
    outline: none;
}}
QComboBox QAbstractItemView::item {{
    padding: 6px 12px;
}}
QComboBox QAbstractItemView::item:hover {{
    background-color: {MACARON['row_selected']};
    color: {MACARON['text_primary']};
}}
QComboBox QAbstractItemView::item:selected {{
    background-color: {MACARON['btn_primary']};
    color: #FFFFFF;
}}
QPushButton {{
    border: none;
    border-radius: 8px;
    padding: 8px 22px;
    font-size: 13px;
    font-weight: 500;
}}
QPushButton:hover {{
    cursor: pointer;
}}
QPushButton[cssClass="primary"] {{
    background-color: {MACARON['btn_primary']};
    color: #FFFFFF;
}}
QPushButton[cssClass="primary"]:hover {{
    background-color: {MACARON['btn_primary_h']};
}}
QPushButton[cssClass="primary"]:pressed {{
    background-color: {MACARON['btn_primary_p']};
}}
QPushButton[cssClass="secondary"] {{
    background-color: {MACARON['btn_secondary']};
    color: {MACARON['text_primary']};
}}
QPushButton[cssClass="secondary"]:hover {{
    background-color: {MACARON['btn_secondary_h']};
}}
QPushButton[cssClass="danger"] {{
    background-color: {MACARON['btn_danger']};
    color: #FFFFFF;
    padding: 4px 12px;
    font-size: 12px;
}}
QPushButton[cssClass="danger"]:hover {{
    background-color: {MACARON['btn_danger_h']};
}}
QPushButton[cssClass="chart-toggle"] {{
    background-color: transparent;
    color: {MACARON['text_primary']};
    border: 1.5px solid {MACARON['btn_primary']};
    border-radius: 14px;
    padding: 5px 16px;
    font-size: 12px;
}}
QPushButton[cssClass="chart-toggle"]:hover {{
    background-color: {MACARON['tab_unselected']};
}}
QPushButton[cssClass="chart-toggle"][active="true"] {{
    background-color: {MACARON['btn_primary']};
    color: #FFFFFF;
}}
QTableWidget {{
    background-color: {MACARON['bg_white']};
    alternate-background-color: {MACARON['row_alt']};
    gridline-color: {MACARON['divider']};
    border: 1px solid {MACARON['divider']};
    border-radius: 8px;
    font-size: 13px;
    color: {MACARON['text_primary']};
}}
QTableWidget::item {{
    padding: 6px 10px;
}}
QTableWidget::item:selected {{
    background-color: {MACARON['row_selected']};
    color: {MACARON['text_primary']};
}}
QHeaderView::section {{
    background-color: {MACARON['header_bg']};
    color: {MACARON['text_primary']};
    padding: 8px 10px;
    border: none;
    border-bottom: 2px solid {MACARON['divider']};
    font-weight: bold;
    font-size: 13px;
}}
QScrollBar:vertical {{
    background: {MACARON['bg_main']};
    width: 8px;
    border-radius: 4px;
}}
QScrollBar::handle:vertical {{
    background: {MACARON['scrollbar']};
    border-radius: 4px;
    min-height: 30px;
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0;
}}
QScrollBar:horizontal {{
    background: {MACARON['bg_main']};
    height: 8px;
    border-radius: 4px;
}}
QScrollBar::handle:horizontal {{
    background: {MACARON['scrollbar']};
    border-radius: 4px;
    min-width: 30px;
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
    width: 0;
}}
QStatusBar {{
    background-color: {MACARON['status_bar']};
    color: {MACARON['text_primary']};
    font-size: 12px;
    padding: 4px 12px;
}}
QDateEdit::drop-down {{
    border: none;
    padding-right: 4px;
}}
QDialog {{
    background-color: {MACARON['bg_white']};
    border: 2px solid {MACARON['divider']};
    border-radius: 12px;
}}
QDoubleSpinBox::up-button, QDoubleSpinBox::down-button {{
    border: none;
    background: transparent;
}}
"""

# ═══════════════════════════════════════════════════════════════
# 数据模型
# ═══════════════════════════════════════════════════════════════

@dataclass
class ExpenseRecord:
    """单条账单记录"""
    date: date
    amount: float
    category: str
    account: str
    note: str = ""

    def to_row(self) -> list:
        return [
            self.date.strftime("%Y-%m-%d"),
            self.amount,
            self.category,
            self.account,
            self.note or "-",
        ]

    @classmethod
    def from_row(cls, row: tuple) -> "ExpenseRecord":
        """从 Excel 行数据构建记录（兼容多种日期格式）"""
        date_val = row[0]
        if isinstance(date_val, str):
            date_val = datetime.strptime(date_val, "%Y-%m-%d").date()
        elif isinstance(date_val, datetime):
            date_val = date_val.date()
        return cls(
            date=date_val,
            amount=round(float(row[1]), 2),
            category=str(row[2]),
            account=str(row[3]),
            note=str(row[4]) if row[4] and str(row[4]) != "-" else "",
        )


# ═══════════════════════════════════════════════════════════════
# 数据管理层 - Excel I/O
# ═══════════════════════════════════════════════════════════════

class ExpenseManager:
    """管理账单数据的 Excel 读写"""

    HEADERS = ["日期", "金额", "分类", "账户", "备注"]

    def __init__(self, filepath: Path = DATA_FILE):
        self.filepath = filepath
        self._ensure_file()

    def _ensure_file(self):
        """本地没有 Excel 文件时自动创建，写入带样式的表头"""
        if not self.filepath.exists():
            wb = Workbook()
            ws = wb.active
            ws.title = "账单"

            # 表头样式
            header_font = XlFont(name="Microsoft YaHei", bold=True, color="5D5C61", size=11)
            header_fill = PatternFill(start_color="FFE0E5", end_color="FFE0E5", fill_type="solid")
            header_align = Alignment(horizontal="center", vertical="center")

            for col_idx, header in enumerate(self.HEADERS, 1):
                cell = ws.cell(row=1, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align

            # 设置列宽
            col_widths = {"A": 14, "B": 12, "C": 12, "D": 14, "E": 32}
            for col_letter, width in col_widths.items():
                ws.column_dimensions[col_letter].width = width

            # 冻结表头行
            ws.freeze_panes = "A2"

            wb.save(self.filepath)

    def add_record(self, record: ExpenseRecord):
        """追加一条账单记录到 Excel（立即落盘）"""
        wb = load_workbook(self.filepath)
        ws = wb["账单"]
        ws.append(record.to_row())
        wb.save(self.filepath)

    def get_all_records(self, start_date: date = None, end_date: date = None) -> list[ExpenseRecord]:
        """读取全部账目，支持按日期范围筛选，返回按日期倒序排列"""
        if not self.filepath.exists():
            return []
        wb = load_workbook(self.filepath, data_only=True)
        ws = wb["账单"]
        records = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:  # 跳过空行
                continue
            try:
                record = ExpenseRecord.from_row(row)
            except (ValueError, TypeError, IndexError):
                continue  # 跳过损坏行
            if start_date and record.date < start_date:
                continue
            if end_date and record.date > end_date:
                continue
            records.append(record)
        wb.close()
        # 按日期倒序，最近的在最前
        records.sort(key=lambda r: r.date, reverse=True)
        return records

    def delete_record(self, excel_row: int):
        """按 Excel 行号删除记录（1-based，数据从第2行开始）"""
        wb = load_workbook(self.filepath)
        ws = wb["账单"]
        ws.delete_rows(excel_row)
        wb.save(self.filepath)

    def get_daily_stats(self, year: int, month: int) -> dict:
        """按日汇总指定年月的消费总额，返回 {日: 总额}"""
        records = self.get_all_records()
        daily = {}
        for r in records:
            if r.date.year == year and r.date.month == month:
                day = r.date.day
                daily[day] = daily.get(day, 0) + r.amount
        return dict(sorted(daily.items()))

    def get_monthly_stats(self) -> dict:
        """按月汇总全部消费总额，返回 {年月字符串: 总额}"""
        records = self.get_all_records()
        monthly = {}
        for r in records:
            key = r.date.strftime("%Y-%m")
            monthly[key] = monthly.get(key, 0) + r.amount
        # 返回排序后的结果
        return dict(sorted(monthly.items()))

    def get_available_months(self) -> list[tuple[int, int]]:
        """获取所有有记录的月份，返回 [(year, month), ...] 按时间倒序"""
        records = self.get_all_records()
        months = set()
        for r in records:
            months.add((r.date.year, r.date.month))
        return sorted(months, reverse=True)


# ═══════════════════════════════════════════════════════════════
# 标签页 1：记账表单
# ═══════════════════════════════════════════════════════════════

def show_styled_dialog(parent, title, message, icon_type="info"):
    """自定义美化弹窗，替代原生 QMessageBox"""
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(380)
    dialog.setStyleSheet(f"""
        QDialog {{
            background-color: {MACARON['bg_white']};
            border: 2px solid {MACARON['divider']};
            border-radius: 14px;
        }}
    """)

    layout = QVBoxLayout(dialog)
    layout.setSpacing(16)
    layout.setContentsMargins(28, 24, 28, 20)

    # 图标 + 消息
    content = QHBoxLayout()
    content.setSpacing(14)

    icon_label = QLabel()
    icon_map = {
        "info": "✅",
        "warn": "⚠️",
        "error": "❌",
    }
    icon_label.setText(icon_map.get(icon_type, "✅"))
    icon_label.setStyleSheet("font-size: 32px;")
    icon_label.setFixedWidth(44)
    content.addWidget(icon_label)

    msg_label = QLabel(message)
    msg_label.setWordWrap(True)
    msg_label.setStyleSheet(f"color: {MACARON['text_primary']}; font-size: 14px; line-height: 1.6;")
    content.addWidget(msg_label)
    layout.addLayout(content)

    # 按钮
    btn_box = QDialogButtonBox()
    ok_btn = QPushButton("确定")
    ok_btn.setProperty("cssClass", "primary")
    ok_btn.setCursor(Qt.PointingHandCursor)
    ok_btn.setMinimumWidth(90)
    ok_btn.clicked.connect(dialog.accept)
    btn_box.addButton(ok_btn, QDialogButtonBox.AcceptRole)
    layout.addWidget(btn_box, alignment=Qt.AlignCenter)

    dialog.setLayout(layout)
    dialog.exec()


class ExpenseForm(QGroupBox):
    """记账录入表单"""

    # 保存成功后发射信号，通知其他组件刷新
    record_saved = Signal()

    def __init__(self, manager: ExpenseManager, parent=None):
        super().__init__("新增账单", parent)
        self.manager = manager
        self._build_ui()

    def _build_ui(self):
        form = QFormLayout(self)
        form.setSpacing(14)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        # ── 日期（带日历按钮） ──
        date_layout = QHBoxLayout()
        date_layout.setSpacing(6)

        self.date_edit = QDateEdit(QDate.currentDate())
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setMaximumDate(QDate.currentDate())
        self.date_edit.setDisplayFormat("yyyy-MM-dd")
        self.date_edit.setMinimumWidth(160)
        date_layout.addWidget(self.date_edit)

        self.calendar_btn = QPushButton("📅 选择日期")
        self.calendar_btn.setProperty("cssClass", "secondary")
        self.calendar_btn.setCursor(Qt.PointingHandCursor)
        self.calendar_btn.setFixedHeight(36)
        self.calendar_btn.setToolTip("点击弹出日历选择日期")
        self.calendar_btn.clicked.connect(self._show_calendar_popup)
        date_layout.addWidget(self.calendar_btn)

        date_layout.addStretch()
        form.addRow("📅 日期：", date_layout)

        # ── 金额（QLineEdit + 数字校验器，点击清空方便输入） ──
        self.amount_edit = QLineEdit()
        self.amount_edit.setPlaceholderText("¥ 0.00")
        self.amount_edit.setMinimumWidth(200)
        self.amount_edit.setMaxLength(10)
        # 只允许数字和小数点
        validator = QDoubleValidator(0.01, 99999.99, 2)
        validator.setNotation(QDoubleValidator.StandardNotation)
        self.amount_edit.setValidator(validator)
        self.amount_edit.installEventFilter(self)
        form.addRow("💰 金额：", self.amount_edit)

        # ── 分类 ──
        self.category_combo = QComboBox()
        self.category_combo.addItems(CATEGORIES)
        form.addRow("📂 分类：", self.category_combo)

        # ── 账户 ──
        self.account_combo = QComboBox()
        self.account_combo.addItems(ACCOUNTS)
        form.addRow("🏦 账户：", self.account_combo)

        # ── 备注 ──
        self.note_edit = QLineEdit()
        self.note_edit.setPlaceholderText("选填，如：午餐外卖")
        self.note_edit.setMaxLength(100)
        form.addRow("📝 备注：", self.note_edit)

        # ── 按钮行 ──
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()

        self.clear_btn = QPushButton("清空")
        self.clear_btn.setProperty("cssClass", "secondary")
        self.clear_btn.setCursor(Qt.PointingHandCursor)
        self.clear_btn.clicked.connect(self._on_clear)
        btn_layout.addWidget(self.clear_btn)

        self.save_btn = QPushButton("保存")
        self.save_btn.setProperty("cssClass", "primary")
        self.save_btn.setCursor(Qt.PointingHandCursor)
        self.save_btn.setMinimumWidth(100)
        self.save_btn.clicked.connect(self._on_save)
        btn_layout.addWidget(self.save_btn)

        form.addRow("", btn_layout)

    def eventFilter(self, obj, event):
        """事件过滤器：金额输入框获得焦点时自动清空，方便用户直接输入"""
        if obj == self.amount_edit and event.type() == QEvent.FocusIn:
            self.amount_edit.clear()
        return super().eventFilter(obj, event)

    def _show_calendar_popup(self):
        """点击日历按钮时弹出日历下拉框"""
        # 使用 QCalendarWidget 在按钮旁边弹出一个小日历
        popup = QDialog(self)
        popup.setWindowFlags(Qt.Popup | Qt.FramelessWindowHint)
        popup.setStyleSheet(f"""
            QDialog {{
                background-color: {MACARON['bg_white']};
                border: 2px solid {MACARON['input_focus']};
                border-radius: 10px;
            }}
            QCalendarWidget {{
                background-color: {MACARON['bg_white']};
                color: {MACARON['text_primary']};
                font-size: 13px;
            }}
            QCalendarWidget QToolButton {{
                color: {MACARON['text_primary']};
                background-color: transparent;
                border: none;
                border-radius: 6px;
                padding: 4px 8px;
                font-size: 13px;
            }}
            QCalendarWidget QToolButton:hover {{
                background-color: {MACARON['tab_unselected']};
            }}
            QCalendarWidget QMenu {{
                background-color: {MACARON['bg_white']};
            }}
            QCalendarWidget QSpinBox {{
                background-color: {MACARON['bg_white']};
                border: 1px solid {MACARON['input_border']};
                border-radius: 4px;
                padding: 3px;
            }}
            QCalendarWidget QTableView {{
                selection-background-color: {MACARON['row_selected']};
                selection-color: {MACARON['text_primary']};
                outline: none;
            }}
            QCalendarWidget QTableView::item:hover {{
                background-color: {MACARON['row_selected']};
                color: {MACARON['text_primary']};
            }}
        """)

        layout = QVBoxLayout(popup)
        layout.setContentsMargins(8, 8, 8, 8)

        cal = QCalendarWidget()
        cal.setSelectedDate(self.date_edit.date())
        cal.setMaximumDate(QDate.currentDate())
        cal.setGridVisible(True)
        cal.setFirstDayOfWeek(Qt.Monday)
        cal.clicked.connect(lambda qdate: self._on_calendar_selected(qdate, popup))
        layout.addWidget(cal)

        # 定位在按钮下方
        btn_pos = self.calendar_btn.mapToGlobal(QPoint(0, self.calendar_btn.height()))
        popup.move(btn_pos)
        popup.exec()

    def _on_calendar_selected(self, qdate, popup):
        """日历日期被选中时更新日期控件并关闭弹窗"""
        self.date_edit.setDate(qdate)
        popup.accept()

    def _validate(self) -> tuple:
        """校验表单数据，返回 (是否通过, 错误信息)"""
        amount_text = self.amount_edit.text().strip()
        if not amount_text:
            return False, "请输入金额"
        try:
            amount = float(amount_text)
        except ValueError:
            return False, "金额格式不正确，请输入有效数字"
        if amount <= 0:
            return False, "金额必须大于 0"
        if amount > 99999:
            return False, "单笔金额不能超过 ¥99,999"
        if self.date_edit.date().toPython() > date.today():
            return False, "日期不能超过今天"
        return True, ""

    def _on_save(self):
        """保存按钮点击：校验 → 写 Excel → 发信号 → 清空表单"""
        ok, msg = self._validate()
        if not ok:
            show_styled_dialog(self, "校验失败", msg, "warn")
            return

        record = ExpenseRecord(
            date=self.date_edit.date().toPython(),
            amount=round(float(self.amount_edit.text().strip()), 2),
            category=self.category_combo.currentText(),
            account=self.account_combo.currentText(),
            note=self.note_edit.text().strip(),
        )

        try:
            self.manager.add_record(record)
        except Exception as e:
            show_styled_dialog(self, "保存失败", f"写入数据时出错：\n{e}", "error")
            return

        self.record_saved.emit()

        # 清空表单（保留日期为当天）
        self._on_clear()
        show_styled_dialog(self, "保存成功", "账单已保存！", "info")

    def _on_clear(self):
        """清空表单输入"""
        self.date_edit.setDate(QDate.currentDate())
        self.amount_edit.clear()
        self.amount_edit.setPlaceholderText("¥ 0.00")
        self.category_combo.setCurrentIndex(0)
        self.account_combo.setCurrentIndex(0)
        self.note_edit.clear()


# ═══════════════════════════════════════════════════════════════
# 标签页 2：历史账单表格
# ═══════════════════════════════════════════════════════════════

class ExpenseTable(QWidget):
    """历史账单列表，表格展示 + 删除功能"""

    def __init__(self, manager: ExpenseManager, parent=None):
        super().__init__(parent)
        self.manager = manager
        self._build_ui()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(12)

        # ── 顶栏：日期筛选 + 统计 ──
        top_bar = QHBoxLayout()

        top_bar.addWidget(QLabel("从："))
        self.start_date = QDateEdit(QDate.currentDate().addMonths(-1))
        self.start_date.setCalendarPopup(True)
        self.start_date.setDisplayFormat("yyyy-MM-dd")
        self.start_date.setMaximumDate(QDate.currentDate())
        top_bar.addWidget(self.start_date)

        self.start_cal_btn = QPushButton("📅")
        self.start_cal_btn.setProperty("cssClass", "secondary")
        self.start_cal_btn.setCursor(Qt.PointingHandCursor)
        self.start_cal_btn.setFixedSize(34, 34)
        self.start_cal_btn.setToolTip("选择开始日期")
        self.start_cal_btn.clicked.connect(lambda: self._show_calendar_for(self.start_date, self.start_cal_btn))
        top_bar.addWidget(self.start_cal_btn)

        top_bar.addWidget(QLabel("至："))
        self.end_date = QDateEdit(QDate.currentDate())
        self.end_date.setCalendarPopup(True)
        self.end_date.setDisplayFormat("yyyy-MM-dd")
        self.end_date.setMaximumDate(QDate.currentDate())
        top_bar.addWidget(self.end_date)

        self.end_cal_btn = QPushButton("📅")
        self.end_cal_btn.setProperty("cssClass", "secondary")
        self.end_cal_btn.setCursor(Qt.PointingHandCursor)
        self.end_cal_btn.setFixedSize(34, 34)
        self.end_cal_btn.setToolTip("选择结束日期")
        self.end_cal_btn.clicked.connect(lambda: self._show_calendar_for(self.end_date, self.end_cal_btn))
        top_bar.addWidget(self.end_cal_btn)

        self.filter_btn = QPushButton("🔍 筛选")
        self.filter_btn.setProperty("cssClass", "secondary")
        self.filter_btn.setCursor(Qt.PointingHandCursor)
        self.filter_btn.clicked.connect(self.refresh)
        top_bar.addWidget(self.filter_btn)

        self.show_all_btn = QPushButton("📋 全部")
        self.show_all_btn.setProperty("cssClass", "secondary")
        self.show_all_btn.setCursor(Qt.PointingHandCursor)
        self.show_all_btn.clicked.connect(self._show_all)
        top_bar.addWidget(self.show_all_btn)

        top_bar.addStretch()

        self.summary_label = QLabel("共 0 条记录，合计 ¥0.00")
        self.summary_label.setStyleSheet(f"color: {MACARON['text_secondary']}; font-size: 13px;")
        top_bar.addWidget(self.summary_label)

        layout.addLayout(top_bar)

        # ── 表格 ──
        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels(["", "日期", "金额", "分类", "账户", "备注"])
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)  # 禁止编辑
        self.table.verticalHeader().setVisible(False)
        self.table.setColumnHidden(0, True)  # 隐藏 Excel 行号列

        # 列宽调整
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)  # 日期
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)  # 金额
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)  # 分类
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)  # 账户
        header.setSectionResizeMode(5, QHeaderView.Stretch)           # 备注

        layout.addWidget(self.table)

    def _show_calendar_for(self, date_edit, anchor_btn):
        """为账单页日期筛选弹出日历选择器"""
        popup = QDialog(self)
        popup.setWindowFlags(Qt.Popup | Qt.FramelessWindowHint)
        popup.setStyleSheet(f"""
            QDialog {{
                background-color: {MACARON['bg_white']};
                border: 2px solid {MACARON['input_focus']};
                border-radius: 10px;
            }}
            QCalendarWidget {{
                background-color: {MACARON['bg_white']};
                color: {MACARON['text_primary']};
                font-size: 13px;
            }}
            QCalendarWidget QToolButton {{
                color: {MACARON['text_primary']};
                background-color: transparent;
                border: none;
                border-radius: 6px;
                padding: 4px 8px;
            }}
            QCalendarWidget QToolButton:hover {{
                background-color: {MACARON['tab_unselected']};
            }}
            QCalendarWidget QTableView {{
                selection-background-color: {MACARON['row_selected']};
                selection-color: {MACARON['text_primary']};
                outline: none;
            }}
            QCalendarWidget QTableView::item:hover {{
                background-color: {MACARON['row_selected']};
                color: {MACARON['text_primary']};
            }}
        """)

        layout = QVBoxLayout(popup)
        layout.setContentsMargins(8, 8, 8, 8)

        cal = QCalendarWidget()
        cal.setSelectedDate(date_edit.date())
        cal.setMaximumDate(QDate.currentDate())
        cal.setGridVisible(True)
        cal.setFirstDayOfWeek(Qt.Monday)
        cal.clicked.connect(lambda qd: (date_edit.setDate(qd), popup.accept()))
        layout.addWidget(cal)

        btn_pos = anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height()))
        popup.move(btn_pos)
        popup.exec()

    def refresh(self):
        """重新从 Excel 加载数据并更新表格"""
        start = self.start_date.date().toPython() if self.start_date else None
        end = self.end_date.date().toPython() if self.end_date else None
        records = self.manager.get_all_records(start, end)

        self.table.setRowCount(len(records))
        total = 0.0

        for i, record in enumerate(records):
            # 隐藏列：Excel 行号（用于删除定位，**必须动态计算**）
            all_records = self.manager.get_all_records()
            excel_row = self._find_excel_row(record)

            row_idx_item = QTableWidgetItem(str(excel_row))
            self.table.setItem(i, 0, row_idx_item)

            # 可见列
            self.table.setItem(i, 1, QTableWidgetItem(record.date.strftime("%Y-%m-%d")))

            amount_str = f"¥{record.amount:,.2f}"
            amount_item = QTableWidgetItem(amount_str)
            amount_item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            self.table.setItem(i, 2, amount_item)

            self.table.setItem(i, 3, QTableWidgetItem(record.category))
            self.table.setItem(i, 4, QTableWidgetItem(record.account))
            self.table.setItem(i, 5, QTableWidgetItem(record.note if record.note else "-"))

            # 行颜色：金额大的用浅色标记
            if record.amount >= 500:
                for col in range(1, 6):
                    item = self.table.item(i, col)
                    if item:
                        item.setForeground(QColor("#E06070"))

            total += record.amount

        # 更新统计标签
        self.summary_label.setText(
            f"共 {len(records)} 条记录，合计 ¥{total:,.2f}"
        )

        # 删除列
        self.table.setColumnCount(7)
        self.table.setHorizontalHeaderLabels(["", "日期", "金额", "分类", "账户", "备注", "操作"])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(6, QHeaderView.ResizeToContents)

        for i in range(self.table.rowCount()):
            delete_btn = QPushButton("🗑 删除")
            delete_btn.setProperty("cssClass", "danger")
            delete_btn.setCursor(Qt.PointingHandCursor)
            delete_btn.setToolTip("删除此条记录")
            excel_row = int(self.table.item(i, 0).text())
            delete_btn.clicked.connect(lambda checked, r=excel_row: self._on_delete(r))
            self.table.setCellWidget(i, 6, delete_btn)

    def _find_excel_row(self, target: ExpenseRecord) -> int:
        """在 Excel 中查找匹配记录的行号（1-based）"""
        if not self.manager.filepath.exists():
            return -1
        wb = load_workbook(self.manager.filepath, data_only=True)
        ws = wb["账单"]
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if row[0] is None:
                continue
            try:
                r = ExpenseRecord.from_row(row)
            except (ValueError, TypeError, IndexError):
                continue
            if (r.date == target.date and r.amount == target.amount
                    and r.category == target.category and r.account == target.account
                    and r.note == target.note):
                wb.close()
                return row_idx
        wb.close()
        return -1

    def _on_delete(self, excel_row: int):
        """删除按钮点击：确认后删除并刷新"""
        reply = QMessageBox.question(
            self, "确认删除",
            "确定要删除这条账单记录吗？\n此操作不可恢复。",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if reply == QMessageBox.Yes:
            try:
                self.manager.delete_record(excel_row)
                self.refresh()
            except Exception as e:
                QMessageBox.critical(self, "删除失败", f"删除时出错：\n{e}")

    def _show_all(self):
        """显示全部记录"""
        self.start_date.setDate(QDate(2020, 1, 1))
        self.end_date.setDate(QDate.currentDate())
        self.refresh()


# ═══════════════════════════════════════════════════════════════
# 标签页 3：消费趋势图表
# ═══════════════════════════════════════════════════════════════

class ChartWidget(QWidget):
    """matplotlib 折线图，嵌入 PySide6，支持按日/按月切换"""

    def __init__(self, manager: ExpenseManager, parent=None):
        super().__init__(parent)
        self.manager = manager
        self.current_view = "daily"  # "daily" 或 "monthly"
        self.current_month = date.today().month
        self.current_year = date.today().year
        self._build_ui()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)

        # ── 控制栏第一行：统计模式切换 + 日期筛选 ──
        ctrl_row1 = QHBoxLayout()

        self.daily_btn = QPushButton("按日统计")
        self.daily_btn.setProperty("cssClass", "chart-toggle")
        self.daily_btn.setProperty("active", "true")
        self.daily_btn.setCursor(Qt.PointingHandCursor)
        self.daily_btn.clicked.connect(lambda: self._switch_view("daily"))
        ctrl_row1.addWidget(self.daily_btn)

        self.monthly_btn = QPushButton("按月统计")
        self.monthly_btn.setProperty("cssClass", "chart-toggle")
        self.monthly_btn.setProperty("active", "false")
        self.monthly_btn.setCursor(Qt.PointingHandCursor)
        self.monthly_btn.clicked.connect(lambda: self._switch_view("monthly"))
        ctrl_row1.addWidget(self.monthly_btn)

        ctrl_row1.addSpacing(20)
        ctrl_row1.addWidget(QLabel("从："))
        self.chart_start_date = QDateEdit(QDate.currentDate().addMonths(-3))
        self.chart_start_date.setCalendarPopup(True)
        self.chart_start_date.setDisplayFormat("yyyy-MM-dd")
        self.chart_start_date.setMaximumDate(QDate.currentDate())
        ctrl_row1.addWidget(self.chart_start_date)

        self.chart_start_cal = QPushButton("📅")
        self.chart_start_cal.setProperty("cssClass", "secondary")
        self.chart_start_cal.setCursor(Qt.PointingHandCursor)
        self.chart_start_cal.setFixedSize(34, 34)
        self.chart_start_cal.clicked.connect(lambda: self._show_calendar_for(self.chart_start_date, self.chart_start_cal))
        ctrl_row1.addWidget(self.chart_start_cal)

        ctrl_row1.addWidget(QLabel("至："))
        self.chart_end_date = QDateEdit(QDate.currentDate())
        self.chart_end_date.setCalendarPopup(True)
        self.chart_end_date.setDisplayFormat("yyyy-MM-dd")
        self.chart_end_date.setMaximumDate(QDate.currentDate())
        ctrl_row1.addWidget(self.chart_end_date)

        self.chart_end_cal = QPushButton("📅")
        self.chart_end_cal.setProperty("cssClass", "secondary")
        self.chart_end_cal.setCursor(Qt.PointingHandCursor)
        self.chart_end_cal.setFixedSize(34, 34)
        self.chart_end_cal.clicked.connect(lambda: self._show_calendar_for(self.chart_end_date, self.chart_end_cal))
        ctrl_row1.addWidget(self.chart_end_cal)

        self.chart_filter_btn = QPushButton("🔍 刷新")
        self.chart_filter_btn.setProperty("cssClass", "secondary")
        self.chart_filter_btn.setCursor(Qt.PointingHandCursor)
        self.chart_filter_btn.clicked.connect(self.refresh)
        ctrl_row1.addWidget(self.chart_filter_btn)

        self.chart_all_btn = QPushButton("📋 全部")
        self.chart_all_btn.setProperty("cssClass", "secondary")
        self.chart_all_btn.setCursor(Qt.PointingHandCursor)
        self.chart_all_btn.clicked.connect(self._show_all_dates)
        ctrl_row1.addWidget(self.chart_all_btn)

        ctrl_row1.addStretch()
        layout.addLayout(ctrl_row1)

        # ── matplotlib 画布 ──
        self.figure = Figure(figsize=(9, 4.5), dpi=100)
        self.figure.set_facecolor("#FFFFFF")
        self.canvas = FigureCanvas(self.figure)
        self.ax = self.figure.add_subplot(111)

        # 图表标题字体
        self.title_font = {
            "fontsize": 14, "fontweight": "bold",
            "color": MACARON["text_primary"], "pad": 12,
        }

        layout.addWidget(self.canvas)

        # ── 底部汇总 ──
        self.stats_label = QLabel("")
        self.stats_label.setStyleSheet(
            f"color: {MACARON['text_secondary']}; font-size: 13px; padding: 4px 0;"
        )
        self.stats_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.stats_label)

    def _show_calendar_for(self, date_edit, anchor_btn):
        """为趋势页日期筛选弹出日历选择器"""
        popup = QDialog(self)
        popup.setWindowFlags(Qt.Popup | Qt.FramelessWindowHint)
        popup.setStyleSheet(f"""
            QDialog {{
                background-color: {MACARON['bg_white']};
                border: 2px solid {MACARON['input_focus']};
                border-radius: 10px;
            }}
            QCalendarWidget {{
                background-color: {MACARON['bg_white']};
                color: {MACARON['text_primary']};
                font-size: 13px;
            }}
            QCalendarWidget QToolButton {{
                color: {MACARON['text_primary']};
                background-color: transparent;
                border: none;
                border-radius: 6px;
                padding: 4px 8px;
            }}
            QCalendarWidget QToolButton:hover {{
                background-color: {MACARON['tab_unselected']};
            }}
            QCalendarWidget QTableView {{
                selection-background-color: {MACARON['row_selected']};
                selection-color: {MACARON['text_primary']};
                outline: none;
            }}
            QCalendarWidget QTableView::item:hover {{
                background-color: {MACARON['row_selected']};
                color: {MACARON['text_primary']};
            }}
        """)

        layout = QVBoxLayout(popup)
        layout.setContentsMargins(8, 8, 8, 8)

        cal = QCalendarWidget()
        cal.setSelectedDate(date_edit.date())
        cal.setMaximumDate(QDate.currentDate())
        cal.setGridVisible(True)
        cal.setFirstDayOfWeek(Qt.Monday)
        cal.clicked.connect(lambda qd: (date_edit.setDate(qd), popup.accept()))
        layout.addWidget(cal)

        btn_pos = anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height()))
        popup.move(btn_pos)
        popup.exec()

    def _show_all_dates(self):
        """图表日期范围重置为全部"""
        self.chart_start_date.setDate(QDate(2020, 1, 1))
        self.chart_end_date.setDate(QDate.currentDate())
        self.refresh()

    def _get_date_range(self):
        """获取当前图表日期范围"""
        return (
            self.chart_start_date.date().toPython(),
            self.chart_end_date.date().toPython(),
        )

    def _switch_view(self, mode: str):
        """切换按日/按月视图并刷新高亮状态"""
        self.current_view = mode
        is_daily = mode == "daily"

        self.daily_btn.setProperty("active", "true" if is_daily else "false")
        self.monthly_btn.setProperty("active", "true" if not is_daily else "false")

        self.daily_btn.style().unpolish(self.daily_btn)
        self.daily_btn.style().polish(self.daily_btn)
        self.monthly_btn.style().unpolish(self.monthly_btn)
        self.monthly_btn.style().polish(self.monthly_btn)

        self.refresh()

    def refresh(self):
        """重绘图表"""
        self.ax.clear()

        if self.current_view == "daily":
            self._draw_daily()
        else:
            self._draw_monthly()

        self.canvas.draw()

    def _draw_daily(self):
        """绘制按日消费趋势折线图（按日期范围筛选）"""
        start, end = self._get_date_range()

        # 从指定日期范围内获取记录并按日汇总
        records = self.manager.get_all_records(start, end)
        daily_stats = {}
        for r in records:
            day_key = r.date
            daily_stats[day_key] = daily_stats.get(day_key, 0) + r.amount
        daily_stats = dict(sorted(daily_stats.items()))

        if not daily_stats:
            self.ax.text(0.5, 0.5, "所选范围内暂无数据",
                         transform=self.ax.transAxes, ha="center", va="center",
                         fontsize=14, color=MACARON["text_secondary"])
            self.stats_label.setText("暂无消费记录")
            self.figure.tight_layout()
            return

        days = list(daily_stats.keys())
        amounts = list(daily_stats.values())

        # 折线 + 填充
        self.ax.plot(days, amounts, color=MACARON["chart_line1"], marker="o",
                     linewidth=2.2, markersize=6, markerfacecolor="#FFFFFF",
                     markeredgewidth=2, markeredgecolor=MACARON["chart_line1"])
        self.ax.fill_between(days, amounts, alpha=0.12, color=MACARON["chart_fill"])

        # 在数据点上标注金额
        for d, a in zip(days, amounts):
            self.ax.annotate(f"¥{a:.0f}", (d, a), textcoords="offset points",
                             xytext=(0, 10), ha="center", fontsize=8,
                             color=MACARON["text_secondary"])

        self.ax.set_title(f"{year}年{month}月 每日消费趋势", **self.title_font)
        self.ax.set_xlabel("日", fontsize=11, color=MACARON["text_secondary"])
        self.ax.set_ylabel("金额 (元)", fontsize=11, color=MACARON["text_secondary"])

        # x 轴使用日期字符串
        date_labels = [d.strftime("%m/%d") for d in days]
        x_positions = list(range(len(days)))
        # 重新绘图（因为x轴需要改为位置索引）
        self.ax.clear()
        self.ax.plot(x_positions, amounts, color=MACARON["chart_line1"], marker="o",
                     linewidth=2.2, markersize=6, markerfacecolor="#FFFFFF",
                     markeredgewidth=2, markeredgecolor=MACARON["chart_line1"])
        self.ax.fill_between(x_positions, amounts, alpha=0.12, color=MACARON["chart_fill"])

        for x, a in zip(x_positions, amounts):
            self.ax.annotate(f"¥{a:.0f}", (x, a), textcoords="offset points",
                             xytext=(0, 10), ha="center", fontsize=8,
                             color=MACARON["text_secondary"])

        self.ax.set_xticks(x_positions)
        self.ax.set_xticklabels(date_labels, rotation=45, ha="right", fontsize=8)
        self.ax.set_xlabel("日期", fontsize=11, color=MACARON["text_secondary"])
        self.ax.set_ylabel("金额 (元)", fontsize=11, color=MACARON["text_secondary"])

        start_str = start.strftime("%Y-%m-%d")
        end_str = end.strftime("%Y-%m-%d")
        self.ax.set_title(f"每日消费趋势 ({start_str} ~ {end_str})", **self.title_font)

        # 汇总统计
        total = sum(amounts)
        avg = total / len(amounts) if amounts else 0
        self.stats_label.setText(
            f"共 {len(days)} 天有消费 | 总额 ¥{total:,.2f} | 日均 ¥{avg:,.2f}"
        )

        self._style_axes()

    def _draw_monthly(self):
        """绘制按月消费趋势折线图（按日期范围筛选）"""
        start, end = self._get_date_range()

        # 从指定日期范围内获取记录并按月汇总
        records = self.manager.get_all_records(start, end)
        monthly_stats = {}
        for r in records:
            key = r.date.strftime("%Y-%m")
            monthly_stats[key] = monthly_stats.get(key, 0) + r.amount
        monthly_stats = dict(sorted(monthly_stats.items()))

        if not monthly_stats:
            self.ax.text(0.5, 0.5, "所选范围内暂无数据",
                         transform=self.ax.transAxes, ha="center", va="center",
                         fontsize=14, color=MACARON["text_secondary"])
            self.stats_label.setText("暂无消费记录")
            self.figure.tight_layout()
            return

        months = list(monthly_stats.keys())
        amounts = list(monthly_stats.values())
        x_positions = list(range(len(months)))

        # 折线 + 填充
        self.ax.plot(x_positions, amounts, color=MACARON["chart_line1"], marker="o",
                     linewidth=2.5, markersize=7, markerfacecolor="#FFFFFF",
                     markeredgewidth=2, markeredgecolor=MACARON["chart_line1"])
        self.ax.fill_between(x_positions, amounts, alpha=0.12,
                             color=MACARON["chart_fill"])

        # 标注金额
        for x, a in zip(x_positions, amounts):
            self.ax.annotate(f"¥{a:.0f}", (x, a), textcoords="offset points",
                             xytext=(0, 10), ha="center", fontsize=8,
                             color=MACARON["text_secondary"])

        self.ax.set_xticks(x_positions)
        self.ax.set_xticklabels(months, rotation=45, ha="right", fontsize=9)
        start_str = start.strftime("%Y-%m-%d")
        end_str = end.strftime("%Y-%m-%d")
        self.ax.set_title(f"月度消费趋势 ({start_str} ~ {end_str})", **self.title_font)
        self.ax.set_ylabel("金额 (元)", fontsize=11, color=MACARON["text_secondary"])

        total = sum(amounts)
        avg = total / len(amounts) if amounts else 0
        high_month = months[amounts.index(max(amounts))] if amounts else "-"
        self.stats_label.setText(
            f"共 {len(months)} 个月 | 总计 ¥{total:,.2f} | 月均 ¥{avg:,.2f} | 最高月份: {high_month}"
        )

        self._style_axes()

    def _style_axes(self):
        """统一设置坐标轴样式（马卡龙风格）"""
        self.ax.set_facecolor("#FFFFFF")
        self.ax.spines["top"].set_visible(False)
        self.ax.spines["right"].set_visible(False)
        self.ax.spines["left"].set_color(MACARON["divider"])
        self.ax.spines["bottom"].set_color(MACARON["divider"])
        self.ax.tick_params(colors=MACARON["text_secondary"], labelsize=10)
        self.ax.yaxis.grid(True, color=MACARON["divider"], alpha=0.5, linewidth=0.5)
        self.ax.set_axisbelow(True)  # 网格线置于数据下方
        self.figure.tight_layout()


# ═══════════════════════════════════════════════════════════════
# 主窗口
# ═══════════════════════════════════════════════════════════════

class MainWindow(QMainWindow):
    """主界面：三标签页 + 信号协调"""

    def __init__(self):
        super().__init__()
        self.setWindowTitle("随身记账小助手")
        self.resize(1020, 720)
        self.setMinimumSize(880, 600)

        # 数据管理器（单例供所有组件共享）
        self.manager = ExpenseManager()

        self._build_ui()
        self._apply_stylesheet()
        self._connect_signals()

    def _build_ui(self):
        """构建主界面布局"""
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(14, 10, 14, 10)

        # ── 标签页 ──
        self.tabs = QTabWidget()

        # 标签页 1：记账
        self.form = ExpenseForm(self.manager)
        form_page = QWidget()
        form_layout = QVBoxLayout(form_page)
        form_layout.addWidget(self.form)
        form_layout.addStretch()
        self.tabs.addTab(form_page, "💰 记账")

        # 标签页 2：账单
        self.table = ExpenseTable(self.manager)
        self.tabs.addTab(self.table, "📋 账单")

        # 标签页 3：趋势
        self.chart = ChartWidget(self.manager)
        self.tabs.addTab(self.chart, "📊 趋势")

        main_layout.addWidget(self.tabs)

        # ── 状态栏 ──
        self.status_bar = QStatusBar()
        self.status_bar.showMessage(f"数据文件：{self.manager.filepath.resolve()}")
        self.setStatusBar(self.status_bar)

    def _apply_stylesheet(self):
        """加载 QSS 样式"""
        self.setStyleSheet(STYLESHEET)

    def _connect_signals(self):
        """连接组件之间的信号与槽"""
        # 表单保存 → 表格和图表同步刷新
        self.form.record_saved.connect(self.table.refresh)
        self.form.record_saved.connect(self._on_data_changed)

    def _on_data_changed(self):
        """数据变更时刷新图表"""
        self.chart.refresh()
        self.status_bar.showMessage(
            f"数据文件：{self.manager.filepath.resolve()} | "
            f"最后更新：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )


# ═══════════════════════════════════════════════════════════════
# 程序入口
# ═══════════════════════════════════════════════════════════════

def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")  # 跨平台一致的现代风格基础

    # 设置默认字体
    font = QFont("Microsoft YaHei", 10)
    app.setFont(font)

    # 调色板微调
    palette = app.palette()
    palette.setColor(QPalette.Window, QColor(MACARON["bg_main"]))
    palette.setColor(QPalette.Base, QColor(MACARON["bg_white"]))
    app.setPalette(palette)

    window = MainWindow()
    window.show()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
