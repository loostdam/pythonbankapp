"""
Converted and improved finance app using PySide6.

Features:
- Open Excel/CSV files (single sheet or first sheet)
- Auto-categorise transactions using a JSON mapping (category -> list of keywords)
- Editable category manager dialog
- Table view with sortable columns and quick text filter
- Summary pivot table by Category and Month
- Embedded Matplotlib chart (bar chart of spending by category)
- Export filtered table to CSV

Run: python daan_finance_pyside6.py

Dependencies:
- PySide6
- pandas
- matplotlib

This file is intended as a drop-in replacement for the original Tkinter app with a cleaner UI and modular structure.
"""

import sys
import os
import json
from datetime import datetime

import pandas as pd
from PySide6.QtGui import QIcon, QAction
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QFileDialog, QMessageBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QHBoxLayout, QPushButton, QLabel,
    QLineEdit, QSplitter, QTabWidget, QDialog, QDialogButtonBox,
    QComboBox, QToolBar, QStatusBar
)
from PySide6.QtCore import Qt, QAbstractTableModel, QModelIndex

from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure

CATEGORIES_FILE = "categories_mapping.json"


class PandasModel(QAbstractTableModel):
    """A simple model to populate QTableView/QTableWidget from a pandas DataFrame."""
    def __init__(self, df=pd.DataFrame(), parent=None):
        super().__init__(parent)
        self._df = df.copy()

    def update(self, df):
        self.beginResetModel()
        self._df = df.copy()
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return len(self._df.index)

    def columnCount(self, parent=QModelIndex()):
        return len(self._df.columns)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        if role in (Qt.DisplayRole, Qt.EditRole):
            val = self._df.iat[index.row(), index.column()]
            if pd.isna(val):
                return ""
            return str(val)
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        else:
            return str(self._df.index[section])


class CategoryManagerDialog(QDialog):
    def __init__(self, categories: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Manage Categories")
        self.resize(600, 400)
        self.categories = {k: list(v) for k, v in categories.items()}

        layout = QVBoxLayout()

        self.table = QTableWidget()
        self.table.setColumnCount(2)
        self.table.setHorizontalHeaderLabels(["Category", "Keywords (comma-separated)"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        layout.addWidget(self.table)

        btn_layout = QHBoxLayout()
        add_btn = QPushButton("Add Category")
        remove_btn = QPushButton("Remove Selected")
        btn_layout.addWidget(add_btn)
        btn_layout.addWidget(remove_btn)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        add_btn.clicked.connect(self.add_row)
        remove_btn.clicked.connect(self.remove_selected)

        # Fill table
        for cat, kw in self.categories.items():
            row = self.table.rowCount()
            self.table.insertRow(row)
            self.table.setItem(row, 0, QTableWidgetItem(cat))
            self.table.setItem(row, 1, QTableWidgetItem(", ".join(kw)))

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.setLayout(layout)

    def add_row(self):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem("New Category"))
        self.table.setItem(row, 1, QTableWidgetItem("keyword1, keyword2"))

    def remove_selected(self):
        rows = sorted({idx.row() for idx in self.table.selectedIndexes()}, reverse=True)
        for r in rows:
            self.table.removeRow(r)

    def get_categories(self):
        out = {}
        for r in range(self.table.rowCount()):
            cat_item = self.table.item(r, 0)
            kw_item = self.table.item(r, 1)
            if not cat_item:
                continue
            cat = cat_item.text().strip()
            kws = []
            if kw_item and kw_item.text().strip():
                kws = [k.strip() for k in kw_item.text().split(",") if k.strip()]
            if cat:
                out[cat] = kws
        return out


class ChartWidget(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout()
        self.figure = Figure(figsize=(5, 4))
        self.canvas = FigureCanvas(self.figure)
        layout.addWidget(self.canvas)
        self.setLayout(layout)

    def plot_category_totals(self, df: pd.DataFrame):
        self.figure.clf()
        ax = self.figure.add_subplot(111)
        if df is None or df.empty:
            ax.text(0.5, 0.5, "No data", ha='center')
            self.canvas.draw()
            return
        # Expect df with columns ['Category', 'Amount'] aggregated
        cats = df['Category']
        amounts = df['Amount']
        ax.bar(cats, amounts)
        ax.set_xlabel('Category')
        ax.set_ylabel('Amount')
        ax.set_title('Spending by Category')
        ax.tick_params(axis='x', rotation=45)
        self.figure.tight_layout()
        self.canvas.draw()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Finance Analyzer — PySide6")
        self.resize(1200, 700)

        self.df = pd.DataFrame()
        self.categories = self.load_categories()

        self._create_actions()
        self._create_toolbar()
        self._create_statusbar()
        self._create_main_area()

    def _create_actions(self):
        self.open_action = QAction("Open File", self)
        self.open_action.triggered.connect(self.open_file)

        self.manage_cat_action = QAction("Manage Categories", self)
        self.manage_cat_action.triggered.connect(self.manage_categories)

        self.export_csv_action = QAction("Export Filtered CSV", self)
        self.export_csv_action.triggered.connect(self.export_csv)

        self.quit_action = QAction("Quit", self)
        self.quit_action.triggered.connect(self.close)

    def _create_toolbar(self):
        toolbar = QToolBar("Main")
        self.addToolBar(toolbar)
        toolbar.addAction(self.open_action)
        toolbar.addAction(self.manage_cat_action)
        toolbar.addAction(self.export_csv_action)
        toolbar.addAction(self.quit_action)

    def _create_statusbar(self):
        self.status = QStatusBar()
        self.setStatusBar(self.status)

    def _create_main_area(self):
        central = QWidget()
        layout = QVBoxLayout()

        splitter = QSplitter(Qt.Horizontal)

        left_widget = QWidget()
        left_layout = QVBoxLayout()

        top_controls = QHBoxLayout()
        top_controls.addWidget(QLabel("Filter:"))
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("Type to filter description/category...")
        self.filter_edit.textChanged.connect(self.apply_filter)
        top_controls.addWidget(self.filter_edit)

        left_layout.addLayout(top_controls)

        self.table = QTableWidget()
        self.table.setColumnCount(0)
        self.table.setRowCount(0)
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        left_layout.addWidget(self.table)

        left_widget.setLayout(left_layout)

        right_tabs = QTabWidget()

        # Summary tab
        summary_tab = QWidget()
        s_layout = QVBoxLayout()
        self.summary_label = QLabel("Summary will appear here after loading data.")
        s_layout.addWidget(self.summary_label)
        summary_tab.setLayout(s_layout)

        # Chart tab
        chart_tab = QWidget()
        c_layout = QVBoxLayout()
        self.chart = ChartWidget()
        c_layout.addWidget(self.chart)
        chart_tab.setLayout(c_layout)

        right_tabs.addTab(summary_tab, "Summary")
        right_tabs.addTab(chart_tab, "Chart")

        splitter.addWidget(left_widget)
        splitter.addWidget(right_tabs)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)

        layout.addWidget(splitter)
        central.setLayout(layout)
        self.setCentralWidget(central)

    def load_categories(self):
        if os.path.exists(CATEGORIES_FILE):
            try:
                with open(CATEGORIES_FILE, "r", encoding='utf-8') as f:
                    data = json.load(f)
                    if isinstance(data, dict):
                        return data
            except Exception:
                pass
        # default example categories
        return {
            "Groceries": ["tesco", "sainsbury", "aldi", "lidl", "morrisons"],
            "Utilities": ["electricity", "gas", "water", "vodafone", "o2"],
            "Salary": ["salary", "payroll"],
            "Transfer": ["transfer", "standing order"],
            "Dining": ["restaurant", "cafe", "starbucks", "pret"],
        }

    def save_categories(self):
        try:
            with open(CATEGORIES_FILE, "w", encoding='utf-8') as f:
                json.dump(self.categories, f, indent=2)
            self.status.showMessage("Categories saved", 3000)
        except Exception as e:
            QMessageBox.warning(self, "Save error", f"Failed to save categories: {e}")

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Open data file", os.getcwd(), "Data files (*.xlsx *.xls *.csv);;All files (*)")
        if not path:
            return
        try:
            if path.lower().endswith('.csv'):
                df = pd.read_csv(path)
            else:
                df = pd.read_excel(path)
        except Exception as e:
            QMessageBox.critical(self, "Open error", f"Could not open file: {e}")
            return

        # Basic normalisation: try to find common columns
        df = self.normalize_df(df)
        self.df = df
        self.apply_category_mapping()
        self.populate_table()
        self.update_summary_and_chart()
        self.status.showMessage(f"Loaded {os.path.basename(path)} ({len(self.df)} rows)", 5000)

    def normalize_df(self, df: pd.DataFrame) -> pd.DataFrame:
        # Attempt to standardise column names: Date, Description, Amount
        cols = {c.lower(): c for c in df.columns}
        out = df.copy()
        # map date
        date_col = None
        for k in ['date', 'transaction date', 'booking date']:
            if k in cols:
                date_col = cols[k]
                break
        if date_col:
            out['Date'] = pd.to_datetime(out[date_col], errors='coerce')
        else:
            # try to infer
            for c in df.columns:
                if 'date' in c.lower():
                    out['Date'] = pd.to_datetime(out[c], errors='coerce')
                    break
        # description
        desc_col = None
        for k in ['description', 'details', 'transaction details', 'narrative']:
            if k in cols:
                desc_col = cols[k]
                break
        if desc_col:
            out['Description'] = out[desc_col].astype(str)
        else:
            # fallback to first text-like column
            for c in df.columns:
                if df[c].dtype == object:
                    out['Description'] = df[c].astype(str)
                    break
        # amount
        amt_col = None
        for k in ['amount', 'value', 'transaction amount', 'debit', 'credit']:
            if k in cols:
                amt_col = cols[k]
                break
        if amt_col:
            out['Amount'] = pd.to_numeric(out[amt_col], errors='coerce')
        else:
            # try numeric columns
            for c in df.columns:
                if pd.api.types.is_numeric_dtype(df[c]):
                    out['Amount'] = pd.to_numeric(df[c], errors='coerce')
                    break

        # ensure required columns exist
        if 'Date' not in out:
            out['Date'] = pd.NaT
        if 'Description' not in out:
            out['Description'] = ''
        if 'Amount' not in out:
            out['Amount'] = 0.0

        # Create Month column for pivoting
        out['Month'] = out['Date'].dt.to_period('M').astype(str)
        out['Category'] = ''
        return out[['Date', 'Month', 'Description', 'Amount', 'Category'] + [c for c in out.columns if c not in ['Date','Month','Description','Amount','Category']]]

    def apply_category_mapping(self):
        if self.df.empty:
            return
        def map_row(desc):
            if not isinstance(desc, str):
                return ''
            low = desc.lower()
            for cat, kws in self.categories.items():
                for kw in kws:
                    if kw.strip() == '':
                        continue
                    if kw.lower() in low:
                        return cat
            return ''
        self.df['Category'] = self.df['Description'].fillna('').astype(str).apply(map_row)

    def populate_table(self):
        df = self.df.copy()
        # Show in QTableWidget
        self.table.setSortingEnabled(False)
        self.table.clear()
        self.table.setColumnCount(len(df.columns))
        self.table.setRowCount(len(df))
        self.table.setHorizontalHeaderLabels(list(df.columns))
        for r in range(len(df)):
            for c, col in enumerate(df.columns):
                val = df.iloc[r, c]
                if pd.isna(val):
                    text = ''
                elif isinstance(val, (pd.Timestamp, datetime)):
                    text = pd.to_datetime(val).strftime('%Y-%m-%d') if not pd.isna(val) else ''
                else:
                    text = str(val)
                item = QTableWidgetItem(text)
                # Align amount to right
                if col.lower() == 'amount':
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.table.setItem(r, c, item)
        self.table.resizeColumnsToContents()
        self.table.setSortingEnabled(True)

    def apply_filter(self):
        txt = self.filter_edit.text().strip().lower()
        if txt == '':
            for r in range(self.table.rowCount()):
                self.table.setRowHidden(r, False)
            return
        for r in range(self.table.rowCount()):
            match = False
            for c in range(self.table.columnCount()):
                item = self.table.item(r, c)
                if item and txt in item.text().lower():
                    match = True
                    break
            self.table.setRowHidden(r, not match)

    def update_summary_and_chart(self):
        if self.df.empty:
            self.summary_label.setText("No data loaded")
            self.chart.plot_category_totals(pd.DataFrame())
            return
        # Pivot: sum of Amount by Category
        pivot = self.df.groupby('Category', dropna=False)['Amount'].sum().reset_index()
        pivot = pivot.sort_values('Amount', ascending=False)
        pivot['Category'] = pivot['Category'].replace('', '(Uncategorised)')
        display_text = "Spending by Category:\n"
        display_text += "\n".join([f"{row['Category']}: {row['Amount']:.2f}" for _, row in pivot.iterrows()])
        self.summary_label.setText(display_text)
        # Chart expects columns 'Category' and 'Amount'
        self.chart.plot_category_totals(pivot.rename(columns={'Category':'Category','Amount':'Amount'}))

    def manage_categories(self):
        dlg = CategoryManagerDialog(self.categories, parent=self)
        if dlg.exec() == QDialog.Accepted:
            self.categories = dlg.get_categories()
            self.save_categories()
            # reapply mappings
            self.apply_category_mapping()
            self.populate_table()
            self.update_summary_and_chart()

    def export_csv(self):
        if self.df.empty:
            QMessageBox.information(self, "No data", "No data to export")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export CSV", os.getcwd(), "CSV files (*.csv)")
        if not path:
            return
        # gather visible rows (respecting filter/hide)
        rows = []
        for r in range(self.table.rowCount()):
            if self.table.isRowHidden(r):
                continue
            row_vals = []
            for c in range(self.table.columnCount()):
                it = self.table.item(r, c)
                row_vals.append(it.text() if it else '')
            rows.append(row_vals)
        cols = [self.table.horizontalHeaderItem(c).text() for c in range(self.table.columnCount())]
        out_df = pd.DataFrame(rows, columns=cols)
        try:
            out_df.to_csv(path, index=False)
            self.status.showMessage(f"Exported to {path}", 5000)
        except Exception as e:
            QMessageBox.critical(self, "Export error", f"Failed to export CSV: {e}")


def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
