import sys
import os
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
                             QPushButton, QFileDialog, QLabel, QComboBox, QTableWidget, 
                             QTableWidgetItem, QSplitter, QGroupBox, QGridLayout, 
                             QTextEdit, QMessageBox, QProgressBar, QTabWidget, QHeaderView,
                             QCheckBox, QScrollArea, QListWidget, QListWidgetItem)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QMimeData
from PyQt5.QtGui import QFont, QIcon, QColor, QPalette, QDragEnterEvent, QDropEvent
import pandas as pd
import openpyxl
import traceback


class DragDropLabel(QLabel):
    """支持拖拽的标签"""
    fileDropped = pyqtSignal(str)
    
    def __init__(self, text=""):
        super().__init__(text)
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignCenter)
        self.setStyleSheet("""
            QLabel {
                border: 2px dashed #aaa;
                border-radius: 8px;
                padding: 10px;
                background-color: #f9f9f9;
            }
            QLabel:hover {
                background-color: #e9e9e9;
            }
        """)
        
    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()
            
    def dropEvent(self, event: QDropEvent):
        urls = event.mimeData().urls()
        if urls and urls[0].isLocalFile():
            file_path = urls[0].toLocalFile()
            if file_path.lower().endswith(('.xlsx', '.xls')):
                self.fileDropped.emit(file_path)


class MatchRuleWidget(QWidget):
    """单个匹配规则控件 - A单列对B多列版"""
    deleted = pyqtSignal(object)

    def __init__(self):
        super().__init__()
        self.setup_ui()
        
    def setup_ui(self):
        layout = QHBoxLayout()
        layout.setContentsMargins(8, 6, 8, 6)
        layout.setSpacing(10)
        
        layout.addWidget(QLabel("左Sheet"))
        self.sheet_a_combo = QComboBox()
        self.sheet_a_combo.setMinimumWidth(120)
        self.sheet_a_combo.currentTextChanged.connect(self.on_sheet_a_changed)
        layout.addWidget(self.sheet_a_combo)
        
        layout.addWidget(QLabel("左Key列"))
        self.column_a_combo = QComboBox()
        self.column_a_combo.setMinimumWidth(120)
        layout.addWidget(self.column_a_combo)
        
        arrow_label = QLabel("=")
        arrow_label.setAlignment(Qt.AlignCenter)
        arrow_label.setFont(QFont("Microsoft YaHei", 14, QFont.Bold))
        layout.addWidget(arrow_label)
        
        layout.addWidget(QLabel("B Sheet"))
        self.sheet_b_combo = QComboBox()
        self.sheet_b_combo.setMinimumWidth(120)
        self.sheet_b_combo.currentTextChanged.connect(self.on_sheet_b_changed)
        layout.addWidget(self.sheet_b_combo)
        
        layout.addWidget(QLabel("B Key列"))
        self.key_column_b_combo = QComboBox()
        self.key_column_b_combo.setMinimumWidth(120)
        self.key_column_b_combo.setToolTip("选择B表中用于匹配的Key列，可以和左Key列不同名")
        layout.addWidget(self.key_column_b_combo)
        
        layout.addWidget(QLabel("B输出列"))
        self.columns_b_list = QListWidget()
        self.columns_b_list.setSelectionMode(QListWidget.MultiSelection)
        self.columns_b_list.setMinimumWidth(220)
        self.columns_b_list.setMaximumHeight(70)
        self.columns_b_list.setToolTip("选择B表要输出到结果的列（Key列也会自动包含）")
        layout.addWidget(self.columns_b_list, 1)
        
        select_all_btn = QPushButton("全选")
        select_all_btn.setMaximumWidth(60)
        select_all_btn.clicked.connect(self.select_all_b_columns)
        layout.addWidget(select_all_btn)
        
        delete_btn = QPushButton("删除")
        delete_btn.setMaximumWidth(60)
        delete_btn.clicked.connect(self.delete_self)
        layout.addWidget(delete_btn)
        
        self.setLayout(layout)
        
    def delete_self(self):
        """删除自身"""
        self.deleted.emit(self)
        self.setParent(None)
        self.deleteLater()
    
    def select_all_b_columns(self):
        """选中当前B表Sheet的所有列"""
        for i in range(self.columns_b_list.count()):
            self.columns_b_list.item(i).setSelected(True)
        
    def get_config(self):
        """获取当前配置"""
        selected_items = self.columns_b_list.selectedItems()
        columns_b = [item.text() for item in selected_items]
        if not columns_b:
            columns_b = [self.columns_b_list.item(i).text() for i in range(self.columns_b_list.count())]
        
        return {
            'sheet_a': self.sheet_a_combo.currentText(),
            'column_a': self.column_a_combo.currentText(),
            'sheet_b': self.sheet_b_combo.currentText(),
            'key_column_b': self.key_column_b_combo.currentText(),
            'columns_b': columns_b
        }
        
    def set_sheets_a(self, sheets):
        """设置表A的Sheet选项"""
        self.sheet_a_combo.clear()
        self.sheet_a_combo.addItems(sheets)
        
    def set_sheets_b(self, sheets):
        """设置表B的Sheet选项"""
        self.sheet_b_combo.clear()
        self.sheet_b_combo.addItems(sheets)
        
    def set_columns_a(self, columns):
        """设置表A的列选项"""
        self.column_a_combo.clear()
        self.column_a_combo.addItems(columns)
            
    def set_columns_b(self, columns):
        """设置表B的列选项（Key列下拉 + 输出列列表）"""
        self.key_column_b_combo.blockSignals(True)
        self.key_column_b_combo.clear()
        self.key_column_b_combo.addItems(columns)
        self.key_column_b_combo.blockSignals(False)
        
        self.columns_b_list.clear()
        for col in columns:
            item = QListWidgetItem(col)
            self.columns_b_list.addItem(item)
            
    def on_sheet_a_changed(self, sheet_name):
        """当表A Sheet改变时更新列选项"""
        if hasattr(self, 'table_a_data') and sheet_name in self.table_a_data:
            columns = self.table_a_data[sheet_name].columns.tolist()
            self.set_columns_a(columns)
            
    def on_sheet_b_changed(self, sheet_name):
        """当表B Sheet改变时更新列选项"""
        if hasattr(self, 'table_b_data') and sheet_name in self.table_b_data:
            columns = self.table_b_data[sheet_name].columns.tolist()
            self.set_columns_b(columns)


class ExcelMatcher(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("多Sheet匹配器 - 按相同列名横向合并")
        self.setGeometry(100, 100, 1500, 1050)
        
        # 存储加载的Excel数据
        self.table_a_data = {}
        self.table_b_data = {}
        self.table_a_path = ""
        self.table_b_path = ""
        self.rule_widgets = []
        self.merge_results = []  # [(sheet_name, df), ...]
        
        self.init_ui()
        self.apply_styling()
        
    def init_ui(self):
        # 主窗口部件
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        
        # 标题
        title_label = QLabel("多Sheet匹配器 - 左侧单列匹配右侧B表列")
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setFont(QFont("Microsoft YaHei", 24, QFont.Bold))
        main_layout.addWidget(title_label)
        
        # 文件选择区域
        file_group = QGroupBox("文件选择（支持拖拽或点击选择）")
        file_layout = QHBoxLayout()
        
        # 表A选择
        table_a_layout = QVBoxLayout()
        self.table_a_drag_label = DragDropLabel("拖入表A文件\n或点击下方按钮")
        self.table_a_drag_label.fileDropped.connect(lambda path: self.load_excel_file(path, 'A'))
        table_a_layout.addWidget(self.table_a_drag_label)
        self.select_table_a_btn = QPushButton("选择表A")
        self.select_table_a_btn.clicked.connect(lambda: self.select_excel_file('A'))
        table_a_layout.addWidget(self.select_table_a_btn)
        
        # 表B选择
        table_b_layout = QVBoxLayout()
        self.table_b_drag_label = DragDropLabel("拖入表B文件\n或点击下方按钮")
        self.table_b_drag_label.fileDropped.connect(lambda path: self.load_excel_file(path, 'B'))
        table_b_layout.addWidget(self.table_b_drag_label)
        self.select_table_b_btn = QPushButton("选择表B")
        self.select_table_b_btn.clicked.connect(lambda: self.select_excel_file('B'))
        table_b_layout.addWidget(self.select_table_b_btn)
        
        file_layout.addLayout(table_a_layout)
        file_layout.addLayout(table_b_layout)
        file_group.setLayout(file_layout)
        main_layout.addWidget(file_group)
        
        # 匹配规则配置区域
        rules_group = QGroupBox("匹配规则配置（A单列 → B多列）")
        rules_layout = QVBoxLayout()
        
        # 新增匹配按钮
        self.add_rule_btn = QPushButton("添加匹配规则")
        self.add_rule_btn.clicked.connect(self.add_match_rule)
        self.add_rule_btn.setEnabled(False)
        rules_layout.addWidget(self.add_rule_btn)
        
        # 规则配置说明
        info_label = QLabel("✓ 左边: 选择一个Sheet中的某一列\n✓ 右边: 选择要匹配的某个Sheet中的某一列或几列\n✓ 点击“添加匹配规则”可继续添加匹配规则")
        info_label.setStyleSheet("color: #666; font-size: 11px;")
        rules_layout.addWidget(info_label)
        
        # 规则配置滚动区域
        self.rules_scroll = QScrollArea()
        self.rules_scroll.setWidgetResizable(True)
        self.rules_content = QWidget()
        self.rules_layout = QVBoxLayout(self.rules_content)
        self.rules_layout.addStretch()
        self.rules_scroll.setWidget(self.rules_content)
        rules_layout.addWidget(self.rules_scroll)
        
        rules_group.setLayout(rules_layout)
        main_layout.addWidget(rules_group)
        
        # 匹配选项
        options_layout = QHBoxLayout()
        self.exact_match_checkbox = QCheckBox("精确匹配（默认）")
        self.exact_match_checkbox.setChecked(True)
        options_layout.addWidget(self.exact_match_checkbox)
        
        self.case_sensitive_checkbox = QCheckBox("区分大小写")
        self.case_sensitive_checkbox.setChecked(True)
        options_layout.addWidget(self.case_sensitive_checkbox)
        
        options_layout.addStretch()
        main_layout.addLayout(options_layout)
        
        # 按钮区域
        bottom_button_layout = QHBoxLayout()
        self.start_match_btn = QPushButton("开始匹配")
        self.start_match_btn.clicked.connect(self.start_matching)
        self.start_match_btn.setEnabled(False)
        self.start_match_btn.setStyleSheet("""
            QPushButton {
                background-color: #4CAF50;
                color: white;
                font-size: 16px;
                padding: 10px;
                border-radius: 5px;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
            QPushButton:disabled {
                background-color: #cccccc;
                color: #666666;
            }
        """)
        bottom_button_layout.addWidget(self.start_match_btn)
        
        self.export_btn = QPushButton("导出结果")
        self.export_btn.clicked.connect(self.export_results)
        self.export_btn.setEnabled(False)
        bottom_button_layout.addWidget(self.export_btn)
        
        main_layout.addLayout(bottom_button_layout)
        
        # 结果显示区域
        result_group = QGroupBox("匹配结果")
        result_layout = QVBoxLayout()
        
        self.result_tabs = QTabWidget()
        self.result_tabs.setMinimumHeight(300)
        
        result_layout.addWidget(self.result_tabs)
        result_group.setLayout(result_layout)
        main_layout.addWidget(result_group)
        
    def apply_styling(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QGroupBox {
                font-weight: bold;
                border: 2px solid #ddd;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
            }
            QPushButton {
                background-color: #2196F3;
                color: white;
                border: none;
                padding: 8px 16px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #1976D2;
            }
            QComboBox, QTextEdit, QTableWidget, QListWidget {
                border: 1px solid #ccc;
                border-radius: 4px;
                padding: 5px;
            }
            QTableWidget::item {
                padding: 5px;
            }
            QCheckBox {
                padding: 5px;
            }
            QLabel {
                font-size: 12px;
            }
        """)
        
    def select_excel_file(self, table_type):
        """选择Excel文件"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, f"选择{table_type}表文件", "", 
            "Excel Files (*.xlsx *.xls);;All Files (*)"
        )
        
        if file_path:
            self.load_excel_file(file_path, table_type)
    
    def load_excel_file(self, file_path, table_type):
        """加载Excel文件"""
        try:
            excel_file = pd.ExcelFile(file_path)
            sheets = excel_file.sheet_names
            
            if table_type == 'A':
                self.table_a_path = file_path
                self.table_a_data = {}
                for sheet in sheets:
                    df = pd.read_excel(file_path, sheet_name=sheet, dtype=str,engine='calamine')
                    df = df.fillna('')
                    self.table_a_data[sheet] = df
                self.table_a_drag_label.setText(f"表A: {os.path.basename(file_path)}")
            else:
                self.table_b_path = file_path
                self.table_b_data = {}
                for sheet in sheets:
                    df = pd.read_excel(file_path, sheet_name=sheet, dtype=str,engine='calamine')
                    df = df.fillna('')
                    self.table_b_data[sheet] = df
                self.table_b_drag_label.setText(f"表B: {os.path.basename(file_path)}")
            
            if self.table_a_path and self.table_b_path:
                self.add_rule_btn.setEnabled(True)
                
        except Exception as e:
            error_msg = f"无法加载Excel文件: {str(e)}\n{traceback.format_exc()}"
            QMessageBox.critical(self, "错误", error_msg)
    
    def add_match_rule(self):
        """添加新的匹配规则"""
        if not self.table_a_data or not self.table_b_data:
            QMessageBox.warning(self, "警告", "请先加载两个Excel文件")
            return
            
        rule_widget = MatchRuleWidget()
        rule_widget.deleted.connect(self.remove_match_rule)
        
        # 设置数据引用以便更新列
        rule_widget.table_a_data = self.table_a_data
        rule_widget.table_b_data = self.table_b_data
        rule_widget.set_sheets_a(list(self.table_a_data.keys()))
        rule_widget.set_sheets_b(list(self.table_b_data.keys()))
        
        # 初始化列选项
        if self.table_a_data:
            first_sheet_a = list(self.table_a_data.keys())[0]
            columns_a = self.table_a_data[first_sheet_a].columns.tolist()
            rule_widget.set_columns_a(columns_a)
            
        if self.table_b_data:
            first_sheet_b = list(self.table_b_data.keys())[0]
            columns_b = self.table_b_data[first_sheet_b].columns.tolist()
            rule_widget.set_columns_b(columns_b)
        
        self.rules_layout.insertWidget(self.rules_layout.count() - 1, rule_widget)
        self.rule_widgets.append(rule_widget)
        self.start_match_btn.setEnabled(True)
    
    def remove_match_rule(self, rule_widget):
        """从规则列表中移除已删除的规则"""
        if rule_widget in self.rule_widgets:
            self.rule_widgets.remove(rule_widget)
        self.start_match_btn.setEnabled(bool(self.rule_widgets))
    
    def start_matching(self):
        """开始匹配过程"""
        if not self.rule_widgets:
            QMessageBox.warning(self, "警告", "请先添加至少一个匹配规则")
            return
        
        self.start_match_btn.setEnabled(False)
        self.add_rule_btn.setEnabled(False)
        self.export_btn.setEnabled(False)
        
        try:
            self.perform_matching()
            if self.merge_results:
                total_rows = sum(len(df) for _, df, _, _ in self.merge_results)
                self.export_btn.setEnabled(True)
                QMessageBox.information(self, "完成", f"匹配完成！共 {len(self.merge_results)} 条规则，{total_rows} 行结果。")
            else:
                self.export_btn.setEnabled(False)
                QMessageBox.information(self, "完成", "匹配完成！未找到任何匹配项。")
        except Exception as e:
            error_msg = f"匹配过程中出现错误: {str(e)}\n{traceback.format_exc()}"
            QMessageBox.critical(self, "错误", error_msg)
            self.export_btn.setEnabled(False)
        finally:
            self.start_match_btn.setEnabled(True)
            self.add_rule_btn.setEnabled(True)
    
    def perform_matching(self):
        """对每条规则执行左连接合并，每条规则产生一个独立的结果表"""
        self.merge_results = []
        
        for idx, rule_widget in enumerate(self.rule_widgets):
            config = rule_widget.get_config()
            
            if not config['sheet_a'] or not config['sheet_b'] or not config['column_a'] or not config['key_column_b']:
                QMessageBox.warning(self, "警告", f"第 {idx+1} 条规则：请确保选择了左Sheet、B Sheet和相同列名")
                return
            
            if config['sheet_a'] not in self.table_a_data or config['sheet_b'] not in self.table_b_data:
                continue
            
            df_a = self.table_a_data[config['sheet_a']].copy()
            df_b = self.table_b_data[config['sheet_b']].copy()
            
            col_a = config['column_a']
            key_col_b = config['key_column_b']
            
            if col_a not in df_a.columns:
                QMessageBox.warning(self, "警告", f"第 {idx+1} 条规则：左Key列 '{col_a}' 在A表中不存在")
                return
            if key_col_b not in df_b.columns:
                QMessageBox.warning(self, "警告", f"第 {idx+1} 条规则：B Key列 '{key_col_b}' 在B表中不存在")
                return
            
            # 筛选B表要输出的列，确保Key列也在里面
            columns_b = config['columns_b']
            if not columns_b:
                columns_b = list(df_b.columns)
            if key_col_b not in columns_b:
                columns_b = [key_col_b] + columns_b
            df_b_subset = df_b[columns_b].copy()
            
            # 去空格后匹配
            df_a['_merge_key'] = df_a[col_a].astype(str).str.strip()
            df_b_subset['_merge_key'] = df_b_subset[key_col_b].astype(str).str.strip()
            
            # B表列加前缀，避免和A表列名冲突
            b_output_columns = {col: f"B_{col}" for col in columns_b}
            df_b_output = df_b_subset.rename(columns=b_output_columns)
            
            # 左连接
            merged = pd.merge(df_a, df_b_output, on='_merge_key', how='left')
            merged = merged.drop(columns=['_merge_key'])
            
            matched_rows = merged[f"B_{key_col_b}"].notna().sum() if f"B_{key_col_b}" in merged.columns else 0
            sheet_name = f"{config['sheet_a']}→{config['sheet_b']}"
            self.merge_results.append((sheet_name, merged, config, matched_rows))
        
        self.display_results()
    
    def display_results(self):
        """用多个Tab页显示每条规则的合并结果"""
        self.result_tabs.clear()
        
        if not self.merge_results:
            self.result_tabs.addTab(QTextEdit("无匹配结果"), "提示")
            return
        
        for sheet_name, df, config, matched_rows in self.merge_results:
            cols = list(df.columns)
            
            table = QTableWidget()
            table.setColumnCount(len(cols))
            table.setHorizontalHeaderLabels(cols)
            table.setRowCount(len(df))
            
            for row_idx in range(len(df)):
                for col_idx, col_name in enumerate(cols):
                    val = str(df.iloc[row_idx][col_name]) if pd.notna(df.iloc[row_idx][col_name]) else ""
                    table.setItem(row_idx, col_idx, QTableWidgetItem(val))
            
            header = table.horizontalHeader()
            header.setSectionResizeMode(QHeaderView.Interactive)
            for i in range(len(cols)):
                header.resizeSection(i, 120)
            
            summary = (
                f"规则：{config['sheet_a']}.{config['column_a']} = {config['sheet_b']}.{config['key_column_b']}\n"
                f"匹配行数：{matched_rows} / {len(df)}"
            )
            
            tab_widget = QWidget()
            tab_layout = QVBoxLayout(tab_widget)
            info_label = QLabel(summary)
            info_label.setStyleSheet("color: #333; font-weight: bold; padding: 4px;")
            tab_layout.addWidget(info_label)
            tab_layout.addWidget(table)
            
            self.result_tabs.addTab(tab_widget, sheet_name)
    
    def export_results(self):
        """导出所有规则的合并结果到一个Excel文件（每条规则一个Sheet）"""
        if not self.merge_results:
            QMessageBox.warning(self, "警告", "没有匹配结果可导出")
            return
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "保存匹配结果", "合并匹配结果.xlsx", 
            "Excel Files (*.xlsx);;All Files (*)"
        )
        
        if file_path:
            try:
                with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                    for sheet_name, df, config, matched_rows in self.merge_results:
                        # Excel sheet名最长31字符
                        safe_name = sheet_name[:31]
                        df.to_excel(writer, sheet_name=safe_name, index=False)
                QMessageBox.information(self, "成功", f"共 {len(self.merge_results)} 个结果已保存到:\n{file_path}")
            except Exception as e:
                error_msg = f"导出失败: {str(e)}\n{traceback.format_exc()}"
                QMessageBox.critical(self, "错误", error_msg)


def main():
    app = QApplication(sys.argv)
    font = QFont("Microsoft YaHei", 10)
    app.setFont(font)
    
    window = ExcelMatcher()
    window.show()
    
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()