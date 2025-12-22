import os
import sys
import datetime
import traceback
from pathlib import Path
from docx import Document
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                               QGroupBox, QCheckBox, QPushButton, QFileDialog, QLabel,
                               QRadioButton, QButtonGroup, QLineEdit, QDateTimeEdit,
                               QTreeWidget, QTreeWidgetItem, QMessageBox, QSplitter,
                               QProgressBar, QTextEdit, QTabWidget)
from PySide6.QtCore import Qt, QDateTime, QThread, Signal
from PySide6.QtGui import QFont, QPalette, QColor

class MetadataCleanerWorker(QThread):
    """后台工作线程，用于处理文件元数据清理"""
    progress = Signal(int)
    log_message = Signal(str)
    finished = Signal()
    
    def __init__(self, files, settings):
        super().__init__()
        self.files = files
        self.settings = settings
        self.canceled = False
    
    def run(self):
        total_files = len(self.files)
        for index, file_path in enumerate(self.files):
            if self.canceled:
                break
                
            try:
                self.log_message.emit(f"正在处理: {file_path}")
                self.clean_file_metadata(file_path)
                self.log_message.emit(f"完成处理: {file_path}")
            except Exception as e:
                error_msg = f"处理失败 {file_path}: {str(e)}"
                self.log_message.emit(error_msg)
                # 记录详细错误信息
                self.log_message.emit(f"错误详情: {traceback.format_exc()}")
            
            self.progress.emit(int((index + 1) / total_files * 100))
        
        self.finished.emit()
    
    def clean_file_metadata(self, file_path):
        """清理单个文件的元数据"""
        try:
            doc = Document(file_path)
            props = doc.core_properties
            
            # 处理作者信息
            try:
                if self.settings['author_mode'] == 'clear':
                    props.author = ""
                elif self.settings['author_mode'] == 'set':
                    props.author = self.settings['author_value']
            except Exception as e:
                self.log_message.emit(f"处理作者信息时出错: {str(e)}")
                
            # 处理最后修改者信息
            try:
                if self.settings['last_modified_by_mode'] == 'clear':
                    props.last_modified_by = ""
                elif self.settings['last_modified_by_mode'] == 'set':
                    props.last_modified_by = self.settings['last_modified_by_value']
            except Exception as e:
                self.log_message.emit(f"处理最后修改者信息时出错: {str(e)}")
                
            # 处理标题
            try:
                if self.settings['title_mode'] == 'clear':
                    props.title = ""
                elif self.settings['title_mode'] == 'set':
                    props.title = self.settings['title_value']
            except Exception as e:
                self.log_message.emit(f"处理标题时出错: {str(e)}")
                
            # 处理主题
            try:
                if self.settings['subject_mode'] == 'clear':
                    props.subject = ""
                elif self.settings['subject_mode'] == 'set':
                    props.subject = self.settings['subject_value']
            except Exception as e:
                self.log_message.emit(f"处理主题时出错: {str(e)}")
                
            # 处理关键词
            try:
                if self.settings['keywords_mode'] == 'clear':
                    props.keywords = ""
                elif self.settings['keywords_mode'] == 'set':
                    props.keywords = self.settings['keywords_value']
            except Exception as e:
                self.log_message.emit(f"处理关键词时出错: {str(e)}")
                
            # 处理评论
            try:
                if self.settings['comments_mode'] == 'clear':
                    props.comments = ""
                elif self.settings['comments_mode'] == 'set':
                    props.comments = self.settings['comments_value']
            except Exception as e:
                self.log_message.emit(f"处理评论时出错: {str(e)}")
                
            # 处理类别
            try:
                if self.settings['category_mode'] == 'clear':
                    props.category = ""
                elif self.settings['category_mode'] == 'set':
                    props.category = self.settings['category_value']
            except Exception as e:
                self.log_message.emit(f"处理类别时出错: {str(e)}")
                
            # 处理状态
            try:
                if self.settings['status_mode'] == 'clear':
                    props.status = ""
                elif self.settings['status_mode'] == 'set':
                    props.status = self.settings['status_value']
            except Exception as e:
                self.log_message.emit(f"处理状态时出错: {str(e)}")
                
            # 处理创建时间
            try:
                if self.settings['created_mode'] == 'clear':
                    props.created = None
                elif self.settings['created_mode'] == 'set':
                    props.created = self.settings['created_value'].toPython()
            except Exception as e:
                self.log_message.emit(f"处理创建时间时出错: {str(e)}")
                
            # 处理修改时间
            try:
                if self.settings['modified_mode'] == 'clear':
                    props.modified = None
                elif self.settings['modified_mode'] == 'set':
                    props.modified = self.settings['modified_value'].toPython()
            except Exception as e:
                self.log_message.emit(f"处理修改时间时出错: {str(e)}")
                
            # 处理最后打印时间
            try:
                if self.settings['last_printed_mode'] == 'clear':
                    props.last_printed = None
                elif self.settings['last_printed_mode'] == 'set':
                    props.last_printed = self.settings['last_printed_value'].toPython()
            except Exception as e:
                self.log_message.emit(f"处理最后打印时间时出错: {str(e)}")
            
            # 保存文档
            output_path = file_path
            if self.settings['create_backups']:
                # 创建备份文件
                try:
                    original_path = Path(file_path)
                    backup_path = original_path.parent / f"{original_path.stem}_backup{original_path.suffix}"
                    original_path.rename(backup_path)
                    output_path = str(original_path)
                except Exception as e:
                    self.log_message.emit(f"创建备份文件时出错: {str(e)}")
                    # 如果备份失败，直接保存到原文件
                    output_path = file_path
            
            # 保存文档
            try:
                doc.save(output_path)
            except Exception as e:
                self.log_message.emit(f"保存文档时出错: {str(e)}")
                raise e
                
        except Exception as e:
            self.log_message.emit(f"处理文件 {file_path} 时发生错误: {str(e)}")
            # 重新抛出异常，以便外层捕获
            raise e
    
    def cancel(self):
        """取消处理"""
        self.canceled = True


class MetadataCleanerApp(QMainWindow):
    """主应用程序窗口"""
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Office文件元数据清理工具")
        self.setGeometry(100, 100, 1000, 700)
        
        # 初始化设置
        self.settings = {
            'author_mode': 'clear',
            'author_value': '',
            'last_modified_by_mode': 'clear',
            'last_modified_by_value': '',
            'title_mode': 'clear',
            'title_value': '',
            'subject_mode': 'clear',
            'subject_value': '',
            'keywords_mode': 'clear',
            'keywords_value': '',
            'comments_mode': 'clear',
            'comments_value': '',
            'category_mode': 'clear',
            'category_value': '',
            'status_mode': 'clear',
            'status_value': '',
            'created_mode': 'keep',
            'created_value': QDateTime.currentDateTime(),
            'modified_mode': 'keep',
            'modified_value': QDateTime.currentDateTime(),
            'last_printed_mode': 'keep',
            'last_printed_value': QDateTime.currentDateTime(),
            'create_backups': True
        }
        
        self.files = []
        self.worker = None
        
        self.init_ui()
    
    def init_ui(self):
        """初始化用户界面"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        main_layout = QVBoxLayout(central_widget)
        
        # 创建选项卡
        tabs = QTabWidget()
        main_layout.addWidget(tabs)
        
        # 设置选项卡
        settings_tab = QWidget()
        settings_layout = QVBoxLayout(settings_tab)
        tabs.addTab(settings_tab, "元数据设置")
        
        # 文件选择选项卡
        files_tab = QWidget()
        files_layout = QVBoxLayout(files_tab)
        tabs.addTab(files_tab, "文件选择")
        
        # 日志选项卡
        log_tab = QWidget()
        log_layout = QVBoxLayout(log_tab)
        tabs.addTab(log_tab, "处理日志")
        
        # 设置元数据选项
        self.setup_metadata_settings(settings_layout)
        
        # 设置文件选择
        self.setup_file_selection(files_layout)
        
        # 设置日志
        self.setup_log_section(log_layout)
        
        # 添加底部按钮
        button_layout = QHBoxLayout()
        self.process_button = QPushButton("开始处理")
        self.process_button.clicked.connect(self.start_processing)
        self.process_button.setEnabled(False)
        button_layout.addWidget(self.process_button)
        
        self.cancel_button = QPushButton("取消")
        self.cancel_button.clicked.connect(self.cancel_processing)
        self.cancel_button.setEnabled(False)
        button_layout.addWidget(self.cancel_button)
        
        self.clear_log_button = QPushButton("清空日志")
        self.clear_log_button.clicked.connect(self.clear_log)
        button_layout.addWidget(self.clear_log_button)
        
        main_layout.addLayout(button_layout)
    
    def setup_metadata_settings(self, layout):
        """设置元数据选项界面"""
        # 创建滚动区域
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # 添加文本元数据组
        text_group = QGroupBox("文本元数据")
        text_layout = QVBoxLayout(text_group)
        
        text_fields = [
            ('author', '作者'),
            ('last_modified_by', '最后修改者'),
            ('title', '标题'),
            ('subject', '主题'),
            ('keywords', '关键词'),
            ('comments', '评论'),
            ('category', '类别'),
            ('status', '状态')
        ]
        
        for field, label in text_fields:
            self.add_text_field_control(text_layout, field, label)
        
        scroll_layout.addWidget(text_group)
        
        # 添加时间元数据组
        time_group = QGroupBox("时间元数据")
        time_layout = QVBoxLayout(time_group)
        
        time_fields = [
            ('created', '创建时间'),
            ('modified', '修改时间'),
            ('last_printed', '最后打印时间')
        ]
        
        for field, label in time_fields:
            self.add_time_field_control(time_layout, field, label)
        
        scroll_layout.addWidget(time_group)
        
        # 添加备份选项
        backup_group = QGroupBox("备份选项")
        backup_layout = QVBoxLayout(backup_group)
        
        self.backup_checkbox = QCheckBox("创建备份文件")
        self.backup_checkbox.setChecked(True)
        self.backup_checkbox.stateChanged.connect(
            lambda state: self.update_setting('create_backups', state == Qt.Checked)
        )
        backup_layout.addWidget(self.backup_checkbox)
        
        scroll_layout.addWidget(backup_group)
        scroll_layout.addStretch()
        
        layout.addWidget(scroll_widget)
    
    def add_text_field_control(self, layout, field, label):
        """添加文本字段控制"""
        group = QWidget()
        group_layout = QHBoxLayout(group)
        group_layout.setContentsMargins(0, 0, 0, 0)
        
        label_widget = QLabel(label)
        label_widget.setFixedWidth(100)
        group_layout.addWidget(label_widget)
        
        # 创建按钮组
        button_group = QButtonGroup(group)
        
        keep_radio = QRadioButton("保持")
        clear_radio = QRadioButton("清除")
        set_radio = QRadioButton("设置")
        
        button_group.addButton(keep_radio, 1)
        button_group.addButton(clear_radio, 2)
        button_group.addButton(set_radio, 3)
        
        group_layout.addWidget(keep_radio)
        group_layout.addWidget(clear_radio)
        group_layout.addWidget(set_radio)
        
        # 设置默认选择
        if self.settings[f'{field}_mode'] == 'keep':
            keep_radio.setChecked(True)
        elif self.settings[f'{field}_mode'] == 'clear':
            clear_radio.setChecked(True)
        else:
            set_radio.setChecked(True)
        
        # 添加输入框
        input_field = QLineEdit(self.settings[f'{field}_value'])
        input_field.setPlaceholderText(f"输入{label}")
        input_field.textChanged.connect(
            lambda text: self.update_setting(f'{field}_value', text)
        )
        
        # 根据当前设置启用/禁用输入框
        input_field.setEnabled(self.settings[f'{field}_mode'] == 'set')
        group_layout.addWidget(input_field)
        
        # 连接信号
        keep_radio.toggled.connect(
            lambda checked: self.on_text_mode_changed(field, 'keep', input_field, checked)
        )
        clear_radio.toggled.connect(
            lambda checked: self.on_text_mode_changed(field, 'clear', input_field, checked)
        )
        set_radio.toggled.connect(
            lambda checked: self.on_text_mode_changed(field, 'set', input_field, checked)
        )
        
        layout.addWidget(group)
    
    def on_text_mode_changed(self, field, mode, input_field, checked):
        """处理文本模式更改"""
        if checked:
            self.update_setting(f'{field}_mode', mode)
            input_field.setEnabled(mode == 'set')
    
    def add_time_field_control(self, layout, field, label):
        """添加时间字段控制"""
        group = QWidget()
        group_layout = QHBoxLayout(group)
        group_layout.setContentsMargins(0, 0, 0, 0)
        
        label_widget = QLabel(label)
        label_widget.setFixedWidth(100)
        group_layout.addWidget(label_widget)
        
        # 创建按钮组
        button_group = QButtonGroup(group)
        
        keep_radio = QRadioButton("保持")
        clear_radio = QRadioButton("清除")
        set_radio = QRadioButton("设置")
        
        button_group.addButton(keep_radio, 1)
        button_group.addButton(clear_radio, 2)
        button_group.addButton(set_radio, 3)
        
        group_layout.addWidget(keep_radio)
        group_layout.addWidget(clear_radio)
        group_layout.addWidget(set_radio)
        
        # 设置默认选择
        if self.settings[f'{field}_mode'] == 'keep':
            keep_radio.setChecked(True)
        elif self.settings[f'{field}_mode'] == 'clear':
            clear_radio.setChecked(True)
        else:
            set_radio.setChecked(True)
        
        # 添加日期时间选择器
        datetime_edit = QDateTimeEdit(self.settings[f'{field}_value'])
        datetime_edit.setCalendarPopup(True)
        datetime_edit.dateTimeChanged.connect(
            lambda dt: self.update_setting(f'{field}_value', dt)
        )
        
        # 根据当前设置启用/禁用日期时间选择器
        datetime_edit.setEnabled(self.settings[f'{field}_mode'] == 'set')
        group_layout.addWidget(datetime_edit)
        
        # 连接信号
        keep_radio.toggled.connect(
            lambda checked: self.on_time_mode_changed(field, 'keep', datetime_edit, checked)
        )
        clear_radio.toggled.connect(
            lambda checked: self.on_time_mode_changed(field, 'clear', datetime_edit, checked)
        )
        set_radio.toggled.connect(
            lambda checked: self.on_time_mode_changed(field, 'set', datetime_edit, checked)
        )
        
        layout.addWidget(group)
    
    def on_time_mode_changed(self, field, mode, datetime_edit, checked):
        """处理时间模式更改"""
        if checked:
            self.update_setting(f'{field}_mode', mode)
            datetime_edit.setEnabled(mode == 'set')
    
    def setup_file_selection(self, layout):
        """设置文件选择界面"""
        # 添加文件选择按钮
        button_layout = QHBoxLayout()
        
        self.single_file_button = QPushButton("选择单个文件")
        self.single_file_button.clicked.connect(self.select_single_file)
        button_layout.addWidget(self.single_file_button)
        
        self.multiple_files_button = QPushButton("选择多个文件")
        self.multiple_files_button.clicked.connect(self.select_multiple_files)
        button_layout.addWidget(self.multiple_files_button)
        
        self.directory_button = QPushButton("选择目录")
        self.directory_button.clicked.connect(self.select_directory)
        button_layout.addWidget(self.directory_button)
        
        self.clear_files_button = QPushButton("清空文件列表")
        self.clear_files_button.clicked.connect(self.clear_file_list)
        button_layout.addWidget(self.clear_files_button)
        
        layout.addLayout(button_layout)
        
        # 添加文件树
        self.file_tree = QTreeWidget()
        self.file_tree.setHeaderLabels(["文件路径", "大小", "修改时间"])
        layout.addWidget(self.file_tree)
        
        # 添加文件计数
        self.file_count_label = QLabel("已选择 0 个文件")
        layout.addWidget(self.file_count_label)
    
    def setup_log_section(self, layout):
        """设置日志界面"""
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        layout.addWidget(self.log_text)
        
        # 添加进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)
    
    def update_setting(self, key, value):
        """更新设置"""
        self.settings[key] = value
    
    def select_single_file(self):
        """选择单个文件"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择Office文件", "", 
            "Office文件 (*.docx *.doc)"
        )
        
        if file_path:
            self.files = [file_path]
            self.update_file_list()
    
    def select_multiple_files(self):
        """选择多个文件"""
        file_paths, _ = QFileDialog.getOpenFileNames(
            self, "选择Office文件", "", 
            "Office文件 (*.docx *.doc)"
        )
        
        if file_paths:
            self.files = file_paths
            self.update_file_list()
    
    def select_directory(self):
        """选择目录"""
        directory = QFileDialog.getExistingDirectory(self, "选择目录")
        
        if directory:
            self.files = []
            for root, _, files in os.walk(directory):
                for file in files:
                    if file.lower().endswith(('.docx', '.doc')):
                        self.files.append(os.path.join(root, file))
            
            self.update_file_list()
    
    def clear_file_list(self):
        """清空文件列表"""
        self.files = []
        self.update_file_list()
    
    def update_file_list(self):
        """更新文件列表显示"""
        self.file_tree.clear()
        
        for file_path in self.files:
            try:
                path = Path(file_path)
                size = path.stat().st_size
                mtime = datetime.datetime.fromtimestamp(path.stat().st_mtime)
                
                item = QTreeWidgetItem(self.file_tree)
                item.setText(0, str(path))
                item.setText(1, f"{size / 1024:.1f} KB")
                item.setText(2, mtime.strftime("%Y-%m-%d %H:%M:%S"))
            except Exception as e:
                # 如果无法获取文件信息，仍然添加到列表但标记错误
                item = QTreeWidgetItem(self.file_tree)
                item.setText(0, f"{file_path} (无法访问)")
                item.setText(1, "N/A")
                item.setText(2, "N/A")
                # 设置错误颜色
                for i in range(3):
                    item.setForeground(i, QColor("red"))
        
        self.file_count_label.setText(f"已选择 {len(self.files)} 个文件")
        self.process_button.setEnabled(len(self.files) > 0)
    
    def start_processing(self):
        """开始处理文件"""
        if not self.files:
            QMessageBox.warning(self, "警告", "请先选择要处理的文件")
            return
        
        # 禁用UI控件
        self.set_ui_enabled(False)
        
        # 创建并启动工作线程
        self.worker = MetadataCleanerWorker(self.files, self.settings)
        self.worker.progress.connect(self.progress_bar.setValue)
        self.worker.log_message.connect(self.add_log_message)
        self.worker.finished.connect(self.processing_finished)
        
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.add_log_message("开始处理文件...")
        
        self.worker.start()
    
    def cancel_processing(self):
        """取消处理"""
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.add_log_message("处理已取消")
    
    def clear_log(self):
        """清空日志"""
        self.log_text.clear()
    
    def processing_finished(self):
        """处理完成"""
        self.set_ui_enabled(True)
        self.progress_bar.setVisible(False)
        self.add_log_message("处理完成")
        
        QMessageBox.information(self, "完成", "文件处理完成")
    
    def set_ui_enabled(self, enabled):
        """启用或禁用UI控件"""
        self.single_file_button.setEnabled(enabled)
        self.multiple_files_button.setEnabled(enabled)
        self.directory_button.setEnabled(enabled)
        self.clear_files_button.setEnabled(enabled)
        self.clear_log_button.setEnabled(enabled)
        self.process_button.setEnabled(enabled and len(self.files) > 0)
        self.cancel_button.setEnabled(not enabled)
    
    def add_log_message(self, message):
        """添加日志消息"""
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_text.append(f"[{timestamp}] {message}")
        # 自动滚动到底部
        self.log_text.verticalScrollBar().setValue(
            self.log_text.verticalScrollBar().maximum()
        )


def main():
    """主函数"""
    app = QApplication(sys.argv)
    
    # 设置应用程序样式
    app.setStyle('Fusion')
    
    window = MetadataCleanerApp()
    window.show()
    
    sys.exit(app.exec())


if __name__ == "__main__":
    main()