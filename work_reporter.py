import sys
import json
import os

if sys.stdout is None:
    sys.stdout = open(os.devnull, "w")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w")

import re
import time
import requests
from datetime import datetime, timedelta
from dataclasses import dataclass, field
from typing import Optional, Callable, List
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QSplitter,
    QLabel, QLineEdit, QTextEdit, QPushButton, QComboBox, QMessageBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QDialog, QGroupBox,
    QGridLayout, QProgressBar, QCheckBox, QListWidget, QListWidgetItem
)
from PyQt6.QtCore import Qt, QEvent, QTimer, QThread, pyqtSignal
from PyQt6.QtGui import QCloseEvent, QMouseEvent, QIcon, QColor
from openpyxl import load_workbook


@dataclass
class TestResult:
    name: str
    alias: str
    available: bool
    error_message: str = ""
    time_cost: float = 0
    output_tokens: int = 0
    speed: float = 0
    response_content: str = ""


class APITester:
    def __init__(self, timeout: int = 30):
        self.test_prompt = "请用一句话介绍一下自己"
        self.timeout = timeout

    def _build_url(self, base_url: str, model_name: str) -> str:
        base_url = base_url.rstrip("/")
        model_lower = model_name.lower()
        is_claude = "claude" in model_lower

        if "/messages" in base_url or "/chat/completions" in base_url:
            return base_url
        elif base_url.endswith("/v1"):
            return base_url + "/chat/completions"
        else:
            return base_url + "/v1/chat/completions"

    def test_single_api(
        self,
        name: str,
        alias: str,
        api_key: str,
        api_url: str,
        model_name: str,
        progress_callback: Optional[Callable] = None
    ) -> TestResult:
        result = TestResult(name=name, alias=alias, available=False)

        try:
            headers = {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json"
            }

            payload = {
                "model": model_name,
                "messages": [
                    {"role": "user", "content": self.test_prompt}
                ],
                "max_tokens": 200
            }

            start_time = time.time()

            display_name = alias if alias else name
            if progress_callback:
                progress_callback(f"{display_name}: 正在连接...")

            url = self._build_url(api_url, model_name)

            response = requests.post(
                url,
                headers=headers,
                json=payload,
                timeout=self.timeout,
                stream=True
            )

            result.time_cost = time.time() - start_time

            if response.status_code == 200:
                content = ""
                for line in response.iter_lines():
                    if line:
                        line = line.decode('utf-8')
                        if line.startswith('data: '):
                            chunk_data = line[6:]
                            if chunk_data.strip() == '[DONE]':
                                break
                            try:
                                chunk = json.loads(chunk_data)
                                if "choices" in chunk and len(chunk.get("choices", [])) > 0:
                                    delta = chunk["choices"][0].get("delta", {})
                                    chunk_content = delta.get("content", "")
                                    if chunk_content:
                                        content += chunk_content
                            except:
                                pass

                if content:
                    result.response_content = content[:200]
                    result.output_tokens = len(content)
                    if result.time_cost > 0:
                        result.speed = result.output_tokens / result.time_cost
                    result.available = True
                    if progress_callback:
                        progress_callback(f"{display_name}: 测试完成")
                else:
                    result.response_content = "(无文本输出)"
                    result.output_tokens = 0
            else:
                try:
                    error_data = response.json()
                    if "error" in error_data:
                        result.error_message = error_data["error"].get("message", response.text[:100])
                    elif "msg" in error_data:
                        result.error_message = error_data["msg"]
                    else:
                        result.error_message = response.text[:100]
                except:
                    result.error_message = f"HTTP {response.status_code}: {response.text[:100]}"

        except requests.exceptions.Timeout:
            result.error_message = "请求超时"
        except requests.exceptions.ConnectionError:
            result.error_message = "连接失败，请检查API地址"
        except requests.exceptions.RequestException as e:
            result.error_message = f"请求错误: {str(e)[:50]}"
        except Exception as e:
            result.error_message = f"未知错误: {str(e)[:50]}"

        return result


class APIConfig:
    def __init__(self, name: str, alias: str, api_key: str, api_url: str, model_name: str = ""):
        self.name = name
        self.alias = alias
        self.api_key = api_key
        self.api_url = api_url
        self.model_name = model_name if model_name else name

    def to_dict(self):
        return {
            "name": self.name,
            "alias": self.alias,
            "api_key": self.api_key,
            "api_url": self.api_url,
            "model_name": self.model_name
        }

    @classmethod
    def from_dict(cls, data):
        name = data.get("name", "")
        model_name = data.get("model_name") or data.get("model") or name
        return cls(
            name=name,
            alias=data.get("alias", ""),
            api_key=data.get("api_key", ""),
            api_url=data.get("api_url", ""),
            model_name=model_name
        )


class ConfigManager:
    def __init__(self, config_file: str = "api_configs.json"):
        self.config_file = config_file
        self.legacy_file = "api_config.json"
        self.apis: List[APIConfig] = []
        self.load()

    def load(self):
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    self.apis = [APIConfig.from_dict(item) for item in data.get("apis", [])]
            except Exception as e:
                print(f"加载配置失败: {e}")
                self.apis = []
        elif os.path.exists(self.legacy_file):
            try:
                with open(self.legacy_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    if isinstance(data, list):
                        self.apis = []
                        for item in data:
                            api = APIConfig(
                                name=item.get("name", ""),
                                alias="",
                                api_key=item.get("api_key", ""),
                                api_url=item.get("api_url", ""),
                                model_name=item.get("model", item.get("name", ""))
                            )
                            self.apis.append(api)
            except Exception as e:
                print(f"加载旧配置失败: {e}")
                self.apis = []
        else:
            self.apis = []

    def save(self):
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump({
                    "apis": [api.to_dict() for api in self.apis]
                }, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"保存配置失败: {e}")
            return False

    def add_api(self, name: str, alias: str, api_key: str, api_url: str, model_name: str = "") -> tuple[bool, str]:
        if not name.strip():
            return False, "模型名称不能为空"
        if not api_key.strip():
            return False, "API Key不能为空"
        if not api_url.strip():
            return False, "API地址不能为空"

        for api in self.apis:
            if api.name == name.strip():
                return False, "该模型名称已存在"

        final_model_name = model_name.strip() if model_name.strip() else name.strip()

        api = APIConfig(
            name=name.strip(),
            alias=alias.strip(),
            api_key=api_key.strip(),
            api_url=api_url.strip(),
            model_name=final_model_name
        )
        self.apis.append(api)

        if self.save():
            return True, "添加成功"
        return False, "保存失败"

    def update_api(self, old_name: str, name: str, alias: str, api_key: str, api_url: str, model_name: str = "") -> tuple[bool, str]:
        for i, api in enumerate(self.apis):
            if api.name == old_name:
                if name.strip() != old_name:
                    for other in self.apis:
                        if other.name == name.strip() and other.name != old_name:
                            return False, "该模型名称已存在"

                final_model_name = model_name.strip() if model_name.strip() else name.strip()

                self.apis[i].name = name.strip()
                self.apis[i].alias = alias.strip()
                self.apis[i].api_key = api_key.strip()
                self.apis[i].api_url = api_url.strip()
                self.apis[i].model_name = final_model_name

                if self.save():
                    return True, "更新成功"
                return False, "保存失败"
        return False, "未找到该API配置"

    def remove_api(self, name: str) -> tuple[bool, str]:
        for i, api in enumerate(self.apis):
            if api.name == name:
                del self.apis[i]
                if self.save():
                    return True, "删除成功"
                return False, "保存失败"
        return False, "未找到该API配置"

    def get_all_apis(self) -> List[APIConfig]:
        return self.apis.copy()

    def get_api_by_name(self, name: str) -> Optional[APIConfig]:
        for api in self.apis:
            if api.name == name:
                return api
        return None


class AnalyzeThread(QThread):
    result_ready = pyqtSignal(str)
    finished = pyqtSignal()

    def __init__(self, parent, chat_text, config, timeout=30):
        super().__init__(parent)
        self.chat_text = chat_text
        self.config = config
        self.timeout = timeout

    def run(self):
        try:
            result = self._call_api_with_timeout()
            self.result_ready.emit(result)
        except Exception as e:
            self.result_ready.emit(f"ERROR: {str(e)}")
        finally:
            self.finished.emit()

    def _call_api_with_timeout(self):
        import requests
        import json as json_lib

        api_url = self.config.get("api_url", "").strip()
        api_key = self.config.get("api_key", "").strip()
        model = self.config.get("model", "").strip() or self.config.get("name", "").strip()

        if not api_url or not api_key or not model:
            return "ERROR: 请先在API管理中配置完整的API信息"

        today = datetime.now()
        today_str = f"{today.month}月{today.day}日"
        weekday_names = ['周日', '周一', '周二', '周三', '周四', '周五', '周六']
        today_weekday = weekday_names[int(today.strftime('%w'))]

        system_prompt = f'''你是一个工作记录分析助手。根据聊天记录，识别谁在什么日期做了什么工作。

姓名微信名对照：
昵称A→张三，昵称B→李四，昵称C→王五

工作内容填写规则（按优先级）：
1. 地点优先：如客户现场、办公室、远程等
2. 其次项目名称：如项目A、项目B、项目C等
3. 最后才用具体事件描述

返回JSON数组格式：[{{"name":"姓名","date":"3月17日","work":"工作内容"}}]
日期格式：3月XX日，如3月17日
重要：当前日期是{today_str}，今天是{today_weekday}

日期推断规则：
- 如果聊天中提到"下周一"、"下周二"等，指下周的几，要跨到下周：
  - 如果今天是周日，下一是明天，下二是后天...
  - 如果今天是周一，下一是明天，下二是后天...
  - 如果今天是周二到周六，下一是下周一的日期...
- 如果聊天中提到"周一"、"周二"等（不带"下"），直接根据"今天是{today_weekday}"推断：
  - 如果今天是周一，则"周一"=今天，"周二"=明天，以此类推
  - 如果今天是周二，则"周一"=昨天，"周二"=今天，"周三"=明天
  - 以此类推，计算出具体的日期
- 如果聊天中提到"明天"，根据今天是{today_weekday}推断明天是哪天

只返回JSON数组，不要其他文字'''

        user_prompt = f"当前日期：{today_str}（{today_weekday}）\n聊天记录：\n{self.chat_text}"

        base_url = api_url.rstrip("/")
        model_lower = model.lower()
        is_claude = "claude" in model_lower

        if "/messages" in base_url or "/chat/completions" in base_url:
            url = base_url
        elif base_url.endswith("/v1"):
            url = base_url + "/chat/completions"
        elif is_claude:
            url = base_url.rstrip("/") + "/v1/messages"
        else:
            url = base_url + "/v1/chat/completions"

        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36"
        }

        if is_claude:
            headers["anthropic-version"] = "2023-06-01"

        if is_claude:
            payload = {
                "model": model,
                "messages": [
                    {"role": "user", "content": system_prompt + "\n\n" + user_prompt}
                ],
                "max_tokens": 2048
            }
        else:
            payload = {
                "model": model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt}
                ],
                "max_tokens": 2048
            }

        # 加入 stream=True，与测试脚本一致，避免长响应被服务器断连
        payload["stream"] = True

        try:
            response = requests.post(url, headers=headers, json=payload,
                                     timeout=self.timeout, stream=True)
            response.raise_for_status()
        except requests.exceptions.HTTPError as e:
            return f"ERROR: HTTP {response.status_code}: {response.text[:500]} (URL: {url})"
        except requests.exceptions.RequestException as e:
            return f"ERROR: {str(e)} (URL: {url})"
        except Exception as e:
            return f"ERROR: {str(e)} (URL: {url})"

        # 逐块读取流式响应
        import json as _json
        content = ""
        try:
            for line in response.iter_lines():
                if line:
                    line = line.decode("utf-8")
                    if line.startswith("data: "):
                        chunk_data = line[6:]
                        if chunk_data.strip() == "[DONE]":
                            break
                        try:
                            chunk = _json.loads(chunk_data)
                            if "choices" in chunk and chunk["choices"]:
                                delta = chunk["choices"][0].get("delta", {})
                                content += delta.get("content", "")
                        except Exception:
                            pass
        except Exception as e:
            return f"ERROR: 读取流式响应失败: {str(e)}"

        if not content:
            return "ERROR: API返回为空"

        return content


class ApiConfigDialog(QDialog):
    def __init__(self, config=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("API配置")
        self.setMinimumSize(400, 300)
        
        layout = QVBoxLayout(self)
        
        layout.addWidget(QLabel("配置名称:"))
        self.name_edit = QLineEdit()
        if config:
            self.name_edit.setText(config.get("name", ""))
        layout.addWidget(self.name_edit)
        
        layout.addWidget(QLabel("API地址:"))
        self.url_edit = QLineEdit()
        self.url_edit.setPlaceholderText("https://...")
        if config:
            self.url_edit.setText(config.get("api_url", ""))
        layout.addWidget(self.url_edit)
        
        layout.addWidget(QLabel("API Key:"))
        self.key_edit = QLineEdit()
        self.key_edit.setPlaceholderText("sk-...")
        self.key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        if config:
            self.key_edit.setText(config.get("api_key", ""))
        layout.addWidget(self.key_edit)
        
        layout.addWidget(QLabel("模型:"))
        self.model_edit = QLineEdit()
        self.model_edit.setPlaceholderText("kimi k2.5")
        if config:
            self.model_edit.setText(config.get("model", ""))
        layout.addWidget(self.model_edit)
        
        layout.addStretch()
        
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()
        
        cancel_btn = QPushButton("取消")
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(cancel_btn)
        
        save_btn = QPushButton("保存")
        save_btn.clicked.connect(self.save_config)
        btn_layout.addWidget(save_btn)
        
        layout.addLayout(btn_layout)
    
    def save_config(self):
        self.accept()
    
    def get_config(self):
        return {
            "name": self.name_edit.text().strip(),
            "api_url": self.url_edit.text().strip(),
            "api_key": self.key_edit.text().strip(),
            "model": self.model_edit.text().strip()
        }


class TextEditorDialog(QDialog):
    def __init__(self, title, text, text_edit, parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumSize(600, 500)
        self.text_edit_ref = text_edit
        
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        
        self.text_edit = QTextEdit()
        self.text_edit.setPlainText(text)
        layout.addWidget(self.text_edit)
        
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()
        
        close_btn = QPushButton("关闭并保存")
        close_btn.clicked.connect(self.close_and_save)
        btn_layout.addWidget(close_btn)
        
        layout.addLayout(btn_layout)
        
        QTimer.singleShot(50, self.text_edit.setFocus)
    
    def close_and_save(self):
        self.text_edit_ref.setPlainText(self.text_edit.toPlainText())
        self.close()


class ClickableTextEdit(QTextEdit):
    def __init__(self, title, parent=None):
        super().__init__(parent)
        self.title = title
    
    def mouseDoubleClickEvent(self, event):
        main_window = self.window()
        if hasattr(main_window, 'open_text_editor'):
            main_window.open_text_editor(self.title, self)
        super().mouseDoubleClickEvent(event)


class SelectableTableWidget(QTableWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSelectionMode(QTableWidget.SelectionMode.ExtendedSelection)
        self.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectItems)

    def mouseReleaseEvent(self, event: QMouseEvent):
        super().mouseReleaseEvent(event)
        selected_text = ""
        for item in self.selectedItems():
            if selected_text:
                selected_text += " "
            selected_text += item.text()
        if selected_text:
            clipboard = QApplication.clipboard()
            clipboard.setText(selected_text)

CONFIG_FILE = "api_config.json"
EXCEL_FILE = "work26.xlsx"
WINDOW_CONFIG_FILE = "window_state.json"

NAME_WECHAT_MAP = {
    "昵称A": "张三",
    "昵称B": "李四",
    "昵称C": "王五",
}

DATE_HEADERS = {
    "3月14日": 2, "3月15日": 3, "3月16日": 4, "3月17日": 5,
    "3月18日": 6, "3月19日": 7, "3月20日": 8, "3月21日": 9
}

class WorkReporter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("工作汇报AI分析工具")
        self.setGeometry(100, 100, 1200, 800)
        self.configs = []
        self.last_selected_index = 0
        self.old_columns_hidden = False
        self.text_editor_dialog = None
        self.installEventFilter(self)
        self.setup_ui()
        self.setup_stylesheet()
        self.load_window_state()
        self.load_configs()
        self.refresh_config_list()
        self.load_excel_table()
        if self.old_columns_hidden:
            self.hide_old_columns(restore_state=True)
            
        self.add_week_dates(auto=True)
        
        self.monitoring = False
        self.last_clipboard_text = ""
        self.monitor_timer = None

    def toggle_clipboard_monitor(self):
        if self.monitoring:
            self.monitoring = False
            if self.monitor_timer:
                self.monitor_timer.stop()
                self.monitor_timer = None
            self.monitor_btn.setText("开始监测")
            self.monitor_btn.setProperty("role", "warning")
            self.monitor_btn.style().unpolish(self.monitor_btn)
            self.monitor_btn.style().polish(self.monitor_btn)
        else:
            self.monitoring = True
            try:
                import pyperclip
                self.last_clipboard_text = pyperclip.paste()
            except Exception:
                self.last_clipboard_text = QApplication.clipboard().text()
            self.monitor_timer = QTimer(self)
            self.monitor_timer.timeout.connect(self.check_clipboard)
            self.monitor_timer.start(500)
            self.monitor_btn.setText("停止监测")
            self.monitor_btn.setProperty("role", "danger")
            self.monitor_btn.style().unpolish(self.monitor_btn)
            self.monitor_btn.style().polish(self.monitor_btn)

    def check_clipboard(self):
        if not self.monitoring:
            return
        try:
            import pyperclip
            current_text = pyperclip.paste()
        except Exception:
            current_text = QApplication.clipboard().text()
        if current_text and current_text != self.last_clipboard_text:
            self.last_clipboard_text = current_text
            current_input = self.chat_input.toPlainText()
            if current_input.strip():
                self.chat_input.append(current_text)
            else:
                self.chat_input.setPlainText(current_text)

    def closeEvent(self, event: QCloseEvent):
        self.save_window_state()
        event.accept()

    def open_text_editor(self, title, text_edit):
        if hasattr(self, 'text_editor_dialog') and self.text_editor_dialog is not None:
            self.text_editor_dialog.close()
        self.text_editor_dialog = TextEditorDialog(title, text_edit.toPlainText(), text_edit, self)
        self.text_editor_dialog.show()

    def setup_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)

        config_row = QHBoxLayout()
        config_row.addWidget(QLabel("API配置:"))
        self.config_combo = QComboBox()
        self.config_combo.setMinimumWidth(200)
        self.config_combo.currentIndexChanged.connect(self.on_config_selected)
        config_row.addWidget(self.config_combo)
        self.api_manager_btn = QPushButton("API管理")
        self.api_manager_btn.setProperty("role", "secondary")
        self.api_manager_btn.clicked.connect(self.open_api_manager)
        config_row.addWidget(self.api_manager_btn)
        self.monitor_btn = QPushButton("开始监测")
        self.monitor_btn.setProperty("role", "warning")
        self.monitor_btn.clicked.connect(self.toggle_clipboard_monitor)
        config_row.addWidget(self.monitor_btn)
        self.close_btn = QPushButton("关闭程序")
        self.close_btn.setProperty("role", "danger")
        self.close_btn.clicked.connect(self.close)
        config_row.addWidget(self.close_btn)
        config_row.addStretch()
        main_layout.addLayout(config_row)

        split_layout = QHBoxLayout()
        split_layout.setContentsMargins(0, 0, 0, 0)
        split_layout.setSpacing(2)

        left_col = QWidget()
        left_col_layout = QVBoxLayout(left_col)
        left_col_layout.setContentsMargins(0, 0, 0, 0)
        left_col_layout.setSpacing(2)

        left_col_layout.addWidget(QLabel("聊天记录输入:"))
        btn_row1 = QHBoxLayout()
        btn_row1.setSpacing(2)
        self.copy_btn = QPushButton("📋 一键粘贴")
        self.copy_btn.setProperty("role", "secondary")
        self.copy_btn.clicked.connect(self.paste_from_clipboard)
        btn_row1.addWidget(self.copy_btn)
        self.analyze_btn = QPushButton("✨ 分析写入Excel")
        self.analyze_btn.setProperty("role", "primary")
        self.analyze_btn.clicked.connect(self.analyze_and_write)
        btn_row1.addWidget(self.analyze_btn)
        btn_row1.addStretch()
        left_col_layout.addLayout(btn_row1)

        self.chat_input = ClickableTextEdit("编辑聊天记录")
        self.chat_input.setPlaceholderText("粘贴微信聊天记录...")
        self.chat_input.setFixedHeight(250)
        left_col_layout.addWidget(self.chat_input)

        left_col_layout.addWidget(QLabel("AI分析结果:"))
        btn_row2 = QHBoxLayout()
        btn_row2.setSpacing(2)
        self.no_task_btn = QPushButton("📊 今日无任务")
        self.no_task_btn.setProperty("role", "warning")
        self.no_task_btn.clicked.connect(self.show_no_task_people)
        btn_row2.addWidget(self.no_task_btn)
        self.clear_btn = QPushButton("🗑️ 清空文本")
        self.clear_btn.setProperty("role", "secondary")
        self.clear_btn.clicked.connect(self.clear_texts)
        btn_row2.addWidget(self.clear_btn)
        btn_row2.addStretch()
        left_col_layout.addLayout(btn_row2)

        self.result_display = ClickableTextEdit("查看AI分析结果")
        self.result_display.setFixedHeight(250)
        left_col_layout.addWidget(self.result_display)
        left_col_layout.addStretch()

        split_layout.addWidget(left_col, 1)

        right_col = QWidget()
        right_col_layout = QVBoxLayout(right_col)
        right_col_layout.setContentsMargins(0, 0, 0, 0)
        right_col_layout.setSpacing(2)

        right_col_layout.addWidget(QLabel("Excel数据预览:"))
        btn_row3 = QHBoxLayout()
        btn_row3.setSpacing(2)
        self.hide_old_btn = QPushButton("👁️ 隐藏历史列")
        self.hide_old_btn.setProperty("role", "secondary")
        self.hide_old_btn.clicked.connect(self.hide_old_columns)
        btn_row3.addWidget(self.hide_old_btn)
        self.add_week_btn = QPushButton("📅 添加一周日期")
        self.add_week_btn.setProperty("role", "secondary")
        self.add_week_btn.clicked.connect(self.add_week_dates)
        btn_row3.addWidget(self.add_week_btn)
        self.refresh_btn = QPushButton("🔄 刷新表格")
        self.refresh_btn.setProperty("role", "secondary")
        self.refresh_btn.clicked.connect(self.load_excel_table)
        btn_row3.addWidget(self.refresh_btn)
        btn_row3.addStretch()
        right_col_layout.addLayout(btn_row3)

        self.excel_table = SelectableTableWidget()
        self.excel_table.setEditTriggers(QTableWidget.EditTrigger.DoubleClicked | QTableWidget.EditTrigger.EditKeyPressed | QTableWidget.EditTrigger.AnyKeyPressed)
        self.excel_table.itemChanged.connect(self.auto_save_cell)
        right_col_layout.addWidget(self.excel_table, 1)

        split_layout.addWidget(right_col, 3)
        main_layout.addLayout(split_layout, 1)

    def setup_stylesheet(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f7fa;
            }
            QWidget {
                font-family: "Microsoft YaHei", "Segoe UI", sans-serif;
            }
            QPushButton {
                padding: 8px 16px;
                border: none;
                border-radius: 8px;
                font-size: 13px;
                font-weight: 500;
            }
            QPushButton[role="primary"] {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #667eea, stop:1 #764ba2);
                color: white;
            }
            QPushButton[role="primary"]:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #7c8ff5, stop:1 #8a5db3);
            }
            QPushButton[role="primary"]:pressed {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #5a6fd6, stop:1 #6a4294);
            }
            QPushButton[role="secondary"] {
                background: #ffffff;
                color: #4a5568;
                border: 1px solid #e2e8f0;
            }
            QPushButton[role="secondary"]:hover {
                background: #f7fafc;
                border-color: #cbd5e0;
                color: #2d3748;
            }
            QPushButton[role="secondary"]:pressed {
                background: #edf2f7;
            }
            QPushButton[role="success"] {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #48bb78, stop:1 #38a169);
                color: white;
            }
            QPushButton[role="success"]:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #68d391, stop:1 #48bb78);
            }
            QPushButton[role="success"]:pressed {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #38a169, stop:1 #2f855a);
            }
            QPushButton[role="warning"] {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #f6ad55, stop:1 #ed8936);
                color: white;
            }
            QPushButton[role="warning"]:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #fbd38d, stop:1 #f6ad55);
            }
            QPushButton[role="warning"]:pressed {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #dd6b20, stop:1 #c05621);
            }
            QPushButton[role="danger"] {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #fc8181, stop:1 #f56565);
                color: white;
            }
            QPushButton[role="danger"]:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #feb2b2, stop:1 #fc8181);
            }
            QPushButton[role="danger"]:pressed {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #e53e3e, stop:1 #c53030);
            }
            QPushButton:disabled {
                background: #e2e8f0;
                color: #a0aec0;
            }
            QTextEdit, QLineEdit {
                border: 1px solid #e2e8f0;
                border-radius: 8px;
                padding: 10px 12px;
                font-size: 13px;
                background-color: white;
            }
            QTextEdit:focus, QLineEdit:focus {
                border-color: #667eea;
                border-width: 2px;
            }
            QLabel {
                font-size: 13px;
                color: #2d3748;
                font-weight: 600;
            }
            QComboBox {
                border: 1px solid #e2e8f0;
                border-radius: 8px;
                padding: 8px 12px;
                font-size: 13px;
                background-color: white;
            }
            QComboBox:hover {
                border-color: #667eea;
            }
            QComboBox::drop-down {
                border: none;
                width: 24px;
            }
            QComboBox::down-arrow {
                image: none;
                border-left: 5px solid transparent;
                border-right: 5px solid transparent;
                border-top: 6px solid #718096;
            }
            QTableWidget {
                border: 1px solid #e2e8f0;
                border-radius: 8px;
                background-color: white;
                gridline-color: #f1f5f9;
                font-size: 13px;
            }
            QTableWidget::item {
                padding: 10px;
                border-bottom: 1px solid #f1f5f9;
                font-size: 13px;
            }
            QTableWidget::item:selected {
                background-color: #edf2f7;
                color: #667eea;
            }
            QTableWidget QLineEdit {
                padding: 2px 5px;
                border-radius: 0px;
            }
            QHeaderView::section {
                background-color: #f8fafc;
                padding: 10px;
                border: none;
                border-bottom: 2px solid #e2e8f0;
                border-right: 1px solid #f1f5f9;
                font-weight: 600;
                color: #4a5568;
            }
            QScrollBar:vertical {
                width: 8px;
                background: #f8fafc;
                border-radius: 4px;
            }
            QScrollBar::handle:vertical {
                background: #cbd5e0;
                border-radius: 4px;
                min-height: 30px;
            }
            QScrollBar::handle:vertical:hover {
                background: #a0aec0;
            }
            QScrollBar:horizontal {
                height: 8px;
                background: #f8fafc;
                border-radius: 4px;
            }
            QScrollBar::handle:horizontal {
                background: #cbd5e0;
                border-radius: 4px;
                min-width: 30px;
            }
            QMessageBox {
                background-color: white;
            }
        """)

    def load_configs(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, list):
                        self.configs = sorted(data, key=lambda c: c.get("name", "").lower())
                    else:
                        self.configs = []
            except Exception:
                self.configs = []

    def refresh_config_list(self):
        self.config_combo.blockSignals(True)
        self.config_combo.clear()
        for c in self.configs:
            self.config_combo.addItem(c.get("name", "未命名"))
        self.config_combo.blockSignals(False)
        
        if self.configs:
            index = max(0, min(self.last_selected_index, len(self.configs) - 1))
            self.config_combo.setCurrentIndex(index)
            self.on_config_selected(index)

    def load_window_state(self):
        if os.path.exists(WINDOW_CONFIG_FILE):
            try:
                with open(WINDOW_CONFIG_FILE, "r", encoding="utf-8") as f:
                    state = json.load(f)
                x = state.get("x", 100)
                y = state.get("y", 100)
                width = state.get("width", 1200)
                height = state.get("height", 800)
                self.setGeometry(x, y, width, height)
                self.last_selected_index = state.get("last_selected_index", 0)
                self.old_columns_hidden = state.get("old_columns_hidden", False)
            except Exception:
                pass

    def save_window_state(self):
        geometry = self.geometry()
        state = {
            "x": geometry.x(),
            "y": geometry.y(),
            "width": geometry.width(),
            "height": geometry.height(),
            "last_selected_index": self.last_selected_index,
            "old_columns_hidden": self.old_columns_hidden
        }
        with open(WINDOW_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)

    def load_excel_table(self):
        if not os.path.exists(EXCEL_FILE):
            return
        try:
            wb = load_workbook(EXCEL_FILE)
            ws = wb.active
            cols = ws.max_column
            
            data_rows = []
            for r in range(2, ws.max_row + 1):
                first_cell = ws.cell(r, 1).value
                if first_cell and str(first_cell).strip():
                    data_rows.append(r)
            
            row_count = len(data_rows)
            
            self.excel_table.setRowCount(row_count)
            self.excel_table.setColumnCount(cols)
            
            header_labels = []
            for c in range(1, cols + 1):
                value = ws.cell(1, c).value
                header_labels.append(str(value) if value else "")
            self.excel_table.setHorizontalHeaderLabels(header_labels)
            
            self.excel_table.blockSignals(True)
            for idx, r in enumerate(data_rows):
                for c in range(1, cols + 1):
                    value = ws.cell(r, c).value
                    if value is None:
                        value = ""
                    item = QTableWidgetItem(str(value))
                    item.setData(Qt.ItemDataRole.UserRole, (r, c))
                    self.excel_table.setItem(idx, c - 1, item)
            
            self.excel_table.resizeColumnsToContents()
            for row in range(self.excel_table.rowCount()):
                self.excel_table.setRowHeight(row, 50)
            self.excel_table.blockSignals(False)
            wb.close()
        except Exception:
            pass

    def on_config_selected(self, index):
        self.last_selected_index = index

    def call_ai(self, chat_text):
        index = self.config_combo.currentIndex()
        if not (0 <= index < len(self.configs)):
            return f"ERROR: 请先在API管理中配置API"
        config = self.configs[index]
        api_url = config.get("api_url", "").strip()
        api_key = config.get("api_key", "").strip()
        model = config.get("model", "").strip() or config.get("name", "").strip()
        
        if not api_url or not api_key or not model:
            return f"ERROR: 请先在API管理中配置完整的API信息"
        
        today = datetime.now()
        today_str = f"{today.month}月{today.day}日"
        weekday_names = ['周日', '周一', '周二', '周三', '周四', '周五', '周六']
        today_weekday = weekday_names[int(today.strftime('%w'))]
        
        system_prompt = f'''你是一个工作记录分析助手。根据聊天记录，识别谁在什么日期做了什么工作。

姓名微信名对照：
昵称A→张三，昵称B→李四，昵称C→王五

工作内容填写规则（按优先级）：
1. 地点优先：如客户现场、办公室、远程等
2. 其次项目名称：如项目A、项目B、项目C等
3. 最后才用具体事件描述

返回JSON数组格式：[{{"name":"姓名","date":"3月17日","work":"工作内容"}}]
日期格式：3月XX日，如3月17日
重要：当前日期是{today_str}，今天是{today_weekday}

日期推断规则：
- 如果聊天中提到"下周一"、"下周二"等，指下周的几，要跨到下周：
  - 如果今天是周日，下一是明天，下二是后天...
  - 如果今天是周一，下一是明天，下二是后天...
  - 如果今天是周二到周六，下一是下周一的日期...
- 如果聊天中提到"周一"、"周二"等（不带"下"），直接根据"今天是{today_weekday}"推断：
  - 如果今天是周一，则"周一"=今天，"周二"=明天，以此类推
  - 如果今天是周二，则"周一"=昨天，"周二"=今天，"周三"=明天
  - 以此类推，计算出具体的日期
- 如果聊天中提到"明天"，根据今天是{today_weekday}推断明天是哪天

只返回JSON数组，不要其他文字'''

        user_prompt = f"当前日期：{today_str}（{today_weekday}）\n聊天记录：\n{chat_text}"
        
        base_url = api_url.rstrip("/")
        
        model_lower = model.lower()
        is_claude = "claude" in model_lower
        
        if "/messages" in base_url or "/chat/completions" in base_url:
            url = base_url
        elif base_url.endswith("/v1"):
            url = base_url + "/chat/completions"
        else:
            url = base_url + "/v1/chat/completions"
        
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36"
        }
        
        if is_claude:
            headers["anthropic-version"] = "2023-06-01"
        
        if is_claude:
            data = {
                "model": model,
                "messages": [
                    {"role": "user", "content": system_prompt + "\n\n" + user_prompt}
                ],
                "max_tokens": 2048
            }
        else:
            data = {
                "model": model,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt}
                ],
                "max_tokens": 2048
            }
        
        try:
            response = requests.post(url, headers=headers, json=data, timeout=60, stream=True)
            if response.status_code != 200:
                return f"ERROR: HTTP {response.status_code}: {response.text[:500]}"
            
            content = ""
            for line in response.iter_lines():
                if line:
                    line = line.decode('utf-8')
                    if line.startswith('data: '):
                        chunk_data = line[6:]
                        if chunk_data.strip() == '[DONE]':
                            break
                        try:
                            chunk = json.loads(chunk_data)
                            if "choices" in chunk and len(chunk.get("choices", [])) > 0:
                                delta = chunk["choices"][0].get("delta", {})
                                chunk_content = delta.get("content", "")
                                if chunk_content:
                                    content += chunk_content
                        except:
                            pass
            
            if not content:
                return f"ERROR: API返回为空"
            
            return content
        except Exception as e:
            return f"ERROR: {str(e)}"

    def write_to_excel(self, results):
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        name_row_map = {}
        for row_idx in range(2, ws.max_row + 1):
            name = ws.cell(row_idx, 1).value
            if name:
                name_row_map[name] = row_idx
        
        date_col_map = {}
        for col_idx in range(2, ws.max_column + 1):
            date_val = ws.cell(1, col_idx).value
            if date_val:
                date_str = str(date_val)
                date_col_map[date_str] = col_idx
                match = re.search(r'(\d+)月(\d+)日', date_str)
                if match:
                    date_col_map[f"{match.group(1)}月{match.group(2)}日"] = col_idx
        
        merged_results = {}
        for item in results:
            name = item.get("name", "")
            date_str = item.get("date", "")
            work = item.get("work", "").strip()
            
            col_idx = None
            if date_str in date_col_map:
                col_idx = date_col_map[date_str]
            elif date_str == "今天":
                today = datetime.now()
                today_date = f"{today.month}月{today.day}日"
                if today_date in date_col_map:
                    col_idx = date_col_map[today_date]
            else:
                match = re.search(r'(\d+)月(\d+)日', date_str)
                if match:
                    simple_date = f"{match.group(1)}月{match.group(2)}日"
                    if simple_date in date_col_map:
                        col_idx = date_col_map[simple_date]
            
            if col_idx and name in name_row_map:
                key = (name, col_idx)
                if key not in merged_results:
                    merged_results[key] = []
                merged_results[key].append(work)
        
        written_count = 0
        for (name, col_idx), works in merged_results.items():
            row_idx = name_row_map[name]
            existing = ws.cell(row_idx, col_idx).value
            existing_str = str(existing).strip() if existing else ""
            existing_list = existing_str.split() if existing_str else []
            
            new_works = []
            for work in works:
                if work not in existing_list:
                    new_works.append(work)
            
            if new_works:
                if existing_str:
                    new_value = existing_str + " " + " ".join(new_works)
                else:
                    new_value = " ".join(new_works)
                ws.cell(row_idx, col_idx).value = new_value
                written_count += 1
                print(f"DEBUG: Wrote '{new_value}' to row {row_idx}, col {col_idx}")
        
        print(f"DEBUG: Total written: {written_count}")
        wb.save(EXCEL_FILE)

    def analyze_and_write(self):
        chat_text = self.chat_input.toPlainText().strip()
        if not chat_text:
            QMessageBox.warning(self, "警告", "请输入聊天记录")
            return

        index = self.config_combo.currentIndex()
        if not (0 <= index < len(self.configs)):
            QMessageBox.warning(self, "警告", "请先在API管理中配置API")
            return

        self.analyze_btn.setEnabled(False)
        self.analyze_btn.setText("分析中...")
        self.result_display.setPlainText("正在分析，请稍候...")

        config = self.configs[index]
        timeout = 40

        self.analyze_thread = AnalyzeThread(self, chat_text, config, timeout)
        self.analyze_thread.result_ready.connect(self._on_analyze_result)
        self.analyze_thread.finished.connect(self._on_analyze_finished)
        self.analyze_thread.start()

    def _on_analyze_result(self, result):
        if result.startswith("ERROR:"):
            self.result_display.setPlainText(result)
            QMessageBox.critical(self, "API错误", result)
            return

        match = re.search(r'\[.*\]', result, re.DOTALL)
        if match:
            try:
                results = json.loads(match.group())
                self.write_to_excel(results)
                self.load_excel_table()

                display_text = ""
                for item in results:
                    name = item.get("name", "")
                    date_str = item.get("date", "")
                    work = item.get("work", "")
                    week_match = re.search(r'周[一二三四五六日]', date_str)
                    weekday = week_match.group() if week_match else ""
                    display_text += f"姓名：{name}\n日期：{date_str} {weekday}\n工作：{work}\n\n"

                self.result_display.setPlainText(display_text)
                self.chat_input.clear()
                success_box = QMessageBox(self)
                success_box.setWindowTitle("成功")
                success_box.setText("已写入Excel")
                success_box.setIcon(QMessageBox.Icon.Information)
                success_box.setStandardButtons(QMessageBox.StandardButton.Ok)
                QTimer.singleShot(3000, success_box.accept)
                success_box.exec()
            except Exception as e:
                self.result_display.setPlainText(result)
                QMessageBox.warning(self, "错误", f"解析结果失败: {str(e)}")
        else:
            self.result_display.setPlainText(result)
            QMessageBox.warning(self, "错误", "AI返回格式不正确，请查看右侧结果")

    def _on_analyze_finished(self):
        self.analyze_btn.setEnabled(True)
        self.analyze_btn.setText("✨ 分析写入Excel")

    def clear_texts(self):
        self.chat_input.clear()
        self.result_display.clear()

    def paste_from_clipboard(self):
        clipboard = QApplication.clipboard()
        text = clipboard.text()
        if text:
            current_text = self.chat_input.toPlainText()
            if current_text:
                self.chat_input.setPlainText(current_text + "\n" + text)
            else:
                self.chat_input.setPlainText(text)

    def hide_old_columns(self, restore_state=False):
        if restore_state:
            hide = self.old_columns_hidden
        else:
            self.old_columns_hidden = not self.old_columns_hidden
            hide = self.old_columns_hidden
        
        today = datetime.now()
        today_month = today.month
        today_day = today.day
        
        for col_idx in range(self.excel_table.columnCount()):
            header_item = self.excel_table.horizontalHeaderItem(col_idx)
            if header_item:
                header_text = header_item.text()
                match = re.search(r'(\d+)月(\d+)日', header_text)
                if match:
                    month = int(match.group(1))
                    day = int(match.group(2))
                    if month < today_month or (month == today_month and day < today_day):
                        self.excel_table.setColumnHidden(col_idx, hide)

    def add_week_dates(self, auto=False):
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        existing_dates = set()
        for col_idx in range(2, ws.max_column + 1):
            date_val = ws.cell(1, col_idx).value
            if date_val:
                existing_dates.add(str(date_val))
        
        weekday_names = ['周日', '周一', '周二', '周三', '周四', '周五', '周六']
        today = datetime.now()
        new_dates_added = 0
        
        for i in range(7):
            future_date = today + timedelta(days=i)
            month = future_date.month
            day = future_date.day
            weekday = weekday_names[int(future_date.strftime('%w'))]
            date_str = f"{month}月{day}日"
            date_display = f"{date_str}（{weekday}）"
            
            if date_display not in existing_dates:
                new_col = ws.max_column + 1
                ws.cell(1, new_col).value = date_display
                new_dates_added += 1
        
        wb.save(EXCEL_FILE)
        wb.close()
        
        self.load_excel_table()
        
        if not auto:
            if new_dates_added > 0:
                QMessageBox.information(self, "成功", f"已添加 {new_dates_added} 个新日期")
            else:
                QMessageBox.information(self, "提示", "未来7天日期已全部存在")

    def show_no_task_people(self):
        today = datetime.now()
        today_str = f"{today.month}月{today.day}日"
        
        col_idx = None
        for c in range(self.excel_table.columnCount()):
            header_item = self.excel_table.horizontalHeaderItem(c)
            if header_item and today_str in header_item.text():
                col_idx = c
                break
        
        if col_idx is None:
            QMessageBox.warning(self, "错误", f"未找到今天的日期列: {today_str}")
            return
        
        no_task_names = []
        for row_idx in range(self.excel_table.rowCount()):
            name_item = self.excel_table.item(row_idx, 0)
            work_item = self.excel_table.item(row_idx, col_idx)
            name = name_item.text() if name_item else ""
            work = work_item.text() if work_item else ""
            if name and not work:
                no_task_names.append(name)
        
        if no_task_names:
            msg = "今日无任务人员:\n\n" + "\n".join(no_task_names)
        else:
            msg = "今日所有人员都有任务"
        
        QMessageBox.information(self, "今日无任务", msg)

    def auto_save_cell(self, item):
        if not os.path.exists(EXCEL_FILE):
            return
        data = item.data(Qt.ItemDataRole.UserRole)
        if not data:
            return
        excel_row, excel_col = data
        try:
            wb = load_workbook(EXCEL_FILE)
            ws = wb.active
            ws.cell(excel_row, excel_col).value = item.text()
            wb.save(EXCEL_FILE)
            wb.close()
        except Exception as e:
            QMessageBox.critical(self, "错误", f"自动保存失败: {str(e)}")

    def open_api_manager(self):
        dialog = APIManagerDialog(self, self.configs, CONFIG_FILE)
        dialog.configs_updated.connect(self.on_api_configs_updated)
        dialog.exec()

    def on_api_configs_updated(self, new_configs):
        self.configs = new_configs
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(self.configs, f, ensure_ascii=False, indent=2)
        self.refresh_config_list()


class TestResult:
    def __init__(self, name, alias, available, error_message="", time_cost=0, output_tokens=0, speed=0, response_content=""):
        self.name = name
        self.alias = alias
        self.available = available
        self.error_message = error_message
        self.time_cost = time_cost
        self.output_tokens = output_tokens
        self.speed = speed
        self.response_content = response_content


class TestWorker(QThread):
    result_ready = pyqtSignal(TestResult)
    
    def __init__(self, parent, config, timeout=30):
        super().__init__(parent)
        self.config = config
        self.timeout = timeout
    
    def run(self):
        tester = APITester(timeout=self.timeout)
        result = tester.test_single_api(
            name=self.config.get("name", ""),
            alias=self.config.get("alias", ""),
            api_key=self.config.get("api_key", ""),
            api_url=self.config.get("api_url", ""),
            model_name=self.config.get("model", "") or self.config.get("name", "")
        )
        self.result_ready.emit(result)


class APIManagerDialog(QDialog):
    configs_updated = pyqtSignal(list)

    def __init__(self, parent=None, configs=None, config_file="api_config.json"):
        super().__init__(parent)
        self.setWindowTitle("API 管理与测试")
        self.setMinimumSize(1000, 600)
        self.configs = configs if configs is not None else []
        self.config_file = config_file
        self.tester = APITester(timeout=30)
        self._editing_name = None
        self.test_results = []
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(15)

        title_label = QLabel("API 管理与测试")
        title_label.setStyleSheet("font-size: 20px; font-weight: bold; color: #667eea;")
        layout.addWidget(title_label)

        content_widget = QWidget()
        content_layout = QHBoxLayout(content_widget)
        content_layout.setSpacing(20)
        content_layout.setContentsMargins(0, 0, 0, 0)

        left_panel = self.create_left_panel()
        content_layout.addWidget(left_panel, 1)

        right_panel = self.create_right_panel()
        content_layout.addWidget(right_panel, 2)

        layout.addWidget(content_widget, 1)

        self.refresh_api_list()

    def create_left_panel(self) -> QWidget:
        panel = QWidget()
        panel.setObjectName("card")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(15)

        input_group = QGroupBox("添加 / 编辑 API")
        input_layout = QGridLayout(input_group)
        input_layout.setSpacing(10)

        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("模型名称 (如: gpt-4)")
        input_layout.addWidget(QLabel("模型名称:"), 0, 0)
        input_layout.addWidget(self.name_input, 0, 1)

        self.alias_input = QLineEdit()
        self.alias_input.setPlaceholderText("别名 (如: GPT-4主账号)")
        input_layout.addWidget(QLabel("别名:"), 1, 0)
        input_layout.addWidget(self.alias_input, 1, 1)

        self.key_input = QLineEdit()
        self.key_input.setPlaceholderText("API Key")
        self.key_input.setEchoMode(QLineEdit.EchoMode.Password)
        input_layout.addWidget(QLabel("API Key:"), 3, 0)
        input_layout.addWidget(self.key_input, 3, 1)

        self.url_input = QLineEdit()
        self.url_input.setPlaceholderText("https://api.example.com/v1/chat/completions")
        input_layout.addWidget(QLabel("API 地址:"), 4, 0)
        input_layout.addWidget(self.url_input, 4, 1)

        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(10)

        self.add_btn = QPushButton("添加")
        self.add_btn.setProperty("role", "primary")
        self.add_btn.clicked.connect(self.add_api)
        btn_layout.addWidget(self.add_btn)

        self.update_btn = QPushButton("更新")
        self.update_btn.setProperty("role", "success")
        self.update_btn.clicked.connect(self.update_api)
        self.update_btn.setEnabled(False)
        btn_layout.addWidget(self.update_btn)

        self.clear_btn = QPushButton("清空输入")
        self.clear_btn.setProperty("role", "secondary")
        self.clear_btn.clicked.connect(self.clear_inputs)
        btn_layout.addWidget(self.clear_btn)

        input_layout.addLayout(btn_layout, 5, 0, 1, 2)
        layout.addWidget(input_group)

        api_list_group = QGroupBox("已配置的 API (双击编辑)")
        api_list_layout = QVBoxLayout(api_list_group)

        self.api_list = QListWidget()
        self.api_list.itemDoubleClicked.connect(self.edit_api)
        self.api_list.itemChanged.connect(self._on_item_checked)
        self.api_list.setSpacing(3)
        api_list_layout.addWidget(self.api_list)

        list_btn_layout = QHBoxLayout()
        list_btn_layout.setSpacing(10)

        self.delete_btn = QPushButton("删除选中")
        self.delete_btn.setProperty("role", "danger")
        self.delete_btn.clicked.connect(self.delete_selected)
        list_btn_layout.addWidget(self.delete_btn)

        self.select_all_btn = QPushButton("全选")
        self.select_all_btn.setProperty("role", "secondary")
        self.select_all_btn.clicked.connect(self._select_all)
        list_btn_layout.addWidget(self.select_all_btn)

        self.deselect_all_btn = QPushButton("取消全选")
        self.deselect_all_btn.setProperty("role", "secondary")
        self.deselect_all_btn.clicked.connect(self._deselect_all)
        list_btn_layout.addWidget(self.deselect_all_btn)

        api_list_layout.addLayout(list_btn_layout)
        layout.addWidget(api_list_group)

        return panel

    def create_right_panel(self) -> QWidget:
        panel = QWidget()
        panel.setObjectName("card")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(15)

        test_btn_layout = QHBoxLayout()
        test_btn_layout.setSpacing(10)

        self.test_selected_btn = QPushButton("测试选中")
        self.test_selected_btn.setProperty("role", "success")
        self.test_selected_btn.clicked.connect(self.test_selected)
        test_btn_layout.addWidget(self.test_selected_btn)

        self.test_all_btn = QPushButton("测试全部")
        self.test_all_btn.setProperty("role", "success")
        self.test_all_btn.clicked.connect(self.test_all)
        test_btn_layout.addWidget(self.test_all_btn)

        self.status_label = QLabel("已选择: 0 个")
        self.status_label.setStyleSheet("color: #666666; font-size: 13px;")
        test_btn_layout.addWidget(self.status_label)

        timeout_label = QLabel("超时(秒):")
        timeout_label.setStyleSheet("color: #666666; font-size: 13px;")
        test_btn_layout.addWidget(timeout_label)

        self.timeout_input = QLineEdit("30")
        self.timeout_input.setMaximumWidth(60)
        self.timeout_input.setStyleSheet("border: 1px solid #e2e8f0; border-radius: 4px; padding: 4px 8px;")
        test_btn_layout.addWidget(self.timeout_input)

        self.stop_test_btn = QPushButton("停止测试")
        self.stop_test_btn.setProperty("role", "danger")
        self.stop_test_btn.clicked.connect(self.stop_test)
        self.stop_test_btn.setEnabled(False)
        test_btn_layout.addWidget(self.stop_test_btn)

        test_btn_layout.addStretch()

        layout.addLayout(test_btn_layout)

        result_group = QGroupBox("测试结果")
        result_layout = QVBoxLayout(result_group)

        self.result_table = QTableWidget()
        self.result_table.setColumnCount(7)
        self.result_table.setHorizontalHeaderLabels(["状态", "名称", "别名", "可用性", "耗时(秒)", "Token", "速度"])
        self.result_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.result_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.result_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.result_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.result_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self.result_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.result_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeMode.ResizeToContents)
        self.result_table.setAlternatingRowColors(True)
        self.result_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        result_layout.addWidget(self.result_table)

        layout.addWidget(result_group)

        log_group = QGroupBox("日志")
        log_layout = QVBoxLayout(log_group)

        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        log_layout.addWidget(self.log_text)

        layout.addWidget(log_group)

        return panel

    def refresh_api_list(self):
        self.api_list.clear()
        sorted_configs = sorted(self.configs, key=lambda c: c.get("name", "").lower())
        for cfg in sorted_configs:
            name = cfg.get("name", "")
            item = QListWidgetItem(name)
            item.setData(Qt.ItemDataRole.UserRole, cfg.get("name", ""))
            item.setCheckState(Qt.CheckState.Unchecked)
            self.api_list.addItem(item)
        self._update_selection_status()
        self.log(f"已加载 {len(self.configs)} 个API配置")

    def _update_selection_status(self):
        checked_count = sum(1 for i in range(self.api_list.count()) if self.api_list.item(i).checkState() == Qt.CheckState.Checked)
        self.status_label.setText(f"已选择: {checked_count} 个")

    def log(self, message: str):
        timestamp = time.strftime("%H:%M:%S")
        if "成功" in message or "完成" in message or "√" in message:
            color = "#34C759"
        elif "失败" in message or "错误" in message or "✗" in message:
            color = "#FF3B30"
        elif "正在" in message or "测试" in message:
            color = "#DCDCAA"
        elif message.startswith("="):
            color = "#808080"
        else:
            color = "#666666"
        self.log_text.append(f'<span style="color: #808080;">[{timestamp}]</span> <span style="color: {color};">{message}</span>')

    def edit_api(self, item):
        api_name = item.data(Qt.ItemDataRole.UserRole)
        cfg = next((c for c in self.configs if c.get("name") == api_name), None)
        if cfg:
            self._editing_name = cfg.get("name", "")
            self.name_input.setText(cfg.get("model", "") or cfg.get("name", ""))
            self.alias_input.setText(cfg.get("alias", ""))
            self.key_input.setText(cfg.get("api_key", ""))
            self.url_input.setText(cfg.get("api_url", ""))
            self.add_btn.setEnabled(False)
            self.update_btn.setEnabled(True)
            self.log(f"正在编辑: {cfg.get('alias') or cfg.get('name', '')}")

    def add_api(self):
        name = self.name_input.text().strip()
        alias = self.alias_input.text().strip()
        api_key = self.key_input.text().strip()
        api_url = self.url_input.text().strip()

        if not name:
            self.log("✗ 模型名称不能为空")
            QMessageBox.critical(self, "添加失败", "模型名称不能为空")
            return
        if not api_key:
            self.log("✗ API Key不能为空")
            QMessageBox.critical(self, "添加失败", "API Key不能为空")
            return
        if not api_url:
            self.log("✗ API地址不能为空")
            QMessageBox.critical(self, "添加失败", "API地址不能为空")
            return

        for cfg in self.configs:
            if cfg.get("name") == name:
                self.log("✗ 该模型名称已存在")
                QMessageBox.critical(self, "添加失败", "该模型名称已存在")
                return

        new_config = {
            "name": name,
            "alias": alias,
            "api_key": api_key,
            "api_url": api_url
        }
        self.configs.append(new_config)
        self.save_configs()
        self.log(f"√ 添加成功: {name}")
        self.refresh_api_list()
        self.clear_inputs()

    def update_api(self):
        if not self._editing_name:
            self.log("✗ 未选择要更新的API")
            return

        name = self.name_input.text().strip()
        alias = self.alias_input.text().strip()
        api_key = self.key_input.text().strip()
        api_url = self.url_input.text().strip()

        for i, cfg in enumerate(self.configs):
            if cfg.get("name") == self._editing_name:
                if name != self._editing_name:
                    for other in self.configs:
                        if other.get("name") == name:
                            self.log("✗ 该模型名称已存在")
                            QMessageBox.critical(self, "更新失败", "该模型名称已存在")
                            return

                self.configs[i] = {
                    "name": name,
                    "alias": alias,
                    "api_key": api_key,
                    "api_url": api_url
                }
                self.save_configs()
                self.log(f"√ 更新成功: {name}")
                self.refresh_api_list()
                self.clear_inputs()
                self.add_btn.setEnabled(True)
                self.update_btn.setEnabled(False)
                return

        self.log("✗ 未找到该API配置")

    def delete_selected(self):
        checked_names = []
        for i in range(self.api_list.count()):
            item = self.api_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                api_name = item.data(Qt.ItemDataRole.UserRole)
                checked_names.append(api_name)

        if not checked_names:
            self.log("✗ 请先选择要删除的API")
            return

        reply = QMessageBox.question(
            self, "确认删除",
            f"确定删除选中的 {len(checked_names)} 个API配置?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )

        if reply != QMessageBox.StandardButton.Yes:
            return

        self.configs = [c for c in self.configs if c.get("name") not in checked_names]
        self.save_configs()
        for name in checked_names:
            self.log(f"√ 已删除: {name}")

        self.refresh_api_list()

    def save_configs(self):
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.configs, f, ensure_ascii=False, indent=2)
            self.configs_updated.emit(self.configs)
        except Exception as e:
            QMessageBox.critical(self, "错误", f"保存配置失败: {str(e)}")

    def clear_inputs(self):
        self.name_input.clear()
        self.alias_input.clear()
        self.key_input.clear()
        self.url_input.clear()
        self.add_btn.setEnabled(True)
        self.update_btn.setEnabled(False)
        self._editing_name = None

    def _on_item_checked(self, item):
        self._update_selection_status()

    def _select_all(self):
        for i in range(self.api_list.count()):
            self.api_list.item(i).setCheckState(Qt.CheckState.Checked)
        self._update_selection_status()

    def _deselect_all(self):
        for i in range(self.api_list.count()):
            self.api_list.item(i).setCheckState(Qt.CheckState.Unchecked)
        self._update_selection_status()

    def clear_results(self):
        self.result_table.setRowCount(0)

    def test_selected(self):
        checked_names = []
        for i in range(self.api_list.count()):
            item = self.api_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                api_name = item.data(Qt.ItemDataRole.UserRole)
                checked_names.append(api_name)

        if not checked_names:
            self.log("✗ 请先选择要测试的API")
            QMessageBox.warning(self, "提示", "请先选择要测试的API")
            return

        apis_to_test = [cfg for cfg in self.configs if cfg.get("name") in checked_names]

        if not apis_to_test:
            self.log("✗ 没有有效的API配置")
            return

        try:
            timeout = int(self.timeout_input.text())
            if timeout <= 0:
                timeout = 30
        except ValueError:
            timeout = 30

        self.clear_results()
        self.log("=" * 50)
        self.log(f"开始测试 {len(apis_to_test)} 个API (超时: {timeout}秒)...")

        self._set_testing_state(True)
        self.active_workers = []
        self.stop_requested = False

        for cfg in apis_to_test:
            worker = TestWorker(self, cfg, timeout)
            worker.result_ready.connect(self.handle_result)
            self.active_workers.append(worker)

        for worker in self.active_workers:
            worker.start()

    def stop_test(self):
        self.stop_requested = True
        self.log("⚠ 已请求停止测试...")
        for worker in self.active_workers:
            if worker.isRunning():
                worker.terminate()
                worker.wait()
        self.active_workers = []
        self._set_testing_state(False)
        self.log("测试已停止")

    def test_all(self):
        if not self.configs:
            self.log("✗ 没有可测试的API配置")
            QMessageBox.warning(self, "提示", "请先添加API配置")
            return

        for i in range(self.api_list.count()):
            self.api_list.item(i).setCheckState(Qt.CheckState.Checked)

        self._update_selection_status()
        self.test_selected()

    def handle_result(self, result: TestResult):
        if self.stop_requested:
            return
            
        row = self.result_table.rowCount()
        self.result_table.insertRow(row)

        status_icon = "●" if result.available else "○"
        available_text = "可用" if result.available else "不可用"
        time_str = f"{result.time_cost:.2f}" if result.time_cost > 0 else "-"
        token_str = str(result.output_tokens) if result.output_tokens > 0 else "-"
        speed_str = f"{result.speed:.2f}" if result.speed > 0 else "-"
        alias_display = result.alias if result.alias else "-"

        self.result_table.setItem(row, 0, QTableWidgetItem(status_icon))
        self.result_table.setItem(row, 1, QTableWidgetItem(result.name))
        self.result_table.setItem(row, 2, QTableWidgetItem(alias_display))
        self.result_table.setItem(row, 3, QTableWidgetItem(available_text))
        self.result_table.setItem(row, 4, QTableWidgetItem(time_str))
        self.result_table.setItem(row, 5, QTableWidgetItem(token_str))
        self.result_table.setItem(row, 6, QTableWidgetItem(speed_str))

        if result.available:
            for col in range(7):
                self.result_table.item(row, col).setBackground(QColor("#D4EDDA"))
                self.result_table.item(row, col).setForeground(QColor("#155724"))
        else:
            for col in range(7):
                self.result_table.item(row, col).setBackground(QColor("#F8D7DA"))
                self.result_table.item(row, col).setForeground(QColor("#721C24"))

        self.result_table.resizeRowsToContents()
        self.sort_results()

    def handle_test_finished(self):
        self._set_testing_state(False)
        self.active_workers = []
        self.stop_requested = False
        self.log("=" * 50)
        self.log("测试完成!")

        self.sort_results()

        row_count = self.result_table.rowCount()
        available_count = 0
        for row in range(row_count):
            if self.result_table.item(row, 3).text() == "可用":
                available_count += 1

        self.log(f"结果: {available_count}/{row_count} 个API可用")

    def sort_results(self):
        rows = []
        for row in range(self.result_table.rowCount()):
            row_data = []
            for col in range(7):
                item = self.result_table.item(row, col)
                row_data.append(item.text() if item else "")
            rows.append(row_data)

        def sort_key(row_data):
            time_str = row_data[2]
            try:
                time_cost = float(time_str) if time_str != "-" else float('inf')
            except ValueError:
                time_cost = float('inf')
            available = row_data[3] == "可用"
            return (not available, time_cost)

        rows.sort(key=sort_key)

        self.result_table.setRowCount(0)
        for row_data in rows:
            row = self.result_table.rowCount()
            self.result_table.insertRow(row)
            for col, text in enumerate(row_data):
                item = QTableWidgetItem(text)
                if col < 7:
                    if row_data[3] == "可用":
                        item.setBackground(QColor("#D4EDDA"))
                        item.setForeground(QColor("#155724"))
                    else:
                        item.setBackground(QColor("#F8D7DA"))
                        item.setForeground(QColor("#721C24"))
                self.result_table.setItem(row, col, item)
        self.result_table.resizeRowsToContents()

    def _set_testing_state(self, testing: bool):
        self.test_selected_btn.setEnabled(not testing)
        self.test_all_btn.setEnabled(not testing)
        self.stop_test_btn.setEnabled(testing)
        self.add_btn.setEnabled(not testing)
        self.delete_btn.setEnabled(not testing)


def main():
    app = QApplication(sys.argv)
    app.setWindowIcon(QIcon(os.path.join(os.path.dirname(__file__), "work_reporter.ico")))
    window = WorkReporter()
    window.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
