import sys
import os
import re
import requests
import json
from datetime import datetime, timedelta
from fuzzywuzzy import fuzz
from fuzzywuzzy import process
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLineEdit, QPushButton, QTextEdit, QFileDialog, QLabel,
    QMessageBox, QScrollArea, QInputDialog
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt5.QtGui import QFont, QTextDocument, QColor

# ===================== 配置项 =====================
DIFY_API_KEY = "app-BUb9iIAAS7exSderxvT6IDnp"
DIFY_API_URL = "https://api.dify.ai/v1/chat-messages"
# 模糊匹配阈值（0-100，值越低匹配越宽松，建议60-80）
FUZZY_MATCH_THRESHOLD = 70  

# ===================== 核心工具函数 =====================
def parse_chinese_date(date_str):
    """解析中文日期为 YYYY-MM-DD 格式（仅提取年月日）"""
    if not date_str:
        return None
    pattern = r'(\d{4})年(\d{1,2})月(\d{1,2})[号日]?'
    match = re.search(pattern, date_str)
    if match:
        year, month, day = match.groups()
        month = month.zfill(2)
        day = day.zfill(2)
        return f"{year}-{month}-{day}"
    return None

def is_target_modify_date(file_path, target_date):
    """
    筛选逻辑：仅判断文件修改日期的「年月日」是否匹配
    保留时分秒用于后续排序
    """
    if not target_date:
        return True
    if not os.path.exists(file_path):
        return False
    
    try:
        # 获取完整修改时间戳
        modify_ts = os.path.getmtime(file_path)
        # 拆分：修改日期（年月日） + 修改时间（时分秒）
        file_modify_datetime = datetime.fromtimestamp(modify_ts)
        file_modify_date = file_modify_datetime.strftime("%Y-%m-%d")  # 仅年月日
        file_modify_time = file_modify_datetime.strftime("%H:%M:%S")  # 仅时分秒
        
        # 目标日期格式化
        target_date_format = datetime.strptime(target_date, "%Y-%m-%d").strftime("%Y-%m-%d")
        
        # 仅比较年月日
        is_match = (file_modify_date == target_date_format)
        # 详细日志：展示完整修改时间
        print(f"【日期校验】文件：{os.path.basename(file_path)} | 完整修改时间：{file_modify_datetime} | 目标日期：{target_date_format} | 匹配：{is_match}")
        return is_match
    except Exception as e:
        print(f"【日期校验错误】{e} | 文件：{file_path}")
        return False

def parse_query_intent(query):
    """解析用户指令：提取日期+排序类型"""
    intent = {
        "target_date": None,
        "keyword": "",
        "sort_type": "normal",  # earliest(最早修改) / latest(最晚修改)
        "action": "open"
    }
    
    # 提取目标日期（仅年月日）
    intent["target_date"] = parse_chinese_date(query)
    
    # 提取排序类型（按完整修改时间排序）
    if "最晚" in query:
        intent["sort_type"] = "latest"
        print(f"【指令解析】识别到'最晚'，按完整修改时间（年月日时分秒）降序排序")
    elif "最早" in query:
        intent["sort_type"] = "earliest"
        print(f"【指令解析】识别到'最早'，按完整修改时间（年月日时分秒）升序排序")
    
    # 清理关键词
    temp_query = query
    temp_query = re.sub(r'\d{4}年\d{1,2}月\d{1,2}[号日]?', "", temp_query)
    remove_words = [
        "帮我", "我", "打开", "找", "查找", "文件", "的", 
        "最早", "最晚", "包含", "含", "里面有", "有", "他把",
        "总结", "内容", "讲了什么", "是什么"  # 新增总结相关无关词
    ]
    for word in remove_words:
        temp_query = temp_query.replace(word, "")
    intent["keyword"] = temp_query.strip()
    
    print(f"【指令解析】关键词：{intent['keyword']} | 目标日期：{intent['target_date']}")
    return intent

# ===================== 文件内容读取+总结函数 =====================
def read_file_content(file_path):
    """读取不同类型文件的内容（用于总结）"""
    content = ""
    ext = os.path.splitext(file_path)[1].lower()
    try:
        if ext == ".pdf":
            import PyPDF2
            with open(file_path, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                content = "\n".join([page.extract_text() or "" for page in reader.pages])
        elif ext == ".docx":
            import docx
            doc = docx.Document(file_path)
            content = "\n".join([para.text for para in doc.paragraphs])
        elif ext == ".doc":
            import docx2txt
            content = docx2txt.process(file_path)
        elif ext in [".xlsx", ".xls"]:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, read_only=True)
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    content += " ".join([str(cell) for cell in row if cell]) + "\n"
        elif ext in [".ppt", ".pptx"]:
            from pptx import Presentation
            prs = Presentation(file_path)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        content += shape.text + "\n"
        else:
            # 普通文本文件
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
        return content.strip()
    except Exception as e:
        print(f"【内容读取失败】{e} | 文件：{file_path}")
        return ""

def summarize_content(content, keyword):
    """调用Dify智能体总结内容（基于关键词）"""
    if not content:
        return "无法读取文件内容，无法总结"
    
    # 优化总结指令，强制AI聚焦关键词
    summary_query = f"""请严格按照以下要求处理：
1. 只从提供的内容中提取与「{keyword}」相关的信息；
2. 不要添加内容中没有的信息，不要编造；
3. 用简洁的语言总结，不要冗余。

内容：
{content[:8000]}"""  # 限制内容长度（避免超限）
    
    # 调用Dify的对话API做内容总结
    headers = {
        "Authorization": f"Bearer {DIFY_API_KEY}",
        "Content-Type": "application/json; charset=utf-8"
    }
    data = {
        "query": summary_query,
        "conversation_id": "",
        "response_mode": "blocking",
        "user": "local_user_001"
    }
    try:
        response = requests.post(DIFY_API_URL, headers=headers, json=data, timeout=30)
        response.raise_for_status()
        result = response.json()
        return result.get("answer", "无法总结内容")
    except Exception as e:
        print(f"【总结失败】{e}")
        return f"总结失败：{str(e)}"

# ===================== 文件检索核心函数（模糊匹配+内容检索） =====================
def search_local_files(filters, query_intent):
    """
    核心逻辑：
    1. 筛选：修改日期（年月日）匹配目标日期
    2. 排序：按完整修改时间（年月日时分秒）升序/降序 + 匹配相似度
    3. 检索：支持文件名+文件内容模糊匹配关键词
    4. 保留所有时分秒信息
    """
    keyword = query_intent["keyword"]
    target_date = query_intent["target_date"]
    sort_type = query_intent["sort_type"]
    target_path = parse_file_path(filters["file_path"], get_user_documents_dir())

    matched_files = []
    skip_dirs = [".git", "node_modules", "venv", "__pycache__", ".vscode", ".idea"]

    print(f"\n===== 检索参数 ======")
    print(f"目标日期：{target_date} | 排序类型：{sort_type} | 检索目录：{target_path} | 关键词：{keyword}")

    # 遍历目录（无深度限制）
    for root, dirs, files in os.walk(target_path):
        dirs[:] = [d for d in dirs if d not in skip_dirs]
        
        for file_name in files:
            file_path = os.path.join(root, file_name)
            
            # 跳过隐藏文件
            if os.path.basename(file_path).startswith("."):
                continue

            # 第一步：筛选修改日期匹配的文件
            if not is_target_modify_date(file_path, target_date):
                continue

            # 第二步：关键词模糊匹配（核心优化）
            name_match = False
            content_match = False
            match_type = "无匹配"
            similarity_score = 0

            # 文件名模糊匹配
            if keyword:
                name_similarity = fuzz.partial_ratio(keyword.lower(), file_name.lower())
                name_match = name_similarity >= FUZZY_MATCH_THRESHOLD
                if name_match:
                    similarity_score = name_similarity
                    match_type = f"文件名模糊匹配（相似度：{similarity_score}%）"
                    print(f"【文件名匹配】文件：{file_name} | 关键词：{keyword} | 相似度：{similarity_score}%")

            # 如果文件名不匹配，尝试内容模糊匹配
            if not name_match and keyword:
                ext = os.path.splitext(file_path)[1].lower()
                # 支持内容检索的文件类型
                text_exts = [".txt", ".docx", ".doc", ".pdf", ".md", ".py", ".json", ".csv", ".xlsx", ".xls", ".ppt", ".pptx"]
                if ext in text_exts:
                    try:
                        content = read_file_content(file_path)
                        if content:
                            # 内容模糊匹配（优先匹配完整段落）
                            content_similarity = fuzz.partial_ratio(keyword.lower(), content.lower())
                            content_match = content_similarity >= FUZZY_MATCH_THRESHOLD
                            if content_match:
                                similarity_score = content_similarity
                                match_type = f"内容模糊匹配（相似度：{similarity_score}%）"
                                print(f"【内容匹配】文件：{file_name} | 关键词：{keyword} | 相似度：{similarity_score}%")
                    except Exception as e:
                        print(f"【内容读取失败】{e} | 文件：{file_path}")

            # 无关键词时默认匹配
            if not keyword:
                name_match = True
                match_type = "无关键词匹配"
                similarity_score = 100

            # 匹配成功才加入结果
            if name_match or content_match:
                try:
                    # 获取完整的修改时间信息
                    modify_ts = os.path.getmtime(file_path)  # 时间戳（用于排序）
                    modify_datetime = datetime.fromtimestamp(modify_ts)  # 完整datetime对象
                    modify_full = modify_datetime.strftime("%Y-%m-%d %H:%M:%S")  # 完整时间字符串
                    modify_date = modify_datetime.strftime("%Y-%m-%d")  # 仅日期
                    modify_time = modify_datetime.strftime("%H:%M:%S")  # 仅时间

                    # 构造文件信息（新增相似度字段）
                    file_info = {
                        "name": file_name,
                        "path": file_path,
                        "modify_full": modify_full,  # 完整修改时间：2025-06-13 15:02:32
                        "modify_date": modify_date,  # 修改日期：2025-06-13
                        "modify_time": modify_time,  # 修改时间：15:02:32
                        "modify_ts": modify_ts,      # 时间戳（用于精准排序）
                        "type": get_file_type(file_path),
                        "match_type": match_type,    # 匹配类型：文件名模糊匹配/内容模糊匹配
                        "similarity": similarity_score  # 相似度分数（用于排序）
                    }
                    matched_files.append(file_info)

                    # 打印有效文件（含完整时间+匹配类型+相似度）
                    print(f"【有效文件】{file_name} | 完整修改时间：{modify_full} | {match_type}")

                except Exception as e:
                    print(f"【读取文件信息错误】{e} | 文件：{file_path}")
                    continue

    # 核心排序：先按相似度，再按修改时间
    if sort_type == "earliest":
        # 最早修改 + 相似度高优先
        matched_files.sort(key=lambda x: (x["modify_ts"], -x["similarity"]))
        if matched_files:
            print(f"\n【排序结果】最早修改且相似度最高的文件：{matched_files[0]['name']} | {matched_files[0]['modify_full']} | {matched_files[0]['match_type']}")
    elif sort_type == "latest":
        # 最晚修改 + 相似度高优先
        matched_files.sort(key=lambda x: (-x["modify_ts"], -x["similarity"]))
        if matched_files:
            print(f"\n【排序结果】最晚修改且相似度最高的文件：{matched_files[0]['name']} | {matched_files[0]['modify_full']} | {matched_files[0]['match_type']}")

    # 打印最终匹配列表
    print(f"\n===== 最终匹配结果（共{len(matched_files)}个）=====")
    for idx, f in enumerate(matched_files):
        print(f"{idx+1}. {f['name']} | 完整修改时间：{f['modify_full']} | {f['match_type']}")

    # 返回排序后的结果（取第一个用于打开/总结操作）
    return [matched_files[0]] if matched_files else []

# ===================== 辅助函数 =====================
def get_file_type(file_path):
    """获取文件类型描述"""
    ext = os.path.splitext(file_path)[1].lower()
    type_map = {
        ".docx": "Word文档(.docx)", ".doc": "Word文档(.doc)", 
        ".pdf": "PDF文档(.pdf)", ".txt": "文本文件(.txt)",
        ".xlsx": "Excel表格(.xlsx)", ".xls": "Excel表格(.xls)",
        ".ppt": "PPT演示文稿(.ppt)", ".pptx": "PPT演示文稿(.pptx)",
        ".md": "Markdown文件(.md)", ".py": "Python文件(.py)",
        ".json": "JSON文件(.json)", ".csv": "CSV文件(.csv)"
    }
    return type_map.get(ext, f"其他文件({ext})")

def get_user_documents_dir():
    """获取系统文档目录"""
    if sys.platform == "win32":
        return os.path.join(os.environ["USERPROFILE"], "Documents")
    elif sys.platform == "darwin":
        return os.path.join(os.environ["HOME"], "Documents")
    else:
        return os.path.join(os.environ["HOME"], "Documents")

def parse_file_path(path_str, root_dir):
    """解析文件路径（兼容桌面/下载等快捷路径）"""
    if path_str == "无" or not path_str:
        return root_dir
    user_dir = os.path.expanduser("~")
    path_map = {
        "桌面": os.path.join(user_dir, "Desktop"),
        "下载": os.path.join(user_dir, "Downloads"),
        "文档": os.path.join(user_dir, "Documents"),
        "音乐": os.path.join(user_dir, "Music"),
        "图片": os.path.join(user_dir, "Pictures"),
        "视频": os.path.join(user_dir, "Videos")
    }
    return path_map.get(path_str, path_str)

def parse_date(date_str):
    """兼容解析日期字符串"""
    if date_str == "无" or not date_str:
        return ""
    pattern = r'(\d{4})年(\d{1,2})月(\d{1,2})[号日]?'
    match = re.search(pattern, date_str)
    if match:
        year, month, day = match.groups()
        return f"{year}年{month}月{day}日"
    return date_str

def parse_time_range(time_str):
    return "" if time_str == "无" or not time_str else time_str

def parse_keyword(keyword_str):
    return keyword_str.strip()

def parse_file_type(type_str):
    type_map = {
        "PPT": "ppt,pptx", "Excel": "xls,xlsx", "Word": "doc,docx",
        "PDF": "pdf", "txt": "txt", "文本": "txt", "图片": "jpg,jpeg,png,gif,bmp",
        "视频": "mp4,avi,mkv,flv,wmv", "音频": "mp3,wav,flac,ogg"
    }
    return type_map.get(type_str, type_str) if type_str != "无" and type_str else ""

def parse_file_size(size_str):
    if size_str == "无" or not size_str:
        return ""
    size_str = size_str.replace("大于", ">").replace("小于", "<").replace("到", "-")
    return size_str

def parse_priority(priority_str):
    valid_priorities = ["latest", "earliest", "normal"]
    return priority_str if priority_str in valid_priorities else "normal"

def parse_file_status(status_str):
    valid_status = ["readonly", "hidden", "modified", "created"]
    return status_str if status_str in valid_status else ""

def parse_natural_time(time_desc):
    today = datetime.now().date()
    if time_desc == "昨天":
        return {
            "start": (today - timedelta(days=1)).strftime("%Y-%m-%d 00:00:00"),
            "end": (today - timedelta(days=1)).strftime("%Y-%m-%d 23:59:59")
        }
    elif time_desc == "前天":
        return {
            "start": (today - timedelta(days=2)).strftime("%Y-%m-%d 00:00:00"),
            "end": (today - timedelta(days=2)).strftime("%Y-%m-%d 23:59:59")
        }
    elif time_desc == "上周":
        return {
            "start": (today - timedelta(days=7)).strftime("%Y-%m-%d 00:00:00"),
            "end": today.strftime("%Y-%m-%d 23:59:59")
        }
    elif time_desc == "本月":
        return {
            "start": today.replace(day=1).strftime("%Y-%m-%d 00:00:00"),
            "end": today.strftime("%Y-%m-%d 23:59:59")
        }
    else:
        return None

# ===================== 文件打开函数 =====================
def open_file_by_path(file_path):
    """优化的文件打开函数（处理占用问题）"""
    try:
        file_path = os.path.abspath(file_path)
        if sys.platform == "win32":
            file_path = file_path.replace("/", "\\")
        
        if not os.path.exists(file_path):
            return False, f"文件不存在：{file_path}"
        
        # 检查文件是否被占用
        try:
            with open(file_path, 'rb'):
                pass
        except PermissionError:
            # 仅定位文件位置
            import subprocess
            subprocess.Popen(f'explorer /select,"{file_path}"', shell=True, creationflags=subprocess.SW_HIDE)
            return True, f"文件被其他程序占用，已定位到文件位置：{os.path.basename(file_path)}"

        # 正常打开文件+定位位置
        os.startfile(file_path)
        import subprocess
        subprocess.Popen(f'explorer /select,"{file_path}"', shell=True, creationflags=subprocess.SW_HIDE)
        
        return True, f"成功打开：{os.path.basename(file_path)} | 路径：{file_path}"

    except Exception as e:
        try:
            # 兜底：仅定位文件
            import subprocess
            subprocess.Popen(f'explorer /select,"{file_path}"', shell=True, creationflags=subprocess.SW_HIDE)
            return True, f"打开失败（{str(e)}），已定位到文件位置：{os.path.basename(file_path)}"
        except:
            return False, f"打开失败：{str(e)} | 路径：{file_path}"

# ===================== 线程类 =====================
class SearchThread(QThread):
    stream_signal = pyqtSignal(str)
    parse_signal = pyqtSignal(dict, dict)
    error_signal = pyqtSignal(str)

    def __init__(self, query, root_dir):
        super().__init__()
        self.query = query
        self.root_dir = root_dir
        self.is_running = True

    def run(self):
        try:
            query_intent = parse_query_intent(self.query)
            os.environ['NO_PROXY'] = 'api.dify.ai'
            headers = {
                "Authorization": f"Bearer {DIFY_API_KEY}",
                "Content-Type": "application/json; charset=utf-8"
            }
            data = {
                "query": self.query,
                "conversation_id": "",
                "response_mode": "streaming",
                "inputs": {},
                "user": "local_user_001"
            }

            response = requests.post(
                url=DIFY_API_URL,
                headers=headers,
                json=data,
                timeout=60,
                verify=False,
                stream=True
            )
            response.raise_for_status()

            full_answer = ""
            for line in response.iter_lines():
                if not self.is_running:
                    break
                if line:
                    line = line.decode('utf-8')
                    if line.startswith('data: '):
                        json_str = line[6:]
                        try:
                            chunk = json.loads(json_str)
                            if chunk.get("event") == "agent_message" and chunk.get("answer"):
                                full_answer += chunk["answer"]
                                self.stream_signal.emit(full_answer)
                        except json.JSONDecodeError:
                            continue

            try:
                clean_answer = full_answer.strip().replace('\\', '')
                if not clean_answer.startswith('{'):
                    start_idx = clean_answer.find('{')
                    end_idx = clean_answer.rfind('}') + 1
                    if start_idx != -1 and end_idx != -1:
                        clean_answer = clean_answer[start_idx:end_idx]
                dify_result = json.loads(clean_answer)

                filters = {
                    "date": parse_date(dify_result.get("date", "无")),
                    "time_range": parse_time_range(dify_result.get("time_range", "无")),
                    "keyword": parse_keyword(dify_result.get("keyword", "无")),
                    "file_type": parse_file_type(dify_result.get("file_type", "无")),
                    "file_size": parse_file_size(dify_result.get("file_size", "无")),
                    "file_path": parse_file_path(dify_result.get("file_path", "无"), self.root_dir),
                    "priority": parse_priority(dify_result.get("priority", "normal")),
                    "file_status": parse_file_status(dify_result.get("file_status", "无")),
                    "action": dify_result.get("action", "open"),  # 新增action字段
                    "raw_query": self.query,
                    "root_dir": self.root_dir
                }
                self.parse_signal.emit(filters, query_intent)
            except:
                filters = {
                    "date": "无",
                    "time_range": "无",
                    "keyword": query_intent["keyword"],
                    "file_type": "",
                    "file_size": "无",
                    "file_path": self.root_dir,
                    "priority": "normal",
                    "file_status": "无",
                    "action": "open",  # 默认打开
                    "raw_query": self.query,
                    "root_dir": self.root_dir
                }
                self.parse_signal.emit(filters, query_intent)

        except Exception as e:
            query_intent = parse_query_intent(self.query)
            filters = {
                "date": "无",
                "time_range": "无",
                "keyword": query_intent["keyword"],
                "file_type": "",
                "file_size": "无",
                "file_path": self.root_dir,
                "priority": "normal",
                "file_status": "无",
                "action": "open",  # 默认打开
                "raw_query": self.query,
                "root_dir": self.root_dir
            }
            self.parse_signal.emit(filters, query_intent)
            self.error_signal.emit(f"Dify API调用失败，已使用本地解析：{str(e)}")

    def stop(self):
        self.is_running = False

# ===================== 主界面类 =====================
class FileSearchChatWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("文件检索助手 - 模糊匹配+内容总结版")
        self.setMinimumSize(900, 700)
        self.custom_search_dir = None
        self.current_stream_bubble = None

        # 显示控制台（用于查看日志）
        if sys.platform == "win32":
            import ctypes
            try:
                ctypes.windll.kernel32.AllocConsole()
                sys.stdout = open("CONOUT$", "w", encoding="utf-8")
                sys.stderr = open("CONOUT$", "w", encoding="utf-8")
            except:
                pass

        self.init_ui()

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # 标题区域
        title_layout = QVBoxLayout()
        title_label = QLabel("📄 文件检索助手（模糊匹配+内容总结）")
        title_label.setFont(QFont("微软雅黑", 16, QFont.Bold))
        title_label.setAlignment(Qt.AlignCenter)
        title_layout.addWidget(title_label)

        self.dir_label = QLabel(f"当前检索目录：{get_user_documents_dir()}")
        self.dir_label.setFont(QFont("微软雅黑", 9))
        self.dir_label.setStyleSheet("color: #666;")
        self.dir_label.setAlignment(Qt.AlignRight)
        title_layout.addWidget(self.dir_label)
        main_layout.addLayout(title_layout)

        # 聊天区域容器
        chat_container_wrapper = QWidget()
        chat_container_wrapper.setStyleSheet("""
            QWidget {
                border: 3px solid #409EFF;
                border-radius: 10px;
                background-color: #f8f9fa;
                padding: 10px;
            }
        """)
        chat_wrapper_layout = QVBoxLayout(chat_container_wrapper)
        chat_wrapper_layout.setContentsMargins(0, 0, 0, 0)
        chat_wrapper_layout.setSpacing(0)

        # 对话显示区域
        self.chat_scroll = QScrollArea()
        self.chat_scroll.setWidgetResizable(True)
        self.chat_scroll.setStyleSheet("""
            QScrollArea {
                border: none;
                background-color: transparent;
            }
            QScrollBar:vertical {
                width: 8px;
                background-color: #f0f0f0;
                border-radius: 4px;
            }
            QScrollBar::handle:vertical {
                background-color: #409EFF;
                border-radius: 4px;
            }
            QScrollBar::handle:vertical:hover {
                background-color: #66b1ff;
            }
        """)
        self.chat_container = QWidget()
        self.chat_container.setStyleSheet("background-color: transparent;")
        self.chat_layout = QVBoxLayout(self.chat_container)
        self.chat_layout.setAlignment(Qt.AlignTop)
        self.chat_layout.setSpacing(12)
        self.chat_scroll.setWidget(self.chat_container)
        chat_wrapper_layout.addWidget(self.chat_scroll, stretch=1)

        main_layout.addWidget(chat_container_wrapper, stretch=1)

        # 输入区域
        input_layout = QHBoxLayout()
        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText("示例1：帮我打开昨天写的毕业设计文档 | 示例2：总结软件工程讲义里的软件开发周期")
        self.input_edit.setFont(QFont("微软雅黑", 12))
        self.input_edit.setStyleSheet("""
            QLineEdit {
                border: 2px solid #409EFF;
                border-radius: 6px;
                padding: 8px 12px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #66b1ff;
                outline: none;
            }
        """)
        self.input_edit.returnPressed.connect(self.send_message)
        input_layout.addWidget(self.input_edit, stretch=1)

        dir_btn = QPushButton("选择目录")
        dir_btn.setFont(QFont("微软雅黑", 10))
        dir_btn.setStyleSheet("""
            QPushButton {
                background-color: #67C23A;
                color: white;
                border: none;
                border-radius: 6px;
                padding: 8px 15px;
                margin-right: 8px;
            }
            QPushButton:hover {
                background-color: #85CE61;
            }
        """)
        dir_btn.clicked.connect(self.choose_search_dir)
        input_layout.addWidget(dir_btn)

        send_btn = QPushButton("发送")
        send_btn.setFont(QFont("微软雅黑", 12))
        send_btn.setStyleSheet("""
            QPushButton {
                background-color: #409EFF;
                color: white;
                border: none;
                border-radius: 6px;
                padding: 8px 20px;
            }
            QPushButton:hover {
                background-color: #66b1ff;
            }
        """)
        send_btn.clicked.connect(self.send_message)
        input_layout.addWidget(send_btn)
        main_layout.addLayout(input_layout)

    def choose_search_dir(self):
        """选择自定义检索目录"""
        default_dir = self.custom_search_dir if self.custom_search_dir else get_user_documents_dir()
        dir_path = QFileDialog.getExistingDirectory(self, "选择检索目录", default_dir)

        if dir_path:
            if os.path.exists(dir_path) and os.access(dir_path, os.R_OK):
                self.custom_search_dir = dir_path
                self.dir_label.setText(f"当前检索目录：{dir_path}")
                tip_text = f"✅ 已切换检索目录为：\n{dir_path}"
                tip_layout, _ = self.add_chat_bubble(tip_text, is_user=False)
                self.chat_layout.addLayout(tip_layout)
                self.scroll_to_bottom()
            else:
                QMessageBox.warning(self, "警告", "无法访问该目录，请选择其他目录")
                self.custom_search_dir = None
                self.dir_label.setText(f"当前检索目录：{get_user_documents_dir()}")

    def add_chat_bubble(self, text, is_user):
        """创建聊天气泡"""
        bubble_layout = QHBoxLayout()
        bubble = QTextEdit()
        bubble.setText(text)
        bubble.setReadOnly(True)
        bubble.setFont(QFont("微软雅黑", 12))
        
        # 关闭滚动条
        bubble.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        bubble.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        
        # 自适应高度
        max_width = 600
        bubble.setMaximumWidth(max_width)
        bubble.setMinimumWidth(100)
        doc = QTextDocument(text)
        doc.setDefaultFont(bubble.font())
        doc.setTextWidth(max_width - 24)
        bubble.setFixedHeight(int(doc.size().height() + 20))
        
        # 气泡样式
        if is_user:
            bubble.setStyleSheet("""
                QTextEdit {
                    background-color: #E8F4FD;
                    color: #333;
                    border: 2px solid #409EFF;
                    border-radius: 12px;
                    padding: 10px 12px;
                    border-top-right-radius: 0px;
                }
            """)
            bubble_layout.setAlignment(Qt.AlignRight)
        else:
            bubble.setStyleSheet("""
                QTextEdit {
                    background-color: #F0F9EB;
                    color: #333;
                    border: 2px solid #67C23A;
                    border-radius: 12px;
                    padding: 10px 12px;
                    border-top-left-radius: 0px;
                }
            """)
            bubble_layout.setAlignment(Qt.AlignLeft)

        bubble_layout.addWidget(bubble)
        return bubble_layout, bubble

    def update_stream_bubble(self, text):
        """更新流式响应气泡"""
        if self.current_stream_bubble:
            max_width = 600
            doc = QTextDocument(text)
            doc.setDefaultFont(self.current_stream_bubble.font())
            doc.setTextWidth(max_width - 24)
            self.current_stream_bubble.setFixedHeight(int(doc.size().height() + 20))
            self.current_stream_bubble.setText(text)
            self.scroll_to_bottom()

    def scroll_to_bottom(self):
        """滚动到聊天底部"""
        QTimer.singleShot(50, lambda: self.chat_scroll.verticalScrollBar().setValue(
            self.chat_scroll.verticalScrollBar().maximum()
        ))

    def send_message(self):
        """发送检索指令"""
        query = self.input_edit.text().strip()
        if not query:
            QMessageBox.warning(self, "提示", "请输入检索指令！")
            return

        # 添加用户消息气泡
        user_layout, _ = self.add_chat_bubble(query, is_user=True)
        self.chat_layout.addLayout(user_layout)
        self.input_edit.clear()

        # 添加加载提示
        loading_text = "🔍 正在检索文件（模糊匹配+内容检索），请稍候..."
        loading_layout, loading_bubble = self.add_chat_bubble(loading_text, is_user=False)
        self.current_stream_bubble = loading_bubble
        self.chat_layout.addLayout(loading_layout)
        self.scroll_to_bottom()

        # 获取检索目录
        root_dir = self.custom_search_dir if self.custom_search_dir else get_user_documents_dir()

        # 启动检索线程
        self.search_thread = SearchThread(query, root_dir)
        self.search_thread.stream_signal.connect(self.update_stream_bubble)
        self.search_thread.parse_signal.connect(self.handle_search_result)
        self.search_thread.error_signal.connect(lambda err: self.handle_error(err, query))
        self.search_thread.start()

    def handle_search_result(self, filters, query_intent):
        """处理检索结果（支持打开/总结）"""
        # 移除加载提示
        for i in reversed(range(self.chat_layout.count())):
            item = self.chat_layout.itemAt(i)
            if isinstance(item, QHBoxLayout):
                for j in range(item.count()):
                    widget = item.itemAt(j).widget()
                    if widget and "正在检索文件" in widget.toPlainText():
                        widget.deleteLater()
                        item.removeItem(item.itemAt(j))
                        break

        # 执行文件检索
        local_files = search_local_files(filters, query_intent)
        # 获取操作类型（打开/总结）
        action = filters.get("action", "open")

        if local_files:
            file_info = local_files[0]
            # 构造基础结果文本
            base_text = f"""✅ 检索结果：
文件名：{file_info['name']}
文件类型：{file_info['type']}
匹配类型：{file_info['match_type']}
完整修改时间：{file_info['modify_full']}
文件路径：{file_info['path']}"""
            
            # 区分操作类型：打开文件 / 总结内容
            if action == "summarize":
                # 读取文件内容并总结
                content = read_file_content(file_info['path'])
                if not content:
                    result_text = base_text + "\n\n❌ 无法读取文件内容，无法总结"
                else:
                    result_text = base_text + f"\n\n正在总结内容...（关键词：{query_intent['keyword']}）"
                    # 调用总结函数
                    summary = summarize_content(content, query_intent['keyword'])
                    result_text += f"\n\n📝 内容总结：\n{summary}"
            else:
                # 打开文件
                result_text = base_text + "\n\n正在打开文件..."
                success, msg = open_file_by_path(file_info['path'])
                result_text += f"\n\n📂 {msg}"
            
            # 添加结果气泡
            result_layout, _ = self.add_chat_bubble(result_text, is_user=False)
            self.chat_layout.addLayout(result_layout)
        else:
            # 无匹配文件
            no_result_text = f"❌ 未找到符合条件的文件\n检索条件：{query_intent['target_date']} | {query_intent['sort_type']} | 关键词：{query_intent['keyword']}"
            no_result_layout, _ = self.add_chat_bubble(no_result_text, is_user=False)
            self.chat_layout.addLayout(no_result_layout)
        
        self.scroll_to_bottom()

    def handle_error(self, error_msg, original_query):
        """处理检索错误"""
        # 移除加载提示
        for i in reversed(range(self.chat_layout.count())):
            item = self.chat_layout.itemAt(i)
            if isinstance(item, QHBoxLayout):
                for j in range(item.count()):
                    widget = item.itemAt(j).widget()
                    if widget and "正在检索文件" in widget.toPlainText():
                        widget.deleteLater()
                        item.removeItem(item.itemAt(j))
                        break

        # 显示错误信息
        error_text = f"⚠️ 检索出错：{error_msg}\n已自动切换为本地检索模式..."
        error_layout, _ = self.add_chat_bubble(error_text, is_user=False)
        self.chat_layout.addLayout(error_layout)
        self.scroll_to_bottom()

        # 本地兜底检索
        root_dir = self.custom_search_dir if self.custom_search_dir else get_user_documents_dir()
        query_intent = parse_query_intent(original_query)
        filters = {
            "date": "无",
            "time_range": "无",
            "keyword": query_intent["keyword"],
            "file_type": "",
            "file_size": "无",
            "file_path": root_dir,
            "priority": "normal",
            "file_status": "无",
            "action": "open",
            "raw_query": original_query,
            "root_dir": root_dir
        }
        self.handle_search_result(filters, query_intent)

# ===================== 程序入口 =====================
if __name__ == "__main__":
    os.environ["QT_LOGGING_RULES"] = "*.warning=false;*.critical=false"

    # 检查依赖
    try:
        import docx
        import PyPDF2
        import requests
        from fuzzywuzzy import fuzz
    except ImportError:
        QMessageBox.warning(None, "依赖缺失", "请先安装依赖：\npip install python-docx PyPDF2 requests PyQt5 openpyxl python-pptx docx2txt fuzzywuzzy python-Levenshtein")
        sys.exit(1)

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = FileSearchChatWindow()
    window.show()
    sys.exit(app.exec_())