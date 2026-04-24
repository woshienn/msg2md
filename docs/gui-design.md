# Windows GUI + 大批量导出优化设计

## 1. 性能瓶颈分析 (10000+ 邮件)

### 当前问题：
1. **内存占用**: `export_all()` 收集所有邮件到 `grouped: Dict[str, list[MailLike]]`，10k+ 邮件会占用大量内存
2. **状态保存**: 所有邮件处理完后才统一保存 state，中途崩溃会丢失全部进度
3. **单线程**: 附件下载和邮件处理串行执行，IO 等待时间长
4. **COM 对象**: 每次访问 Outlook 邮件都通过 COM，频繁调用效率低

### 优化策略：

#### 1.1 流式处理 (Streaming)
- 改为分批次处理，每批 N 个邮件 (如 100 个)
- 每批处理完立即保存状态，支持断点续传
- 使用生成器逐邮件处理，不累积在内存

#### 1.2 并发下载 (Concurrency)
- 附件下载使用线程池并行化
- COM 操作保持单线程（COM 不是线程安全），但附件保存可并行

#### 1.3 批量 Outlook 访问
- 减少 COM 调用次数，批量获取邮件属性
- 使用 `Items` 集合的批量读取

## 2. Windows GUI 架构

### 技术选型：tkinter
理由：
- Python 内置，无需额外安装
- 跨 Windows 版本兼容性好
- 足够满足需求（文件选择、日期输入、进度显示）

### 界面布局：
```
+------------------------------------------+
|  msg2md - Outlook 邮件导出工具            |
+------------------------------------------+
|                                          |
|  [输出目录]  [____________]  [浏览...]   |
|  [状态目录]  [____________]  [浏览...]   |
|                                          |
|  [开始日期]  [____-__-__]                |
|  [结束日期]  [____-__-__]                |
|                                          |
|  [时区]     ( )本地  ( )UTC              |
|                                          |
|  [☑] 同时导出附件                        |
|                                          |
|  +-- 邮件文件夹 ---------------------+    |
|  | ☑ Inbox                          |    |
|  | ☑ Sent Items                     |    |
|  | ☐ Archive/2025                     |    |
|  +-----------------------------------+    |
|                                          |
|  [开始导出]          [暂停]  [停止]      |
|                                          |
|  进度: [========>        ] 45/1000     |
|                                          |
|  +-- 日志 ----------------------------+   |
|  | 2026-04-24 10:00:01 开始导出...   |   |
|  | 2026-04-24 10:00:03 导出: Topic A |   |
|  | ...                               |   |
|  +------------------------------------+   |
|                                          |
+------------------------------------------+
```

### 架构分层：
```
gui/
  __init__.py
  app.py          # 主应用类
  widgets.py      # 自定义控件
  export_worker.py # 后台导出线程
  dialogs.py      # 对话框
```

## 3. 代码结构

### 3.1 核心优化 - main.py 重构
```python
# 新增流式导出接口
class StreamingExporter:
    def __init__(self, batch_size=100, state_save_interval=10):
        self.batch_size = batch_size
        self.state_save_interval = state_save_interval

    def export_streaming(self, ...):
        """流式导出，每批处理后立即保存状态"""
        pass

    def export_with_progress(self, callback):
        """支持进度回调的导出"""
        pass
```

### 3.2 并发优化 - attachment_fetcher.py 扩展
```python
# 线程池并行下载
from concurrent.futures import ThreadPoolExecutor

def fetch_attachments_parallel(..., max_workers=4):
    pass
```

### 3.3 GUI 实现 - gui/app.py
```python
import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext

class Msg2mdApp:
    def __init__(self, root):
        self.root = root
        self.setup_ui()
        self.export_thread = None
        self._stop_event = threading.Event()
```

## 4. 文件变更计划

### 新增文件：
- `gui/__init__.py`
- `gui/app.py` - 主 GUI 应用
- `gui/worker.py` - 后台导出工作线程
- `gui/widgets.py` - 自定义控件（FolderTree, ProgressBar等）
- `optimized_export.py` - 流式/并发导出实现

### 修改文件：
- `main.py` - 添加流式导出接口，保持 CLI 兼容
- `outlook_client.py` - 批量邮件获取优化

## 5. 实现顺序

1. 创建 `optimized_export.py` - 流式导出核心
2. 添加 `gui/` 目录和基础框架
3. 实现 GUI 控件和布局
4. 集成导出工作线程
5. 测试大批量导出性能
