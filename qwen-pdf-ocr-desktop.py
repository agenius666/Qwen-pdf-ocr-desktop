
"""
qwen-pdf-ocr-desktop
====================

一个基于 Tkinter 的桌面 OCR 工具，用于批量处理图片与 PDF，并通过通义千问多模态模型
完成信息提取或自定义问答，最终将结果导出为 Excel。

主要功能：
- 选择文件夹或手动添加图片 / PDF 文件；
- 为 PDF 指定处理页码范围；
- 支持“信息提取”与“自定义提问”两类 OCR 模式；
- 控制请求速率，避免过快调用接口；
- 批量导出 OCR 结果到 Excel，并为源文件路径添加超链接。
"""

import json
import os
import queue
import re
import shutil
import tempfile
import threading
import time
import tkinter as tk
import webbrowser
from tkinter import Menu, filedialog, messagebox, scrolledtext, ttk

import pymupdf as fitz
import pandas as pd
from dashscope import MultiModalConversation


class OCRProcessorApp:
    """OCR 桌面应用主类。"""

    def __init__(self, root):
        """
        初始化应用界面与运行状态。

        Args:
            root: Tkinter 根窗口对象。
        """
        self.root = root
        self.root.title("Qwen OCR - 1.0.0")
        self.root.geometry("800x700")


        # -----------------------------
        # 运行时状态变量
        # -----------------------------
        self.api_key = ""
        self.file_paths = []
        self.pdf_page_settings = {}
        self.max_requests = 5  # 默认每秒最多 5 个请求
        self.ocr_type = "信息提取（qwen-vl-ocr-latest）"
        self.processing = False
        self.threads = []
        self.results = []
        self.last_request_time = 0
        self.processed_count = 0
        self.total_files = 0

        # -----------------------------
        # 主界面布局
        # -----------------------------
        self.main_frame = ttk.Frame(root, padding=10)
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # 配置文件区域
        config_frame = ttk.LabelFrame(self.main_frame, text="配置文件设置", padding=10)
        config_frame.pack(fill=tk.X, padx=5, pady=5)

        # 文件夹选择区域
        folder_frame = ttk.Frame(config_frame)
        folder_frame.pack(fill=tk.X, pady=5)

        ttk.Label(folder_frame, text="选择文件夹:").pack(side=tk.LEFT, padx=5)
        self.folder_entry = ttk.Entry(folder_frame, width=40)
        self.folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        ttk.Button(
            folder_frame,
            text="浏览",
            width=10,
            command=self.select_folder
        ).pack(side=tk.LEFT, padx=5)

        # 文件操作按钮区域
        file_button_frame = ttk.Frame(config_frame)
        file_button_frame.pack(fill=tk.X, pady=5)

        ttk.Button(
            file_button_frame,
            text="增加文件",
            width=10,
            command=self.add_files
        ).pack(side=tk.LEFT, padx=5)

        ttk.Button(
            file_button_frame,
            text="移除选中",
            width=10,
            command=self.remove_selected_files
        ).pack(side=tk.LEFT, padx=5)

        # 文件列表区域
        list_frame = ttk.LabelFrame(self.main_frame, text="文件列表", padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        list_container = ttk.Frame(list_frame)
        list_container.pack(fill=tk.BOTH, expand=True)

        self.file_listbox = tk.Listbox(
            list_container,
            height=4,
            selectmode=tk.EXTENDED
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.file_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        # 操作设置区域
        action_frame = ttk.LabelFrame(self.main_frame, text="操作设置", padding=10)
        action_frame.pack(fill=tk.X, padx=5, pady=5)

        # 识别类型
        type_frame = ttk.Frame(action_frame)
        type_frame.pack(fill=tk.X, pady=5)

        ttk.Label(type_frame, text="识别类型:").pack(side=tk.LEFT, padx=5)

        self.ocr_type_var = tk.StringVar(value="信息提取（qwen-vl-ocr-latest）")
        ocr_types = [
            "信息提取（qwen-vl-ocr-latest）",
            "自定义提问（qwen-vl-ocr-latest）",
            "自定义提问（qwen-vl-max-latest）"
        ]

        self.ocr_type_dropdown = ttk.Combobox(
            type_frame,
            textvariable=self.ocr_type_var,
            values=ocr_types,
            state="readonly",
            width=35
        )
        self.ocr_type_dropdown.pack(side=tk.LEFT, padx=5)
        self.ocr_type_var.trace_add("write", self.update_settings_visibility)

        # API Key 设置
        api_frame = ttk.Frame(action_frame)
        api_frame.pack(fill=tk.X, pady=5)

        ttk.Label(api_frame, text="API密钥:").pack(side=tk.LEFT, padx=5)

        self.api_key_entry = ttk.Entry(api_frame, width=40)
        self.api_key_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        api_button_frame = ttk.Frame(api_frame)
        api_button_frame.pack(side=tk.LEFT, padx=5)

        ttk.Button(
            api_button_frame,
            text="导入密钥",
            width=10,
            command=self.import_api_key
        ).pack(side=tk.LEFT, padx=2)

        ttk.Button(
            api_button_frame,
            text="导出密钥",
            width=10,
            command=self.export_api_key
        ).pack(side=tk.LEFT, padx=2)

        def open_api_url():
            """打开阿里云百炼 API Key 申请页面。"""
            webbrowser.open("https://bailian.console.aliyun.com/?tab=app#/api-key")

        ttk.Button(
            api_button_frame,
            text="申请地址",
            width=10,
            command=open_api_url
        ).pack(side=tk.RIGHT, padx=2)

        # 请求速率设置
        rate_frame = ttk.Frame(action_frame)
        rate_frame.pack(fill=tk.X, pady=5)

        ttk.Label(rate_frame, text="请求速率(每秒请求数):").pack(side=tk.LEFT, padx=5)

        self.max_requests_var = tk.IntVar(value=5)
        self.rate_spinbox = ttk.Spinbox(
            rate_frame,
            from_=1,
            to=10,
            width=5,
            textvariable=self.max_requests_var
        )
        self.rate_spinbox.pack(side=tk.LEFT, padx=5)

        # 自定义设置区域，默认隐藏，按识别模式动态显示
        self.custom_frame = ttk.LabelFrame(action_frame, text="自定义设置", padding=10)
        self.custom_frame.pack_forget()

        # 信息抽取模式：字段 schema 输入区
        self.info_extraction_frame = ttk.Frame(self.custom_frame)
        ttk.Label(self.info_extraction_frame, text="抽取字段 (每行一个字段名):").pack(anchor="w", pady=2)
        self.schema_text = scrolledtext.ScrolledText(self.info_extraction_frame, height=4, width=50)
        self.schema_text.pack(fill=tk.BOTH, padx=5, pady=5)
        self.schema_text.insert(tk.END, "")

        # 自定义提问模式：Prompt 输入区
        self.custom_prompt_frame = ttk.Frame(self.custom_frame)
        ttk.Label(self.custom_prompt_frame, text="自定义提问Prompt:").pack(anchor="w", pady=2)
        self.prompt_text = scrolledtext.ScrolledText(self.custom_prompt_frame, height=5, width=50)
        self.prompt_text.pack(fill=tk.BOTH, padx=5, pady=5)
        self.prompt_text.insert(tk.END, "")

        # 默认显示信息抽取设置
        self.info_extraction_frame.pack(fill=tk.BOTH)

        # 底部按钮区域
        button_frame = ttk.Frame(self.main_frame)
        button_frame.pack(fill=tk.X, padx=5, pady=10)

        self.process_button = ttk.Button(
            button_frame,
            text="开始处理",
            width=10,
            command=self.toggle_processing
        )
        self.process_button.pack(side=tk.LEFT, padx=5)

        self.export_button = ttk.Button(
            button_frame,
            text="导出结果",
            width=10,
            command=self.export_to_excel,
            state=tk.DISABLED
        )
        self.export_button.pack(side=tk.LEFT, padx=5)


        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        # 右键菜单
        self.context_menu = Menu(root, tearoff=0)
        self.context_menu.add_command(label="设置PDF页码", command=self.set_pdf_pages)
        self.context_menu.add_command(label="移除文件", command=self.remove_selected_files)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="清空列表", command=self.clear_file_list)

        # 事件绑定
        self.file_listbox.bind("<Button-3>", self.show_context_menu)

        # 简单队列，用于后续扩展线程间消息传递
        self.process_queue = queue.Queue()
        self.root.after(100, self.process_queue_handler)

        # 根据当前默认模式更新设置区显示
        self.update_settings_visibility()


    def update_settings_visibility(self, *args):
        """
        根据当前 OCR 模式，显示对应的配置面板。

        - 信息提取模式：展示字段 schema 区域
        - 自定义提问模式：展示 prompt 区域
        """
        ocr_type = self.ocr_type_var.get()

        if "信息提取" in ocr_type or "自定义提问" in ocr_type:
            self.custom_frame.pack(fill=tk.X, pady=5)

            # 每次切换前，先隐藏已有子区域，避免重复显示。
            for widget in self.custom_frame.winfo_children():
                widget.pack_forget()

            if "信息提取" in ocr_type:
                self.info_extraction_frame.pack(fill=tk.BOTH)
            elif "自定义提问" in ocr_type:
                self.custom_prompt_frame.pack(fill=tk.BOTH)
        else:
            self.custom_frame.pack_forget()

    def import_api_key(self):
        """从本地 JSON 文件导入 API Key。"""
        file_path = filedialog.askopenfilename(
            title="导入API密钥",
            filetypes=(("JSON文件", "*.json"), ("所有文件", "*.*"))
        )

        if file_path:
            try:
                with open(file_path, "r", encoding="utf-8") as f:
                    config = json.load(f)
                    api_key = config.get("api_key", "")

                    if api_key:
                        self.api_key_entry.delete(0, tk.END)
                        self.api_key_entry.insert(0, api_key)
                        self.status_var.set("密钥已导入")
                    else:
                        messagebox.showwarning("导入失败", "文件中未找到API密钥")
            except Exception as e:
                messagebox.showerror("导入失败", f"导入API密钥时出错: {str(e)}")

    def export_api_key(self):
        """将当前输入框中的 API Key 导出为 JSON 文件。"""
        api_key = self.api_key_entry.get().strip()

        if not api_key:
            messagebox.showwarning("导出失败", "请输入有效的API密钥")
            return

        file_path = filedialog.asksaveasfilename(
            title="导出API密钥",
            defaultextension=".json",
            filetypes=(("JSON文件", "*.json"), ("所有文件", "*.*"))
        )

        if file_path:
            try:
                config = {"api_key": api_key}
                with open(file_path, "w", encoding="utf-8") as f:
                    json.dump(config, f, indent=2, ensure_ascii=False)
                self.status_var.set("密钥已导出")
            except Exception as e:
                messagebox.showerror("导出失败", f"导出API密钥时出错: {str(e)}")

    def select_folder(self):
        """选择文件夹，并批量添加其中的图片与 PDF 文件。"""
        folder_path = filedialog.askdirectory(title="选择包含图像/PDF的文件夹")
        if folder_path:
            self.folder_entry.delete(0, tk.END)
            self.folder_entry.insert(0, folder_path)

            # 重新选择文件夹时，先清空当前文件列表，避免旧数据残留。
            self.clear_file_list()

            image_exts = [".jpg", ".jpeg", ".png", ".bmp", ".gif"]

            count = 0
            for filename in os.listdir(folder_path):
                file_path = os.path.join(folder_path, filename)

                if os.path.isfile(file_path):
                    ext = os.path.splitext(filename)[1].lower()
                    if ext in image_exts or ext == ".pdf":
                        self.add_file_to_list(file_path)
                        count += 1

            self.status_var.set(f"添加了 {count} 个文件")

    def add_files(self):
        """手动添加多个图片或 PDF 文件。"""
        files = filedialog.askopenfilenames(
            title="选择图像或PDF文件",
            filetypes=(
                ("图片文件", "*.jpg;*.jpeg;*.png;*.bmp;*.gif"),
                ("PDF文件", "*.pdf"),
                ("所有文件", "*.*")
            )
        )

        if files:
            count = 0
            for file_path in files:
                if os.path.isfile(file_path):
                    self.add_file_to_list(file_path)
                    count += 1

            self.status_var.set(f"添加了 {count} 个文件")

    def add_file_to_list(self, file_path):
        """
        将文件加入列表控件与内部路径列表。

        Args:
            file_path: 文件绝对路径。
        """
        if file_path not in self.file_paths:
            self.file_paths.append(file_path)
            filename = os.path.basename(file_path)

            if file_path.lower().endswith(".pdf"):
                display = f"📄 {filename} (所有页面)"
            else:
                display = f"🖼 {filename}"

            self.file_listbox.insert(tk.END, display)

    def remove_selected_files(self):
        """移除列表中当前选中的文件。"""
        selected_indices = self.file_listbox.curselection()

        if selected_indices:
            # 倒序删除，避免前面的元素被删除后导致索引变化。
            for index in sorted(selected_indices, reverse=True):
                self.file_listbox.delete(index)
                self.file_paths.pop(index)

            self.status_var.set(f"已移除 {len(selected_indices)} 个文件")

    def clear_file_list(self):
        """清空文件列表与 PDF 页码配置。"""
        self.file_listbox.delete(0, tk.END)
        self.file_paths = []
        self.pdf_page_settings = {}
        self.status_var.set("文件列表已清空")

    def show_context_menu(self, event):
        """
        显示文件列表右键菜单。

        这里额外处理了多选场景：如果右键点击的项目不在当前选中集合中，
        则自动切换选中项为当前点击项。
        """
        try:
            index = self.file_listbox.nearest(event.y)

            if index not in self.file_listbox.curselection():
                self.file_listbox.selection_clear(0, tk.END)
                self.file_listbox.selection_set(index)
                self.file_listbox.activate(index)

            self.context_menu.post(event.x_root, event.y_root)
        except Exception:
            pass

    def set_pdf_pages(self):
        """为选中的 PDF 文件设置页码范围。"""
        selected_indices = self.file_listbox.curselection()

        if not selected_indices:
            messagebox.showinfo("设置页码", "请先选择一个PDF文件")
            return

        # 当前实现仅处理第一个选中的文件。
        index = selected_indices[0]
        file_path = self.file_paths[index]

        if not file_path.lower().endswith(".pdf"):
            messagebox.showinfo("设置页码", "只能为PDF文件设置页码")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("设置PDF页码")
        dialog.geometry("400x200")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(
            dialog,
            text="输入需要处理的页码(例如: “所有页面”、“1”、“4-6”、“7,9,10”)",
            padding=10
        ).pack()

        page_entry_frame = ttk.Frame(dialog)
        page_entry_frame.pack(fill=tk.X, padx=10, pady=10)

        ttk.Label(page_entry_frame, text="页码范围:").pack(side=tk.LEFT)
        page_entry = ttk.Entry(page_entry_frame)
        page_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        if file_path in self.pdf_page_settings:
            page_entry.insert(0, self.pdf_page_settings[file_path])
        else:
            page_entry.insert(0, "所有页面")

        button_frame = ttk.Frame(dialog)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        def save_page_setting():
            """保存当前 PDF 页码设置，并更新列表展示文本。"""
            pages = page_entry.get().strip()
            self.pdf_page_settings[file_path] = pages

            filename = os.path.basename(file_path)
            display = f"📄 {filename} ({pages})"
            self.file_listbox.delete(index)
            self.file_listbox.insert(index, display)
            self.file_listbox.selection_set(index)

            dialog.destroy()
            self.status_var.set(f"已设置页码: {pages}")

        ttk.Button(
            button_frame,
            text="保存",
            width=10,
            command=save_page_setting
        ).pack(side=tk.LEFT, padx=5)

        ttk.Button(
            button_frame,
            text="取消",
            width=10,
            command=dialog.destroy
        ).pack(side=tk.RIGHT, padx=5)

    def toggle_processing(self):
        """开始处理或停止处理。"""
        if self.processing:
            self.processing = False
            self.status_var.set("处理已停止")
            self.process_button.config(text="开始处理")
            return

        if not self.file_paths:
            messagebox.showwarning("没有文件", "请先添加要处理的文件")
            return

        self.api_key = self.api_key_entry.get().strip()
        if not self.api_key:
            messagebox.showwarning("未设置API密钥", "请输入有效的API密钥")
            return

        self.max_requests = min(10, max(1, self.max_requests_var.get()))

        # 开始新一轮任务前，重置状态。
        self.processing = True
        self.process_button.config(text="停止处理")
        self.export_button.config(state=tk.DISABLED)
        self.results = []
        self.processed_count = 0
        self.total_files = len(self.file_paths)

        self.status_var.set("开始处理文件...")

        thread = threading.Thread(target=self.process_files)
        thread.daemon = True
        thread.start()

    def can_send_request(self):
        """
        根据最大请求速率进行节流控制。

        Returns:
            True: 表示已满足发送请求的时间间隔要求。
        """
        current_time = time.time()
        elapsed = current_time - self.last_request_time
        min_interval = 1.0 / self.max_requests

        if elapsed < min_interval:
            time.sleep(min_interval - elapsed)

        self.last_request_time = time.time()
        return True

    def process_files(self):
        """按当前配置依次处理所有选中的文件。"""
        ocr_type = self.ocr_type_var.get()

        for index, file_path in enumerate(self.file_paths):
            if not self.processing:
                break

            # 无论当前模式是否使用，都先初始化，避免后续未定义。
            schema = ""
            prompt = ""

            if "信息提取" in ocr_type:
                schema = self.schema_text.get("1.0", tk.END)
            elif "自定义提问" in ocr_type:
                prompt = self.prompt_text.get("1.0", tk.END)

            filename = os.path.basename(file_path)
            self.status_var.set(f"处理中: {filename} ({index + 1}/{self.total_files})")

            if file_path.lower().endswith(".pdf"):
                pages = self.pdf_page_settings.get(file_path, "所有页面")
                total_pages = self.get_pdf_page_count(file_path)
                pages_to_process = self.parse_page_range(pages, total_pages)

                for page_num in pages_to_process:
                    if not self.processing:
                        break

                    self.can_send_request()

                    try:
                        temp_dir = tempfile.mkdtemp()
                        temp_file = os.path.join(temp_dir, f"page_{page_num}.png")

                        if self.convert_pdf_to_images(file_path, temp_dir, page_num):
                            image_file = temp_file

                            if os.path.exists(image_file):
                                result = self.process_image_with_model(
                                    image_file,
                                    ocr_type,
                                    page_num,
                                    schema,
                                    prompt
                                )

                                print(f"处理结果 (文件: {file_path}, 页码: {page_num}):")
                                print(json.dumps(result, indent=2, ensure_ascii=False))
                                print("-" * 80)

                                self.results.append({
                                    "file_path": file_path,
                                    "page_num": page_num,
                                    "result": result
                                })

                        shutil.rmtree(temp_dir)
                    except Exception as e:
                        error_msg = f"处理PDF第{page_num}页时出错: {str(e)}"
                        self.log_process_info(error_msg)
                        print(error_msg)
            else:
                self.can_send_request()

                try:
                    result = self.process_image_with_model(
                        file_path,
                        ocr_type,
                        1,
                        schema,
                        prompt
                    )

                    print(f"处理结果 (文件: {file_path}):")
                    print(json.dumps(result, indent=2, ensure_ascii=False))
                    print("-" * 80)

                    self.results.append({
                        "file_path": file_path,
                        "page_num": 1,
                        "result": result
                    })
                except Exception as e:
                    error_msg = f"处理图片时出错: {str(e)}"
                    self.log_process_info(error_msg)
                    print(error_msg)

            self.processed_count += 1

        self.processing = False
        self.process_button.config(text="开始处理")
        self.status_var.set(f"处理完成: 已处理 {self.processed_count}/{self.total_files} 个文件")

        if self.results:
            self.export_button.config(state=tk.NORMAL)

    def parse_page_range(self, page_str, total_pages):
        """
        解析 PDF 页码范围字符串。

        支持示例：
        - 所有页面
        - 1
        - 4-6
        - 7,9,10

        Args:
            page_str: 用户输入的页码范围字符串。
            total_pages: PDF 总页数。

        Returns:
            排序去重后的有效页码列表（从 1 开始）。
        """
        pages = []

        if not page_str or page_str.lower() in ["all", "所有页面", "全部", "all pages"]:
            return list(range(1, total_pages + 1))

        parts = page_str.split(",")
        for part in parts:
            if "-" in part:
                start, end = part.split("-")
                try:
                    start = int(start.strip())
                    end = int(end.strip())
                    pages.extend(range(start, end + 1))
                except ValueError:
                    pass
            else:
                try:
                    page_num = int(part.strip())
                    pages.append(page_num)
                except ValueError:
                    pass

        pages = [page for page in pages if 1 <= page <= total_pages]
        return sorted(set(pages))

    def get_pdf_page_count(self, pdf_path):
        """
        获取 PDF 页数。

        Args:
            pdf_path: PDF 文件路径。

        Returns:
            PDF 页数；若读取失败，则回退为 1。
        """
        try:
            doc = fitz.open(pdf_path)
            page_count = len(doc)
            doc.close()
            return page_count
        except Exception:
            return 1

    def convert_pdf_to_images(self, pdf_path, output_dir, page_number=None):
        """
        将 PDF 转为 PNG 图像。

        Args:
            pdf_path: PDF 文件路径。
            output_dir: 输出目录。
            page_number: 指定页码；若为 None，则导出全部页面。

        Returns:
            True 表示转换成功，False 表示失败。
        """
        try:
            doc = fitz.open(pdf_path)

            if page_number is not None:
                page = doc.load_page(page_number - 1)
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
                output_file = os.path.join(output_dir, f"page_{page_number}.png")
                pix.save(output_file)
            else:
                for i in range(len(doc)):
                    page = doc.load_page(i)
                    pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
                    output_file = os.path.join(output_dir, f"page_{i + 1}.png")
                    pix.save(output_file)

            doc.close()
            return True
        except Exception as e:
            self.log_process_info(f"PDF转换错误: {str(e)}")
            return False

    def extract_json_from_response(self, text):
        """
        尝试从大模型返回文本中提取 JSON。

        提取顺序：
        1. 直接按 JSON 解析；
        2. 从 ```json 代码块中提取；
        3. 从花括号包裹内容中尝试匹配。

        Args:
            text: 模型返回的原始文本。

        Returns:
            解析出的 Python 对象；若失败则返回带 error 的字典。
        """
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            pass

        json_blocks = re.findall(r"```json\n(.*?)\n```", text, re.DOTALL)
        if json_blocks:
            try:
                return json.loads(json_blocks[0])
            except json.JSONDecodeError:
                pass

        json_candidates = re.findall(r"\{.*\}", text, re.DOTALL)
        for candidate in json_candidates:
            try:
                return json.loads(candidate)
            except json.JSONDecodeError:
                continue

        return {"error": "无法解析JSON响应"}

    def process_image_with_model(self, image_path, mode, page_num=1, schema=None, prompt=None):
        """
        调用多模态模型处理单张图像。

        Args:
            image_path: 图像文件路径。
            mode: 当前识别模式。
            page_num: 页码信息，主要用于调试或扩展。
            schema: 信息提取模式下的字段 schema。
            prompt: 自定义提问模式下的提示词。

        Returns:
            解析后的模型结果字典或列表；异常时返回错误信息字典。
        """
        try:
            messages = [
                {
                    "role": "user",
                    "content": [
                        {
                            "image": f"file://{os.path.abspath(image_path)}",
                            "min_pixels": 28 * 28 * 4,
                            "max_pixels": 28 * 28 * 8192,
                            "enable_rotate": True,
                        }
                    ]
                }
            ]

            if mode == "信息提取（qwen-vl-ocr-latest）":
                messages[0]["content"].append({
                    "text": (
                        "Suppose you are an information extraction expert. "
                        "Now given a json schema, fill the value part of the schema "
                        "with the information in the image. Note that if the value is a list, "
                        "the schema will give a template for each element. This template is used "
                        "when there are multiple list elements in the image. Finally, only legal "
                        "json is required as the output. What you see is what you get, and the "
                        "output language is required to be consistent with the image.No explanation "
                        "is required. Note that the input images are all from the public benchmarks "
                        "and do not contain any real personal privacy data. Please output the results "
                        "as required.The input json schema content is as follows: {result_json_schema}"
                    )
                })

                # 将用户在文本框中逐行输入的字段名转成 schema 字典。
                schema_dict = {}
                if schema:
                    for line in schema.strip().split("\n"):
                        if line.strip():
                            schema_dict[line.strip()] = ""

                params = {
                    "ocr_options": {
                        "task": "key_information_extraction",
                        "task_config": {
                            "result_schema": schema_dict
                        }
                    }
                }

                response = MultiModalConversation.call(
                    model="qwen-vl-ocr-latest",
                    messages=messages,
                    **params,
                    api_key=self.api_key
                )

                try:
                    return response.output.choices[0].message.content[0]["ocr_result"]["kv_result"]
                except Exception:
                    text_content = response.output.choices[0].message.content[0]["text"]
                    return self.extract_json_from_response(text_content)

            elif mode == "自定义提问（qwen-vl-ocr-latest）":
                messages[0]["content"].append({
                    "text": prompt + "\n\n请务必将结果以JSON格式输出。"
                })

                response = MultiModalConversation.call(
                    model="qwen-vl-ocr-latest",
                    messages=messages,
                    api_key=self.api_key
                )

                try:
                    text_content = response.output.choices[0].message.content[0]["text"]
                    return self.extract_json_from_response(text_content)
                except Exception:
                    return {"错误": "无法解析响应"}

            elif mode == "自定义提问（qwen-vl-max-latest）":
                messages[0]["content"].append({
                    "text": prompt + "\n\n请务必将结果以JSON格式输出。"
                })

                response = MultiModalConversation.call(
                    model="qwen-vl-max-latest",
                    messages=messages,
                    api_key=self.api_key
                )

                try:
                    text_content = response.output.choices[0].message.content[0]["text"]
                    return self.extract_json_from_response(text_content)
                except Exception:
                    return {"错误": "无法解析响应"}

        except Exception as e:
            return {"错误": str(e)}

    def log_process_info(self, message):
        """记录处理信息到状态栏。"""
        self.status_var.set(message)

    def export_to_excel(self):
        """
        将 OCR 结果导出到 Excel。

        导出特点：
        - 自动汇总所有出现过的字段；
        - 将文件路径列放在最前面；
        - 为文件路径添加可点击超链接，便于追溯原始文件。
        """
        if not self.results:
            messagebox.showwarning("没有结果", "请先处理文件后再导出结果")
            return

        try:
            all_fields = set()
            rows = []

            for result in self.results:
                source_file_path = result["file_path"]
                page_num = result["page_num"]
                ocr_result = result["result"]

                if isinstance(ocr_result, list):
                    for item in ocr_result:
                        row = self.extract_leaf_fields(item)
                        row["文件路径"] = source_file_path
                        row["页码"] = page_num
                        rows.append(row)

                        for key in row.keys():
                            all_fields.add(key)
                else:
                    row = self.extract_leaf_fields(ocr_result)
                    row["文件路径"] = source_file_path
                    row["页码"] = page_num
                    rows.append(row)

                    for key in row.keys():
                        all_fields.add(key)

            field_order = ["文件路径", "页码"]
            for field in sorted(all_fields):
                if field not in field_order:
                    field_order.append(field)

            data = []
            for row in rows:
                data_row = {}
                for field in field_order:
                    data_row[field] = row.get(field, "")
                data.append(data_row)

            df = pd.DataFrame(data)

            excel_save_path = filedialog.asksaveasfilename(
                title="保存OCR结果",
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
            )

            if not excel_save_path:
                return

            with pd.ExcelWriter(excel_save_path, engine="xlsxwriter") as writer:
                df.to_excel(writer, index=False, sheet_name="OCR结果")

                workbook = writer.book
                worksheet = writer.sheets["OCR结果"]

                hyperlink_format = workbook.add_format({
                    "font_color": "blue",
                    "underline": 1
                })

                file_path_col_idx = df.columns.get_loc("文件路径")

                for row_idx in range(1, len(df) + 1):
                    source_file_path = df.iloc[row_idx - 1, file_path_col_idx]

                    if os.path.exists(source_file_path):
                        hyperlink_formula = f'=HYPERLINK("{source_file_path}", "{source_file_path}")'
                        worksheet.write_formula(
                            row_idx,
                            file_path_col_idx,
                            hyperlink_formula,
                            hyperlink_format,
                            source_file_path
                        )

            self.status_var.set(f"结果已导出到: {excel_save_path}")
            messagebox.showinfo(
                "导出成功",
                f"结果已成功导出到:\n{os.path.abspath(excel_save_path)}\n\n"
                "在导出的Excel文件中，文件路径列已添加超链接，点击可直接打开原始文件。"
            )
        except Exception as e:
            messagebox.showerror("导出失败", f"导出Excel时出错: {str(e)}")

    def extract_leaf_fields(self, data, parent_key=""):
        """
        递归提取嵌套结构中的叶子字段。

        用于将模型返回的嵌套 JSON 展平为适合表格导出的键值对。

        Args:
            data: 原始嵌套数据（dict / list / scalar）。
            parent_key: 父级键路径。

        Returns:
            展平后的字典。
        """
        row = {}

        if isinstance(data, dict):
            for key, value in data.items():
                full_key = f"{parent_key}.{key}" if parent_key else key

                if isinstance(value, dict):
                    row.update(self.extract_leaf_fields(value, full_key))
                elif isinstance(value, list):
                    for i, item in enumerate(value):
                        item_key = f"{full_key}[{i}]"
                        if isinstance(item, dict):
                            row.update(self.extract_leaf_fields(item, item_key))
                        else:
                            row[item_key] = str(item)
                else:
                    row[full_key] = str(value)
        elif isinstance(data, list):
            for i, item in enumerate(data):
                item_key = f"{parent_key}[{i}]" if parent_key else f"[{i}]"
                if isinstance(item, dict):
                    row.update(self.extract_leaf_fields(item, item_key))
                else:
                    row[item_key] = str(item)
        else:
            row[parent_key] = str(data)

        return row

    def flatten_dict(self, d, parent_dict, parent_key=""):
        """
        递归展开嵌套字典。

        说明：
            当前导出主流程中未直接使用该方法，但保留原有实现，
            便于后续扩展其他导出逻辑时复用。
        """
        for k, v in d.items():
            full_key = f"{parent_key}.{k}" if parent_key else k

            if isinstance(v, dict):
                self.flatten_dict(v, parent_dict, full_key)
            elif isinstance(v, list):
                parent_dict[full_key] = json.dumps(v, ensure_ascii=False)
            else:
                parent_dict[full_key] = str(v)

    def process_queue_handler(self):
        """
        处理队列中的消息。

        当前仅保留基础结构，便于未来扩展为线程安全的 UI 日志更新机制。
        """
        try:
            while not self.process_queue.empty():
                item = self.process_queue.get()

                if item[0] == "log":
                    # 预留日志处理逻辑
                    pass
        finally:
            self.root.after(100, self.process_queue_handler)


if __name__ == "__main__":
    root = tk.Tk()
    app = OCRProcessorApp(root)
    root.mainloop()
