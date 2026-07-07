# -*- coding: utf-8 -*-
"""
文章采集程序 - 可视化面板 v2.0
功能：
1. 读取Excel表格中的标题和链接（A列标题，I列链接）
2. 访问链接，智能提取文章正文内容
3. 按段落保存为 txt 文档（文件名=标题）
4. 下载文章中的第一张图片，保存到 txt 同级目录

内容提取策略（按优先级）：
1. <article> 标签提取
2. 常见内容容器（content/article/post 类名）
3. newspaper3k 智能提取
4. （可选）Selenium 浏览器渲染（对付动态页面）
"""

import os
import re
import sys
import time
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import openpyxl
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlparse

# 尝试导入 newspaper3k
try:
    from newspaper import Article
    NEWSPAPER_AVAILABLE = True
except ImportError:
    NEWSPAPER_AVAILABLE = False

# 尝试导入 selenium
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.common.by import By
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False


# ========== 采集核心逻辑 ==========

class ArticleCollector:
    """文章采集器"""

    def __init__(self, log_callback=None, progress_callback=None, use_selenium=False):
        self.log_callback = log_callback or (lambda msg: None)
        self.progress_callback = progress_callback or (lambda cur, total: None)
        self.stop_flag = False
        self.use_selenium = use_selenium
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                          'AppleWebKit/537.36 (KHTML, like Gecko) '
                          'Chrome/120.0.0.0 Safari/537.36',
            'Accept-Language': 'zh-CN,zh;q=0.9',
        })
        self.driver = None  # selenium driver

    def log(self, msg):
        self.log_callback(msg)

    def stop(self):
        self.stop_flag = True
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
            self.driver = None

    def _init_selenium(self):
        """初始化 Selenium 浏览器"""
        if self.driver:
            return
        if not SELENIUM_AVAILABLE:
            raise RuntimeError("未安装 selenium，请先运行: pip install selenium")
        chrome_options = Options()
        chrome_options.add_argument('--headless')  # 无头模式
        chrome_options.add_argument('--no-sandbox')
        chrome_options.add_argument('--disable-dev-shm-usage')
        chrome_options.add_argument('--disable-gpu')
        chrome_options.add_argument('--window-size=1920,1080')
        chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
        self.driver = webdriver.Chrome(options=chrome_options)
        self.driver.set_page_load_timeout(15)

    def read_excel(self, excel_path):
        """读取Excel，返回 [(标题, 链接), ...]"""
        self.log(f"正在读取Excel: {excel_path}")
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active

        articles = []
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            title = row[0]   # A列：标题
            link = row[8]    # I列：链接（索引8）
            if title and link:
                articles.append((str(title).strip(), str(link).strip()))

        self.log(f"共读取到 {len(articles)} 条文章数据")
        return articles

    def sanitize_filename(self, name):
        """清理文件名中的非法字符"""
        name = re.sub(r'[\\/:*?"<>|]', '_', name)
        name = name.strip().strip('.')
        if len(name) > 100:
            name = name[:100]
        return name

    def _extract_by_article_tag(self, html, base_url):
        """策略1：通过 <article> 标签提取"""
        soup = BeautifulSoup(html, 'html.parser')
        article = soup.find('article')
        if not article:
            # 尝试常见的内容容器类名
            for class_pattern in [r'article-content', r'content', r'article-detail',
                                   r'post-content', r'main-content', r'detail-content']:
                article = soup.find('div', class_=re.compile(class_pattern, re.I))
                if article:
                    break

        if not article:
            return None, []

        paragraphs = []
        for p in article.find_all('p'):
            text = p.get_text(strip=True)
            if text and len(text) > 5:
                paragraphs.append(text)

        images = []
        for img in article.find_all('img'):
            src = img.get('src') or img.get('data-src') or img.get('data-original')
            if src:
                img_url = urljoin(base_url, src)
                if img_url.startswith('http'):
                    images.append(img_url)

        return paragraphs, images

    def _extract_by_newspaper(self, url):
        """策略2：使用 newspaper3k 智能提取"""
        if not NEWSPAPER_AVAILABLE:
            return None, []
        try:
            article = Article(url, language='zh')
            article.download()
            article.parse()

            if not article.text or len(article.text) < 50:
                return None, []

            # 按段落分割
            paragraphs = [p.strip() for p in article.text.split('\n\n') if p.strip()]

            images = []
            if article.top_image:
                images.append(article.top_image)
            for img in article.images:
                if img != article.top_image:
                    images.append(img)

            return paragraphs, images
        except Exception as e:
            self.log(f"  newspaper提取失败: {e}")
            return None, []

    def _extract_by_selenium(self, url):
        """策略3：使用 Selenium 浏览器渲染后提取"""
        try:
            self._init_selenium()
            self.driver.get(url)
            time.sleep(2)  # 等待JS渲染

            html = self.driver.page_source
            paragraphs, images = self._extract_by_article_tag(html, url)

            if paragraphs and len(paragraphs) >= 2:
                return paragraphs, images

            # 如果article标签没找到，尝试找正文最多的div
            soup = BeautifulSoup(html, 'html.parser')
            best_div = None
            max_p = 0
            for div in soup.find_all('div'):
                p_count = len(div.find_all('p'))
                if p_count > max_p:
                    max_p = p_count
                    best_div = div

            if best_div and max_p >= 3:
                paragraphs = []
                for p in best_div.find_all('p'):
                    text = p.get_text(strip=True)
                    if text and len(text) > 5:
                        paragraphs.append(text)

                images = []
                for img in best_div.find_all('img'):
                    src = img.get('src') or img.get('data-src') or img.get('data-original')
                    if src:
                        img_url = urljoin(url, src)
                        if img_url.startswith('http'):
                            images.append(img_url)

                return paragraphs, images

            return None, []
        except Exception as e:
            self.log(f"  Selenium提取失败: {e}")
            return None, []

    def fetch_article_content(self, url):
        """获取文章内容（多策略）"""
        paragraphs = None
        images = []

        # 策略1：普通请求 + article标签
        try:
            resp = self.session.get(url, timeout=15)
            resp.encoding = resp.apparent_encoding or 'utf-8'
            html = resp.text

            paragraphs, images = self._extract_by_article_tag(html, url)
            if paragraphs and len(paragraphs) >= 2:
                self.log("  [策略1: article标签] 提取成功")
                return paragraphs, images
        except Exception as e:
            self.log(f"  请求失败: {e}")

        # 策略2：newspaper3k
        if NEWSPAPER_AVAILABLE:
            paragraphs, images = self._extract_by_newspaper(url)
            if paragraphs and len(paragraphs) >= 2:
                self.log("  [策略2: newspaper3k] 提取成功")
                return paragraphs, images

        # 策略3：Selenium（如果启用）
        if self.use_selenium and SELENIUM_AVAILABLE:
            self.log("  尝试浏览器渲染模式...")
            paragraphs, images = self._extract_by_selenium(url)
            if paragraphs and len(paragraphs) >= 2:
                self.log("  [策略3: Selenium] 提取成功")
                return paragraphs, images

        return None, []

    def download_image(self, img_url, save_path):
        """下载单张图片"""
        try:
            resp = self.session.get(img_url, timeout=15, stream=True)
            if resp.status_code == 200:
                with open(save_path, 'wb') as f:
                    for chunk in resp.iter_content(8192):
                        f.write(chunk)
                return True
        except Exception as e:
            self.log(f"  图片下载失败: {e}")
        return False

    def get_image_ext(self, url):
        """从URL获取图片扩展名"""
        path = urlparse(url).path
        ext = os.path.splitext(path)[1].lower()
        if ext in ('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.svg'):
            return ext
        return '.jpg'

    def collect(self, excel_path, output_dir):
        """执行采集主流程"""
        self.stop_flag = False
        self.log("=" * 50)
        self.log("开始采集...")
        if self.use_selenium:
            self.log("已启用浏览器渲染模式")

        # 读取Excel
        articles = self.read_excel(excel_path)
        if not articles:
            self.log("未读取到有效数据！")
            return 0

        total = len(articles)
        success = 0
        fail = 0

        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)

        for idx, (title, link) in enumerate(articles, start=1):
            if self.stop_flag:
                self.log("用户停止了采集")
                break

            self.log(f"\n[{idx}/{total}] {title}")
            self.progress_callback(idx, total)

            # 清理文件名
            safe_title = self.sanitize_filename(title)
            if not safe_title:
                safe_title = f"article_{idx}"

            # 抓取内容
            paragraphs, images = self.fetch_article_content(link)

            if paragraphs is None or len(paragraphs) == 0:
                self.log(f"  ⚠ 未提取到文章内容，跳过")
                fail += 1
                continue

            # 保存 txt
            txt_path = os.path.join(output_dir, f"{safe_title}.txt")
            try:
                with open(txt_path, 'w', encoding='utf-8') as f:
                    for p in paragraphs:
                        f.write(p + '\n\n')
                self.log(f"  ✓ 已保存文本: {len(paragraphs)} 段")
            except Exception as e:
                self.log(f"  ✗ 保存文本失败: {e}")
                fail += 1
                continue

            # 只下载第一张图片
            if images:
                first_img = images[0]
                ext = self.get_image_ext(first_img)
                img_name = f"{safe_title}{ext}"
                img_path = os.path.join(output_dir, img_name)
                if self.download_image(first_img, img_path):
                    self.log(f"  ✓ 已下载封面图")
                else:
                    self.log(f"  - 封面图下载失败")
            else:
                self.log(f"  - 无图片")

            success += 1
            # 礼貌延时
            time.sleep(0.5)

        # 清理selenium
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
            self.driver = None

        self.log("\n" + "=" * 50)
        self.log(f"采集完成！成功: {success} 条，失败: {fail} 条")
        self.log(f"输出目录: {output_dir}")
        return success


# ========== GUI 界面 ==========

class App:
    """主应用窗口"""

    def __init__(self, root):
        self.root = root
        self.root.title("头条文章采集程序 v2.0 更多资源：www.jingyouwangchuang.cn")
        self.root.geometry("720x600")
        self.root.minsize(640, 520)

        self.collector = None
        self.thread = None
        self.log_queue = queue.Queue()
        self.progress_queue = queue.Queue()

        self._build_ui()
        self._poll_queue()

    def _build_ui(self):
        # 顶部配置区
        config_frame = ttk.LabelFrame(self.root, text="采集配置", padding=10)
        config_frame.pack(fill='x', padx=10, pady=(10, 5))

        # Excel文件选择
        ttk.Label(config_frame, text="Excel文件:").grid(row=0, column=0, sticky='w', pady=5)
        self.excel_var = tk.StringVar()
        ttk.Entry(config_frame, textvariable=self.excel_var).grid(
            row=0, column=1, sticky='ew', padx=5, pady=5)
        ttk.Button(config_frame, text="浏览...", command=self._choose_excel).grid(
            row=0, column=2, pady=5)

        # 输出目录选择
        ttk.Label(config_frame, text="输出目录:").grid(row=1, column=0, sticky='w', pady=5)
        self.output_var = tk.StringVar(value="")
        self._output_manual_set = False  # 标记用户是否手动设置过输出目录
        ttk.Entry(config_frame, textvariable=self.output_var).grid(
            row=1, column=1, sticky='ew', padx=5, pady=5)
        ttk.Button(config_frame, text="浏览...", command=self._choose_output).grid(
            row=1, column=2, pady=5)

        # 浏览器模式选项
        self.selenium_var = tk.BooleanVar(value=False)
        selenium_check = ttk.Checkbutton(
            config_frame,
            text="启用浏览器渲染模式（对付今日头条等动态页面，需安装Chrome）",
            variable=self.selenium_var
        )
        selenium_check.grid(row=2, column=0, columnspan=3, sticky='w', pady=(5, 0))

        if not SELENIUM_AVAILABLE:
            ttk.Label(config_frame, text="  提示：未检测到 selenium，如需使用请先安装: pip install selenium",
                      foreground='gray').grid(row=3, column=0, columnspan=3, sticky='w')

        config_frame.columnconfigure(1, weight=1)

        # 按钮区
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill='x', padx=10, pady=5)

        self.start_btn = ttk.Button(btn_frame, text="开始采集", command=self._start_collect)
        self.start_btn.pack(side='left', padx=5)

        self.stop_btn = ttk.Button(btn_frame, text="停止", command=self._stop_collect, state='disabled')
        self.stop_btn.pack(side='left', padx=5)

        ttk.Button(btn_frame, text="打开输出目录", command=self._open_output).pack(side='left', padx=5)

        ttk.Button(btn_frame, text="清空日志", command=self._clear_log).pack(side='right', padx=5)

        # 进度条
        self.progress = ttk.Progressbar(self.root, mode='determinate')
        self.progress.pack(fill='x', padx=10, pady=(5, 5))

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(self.root, textvariable=self.status_var, anchor='w').pack(
            fill='x', padx=10, pady=(0, 5))

        # 日志区
        log_frame = ttk.LabelFrame(self.root, text="运行日志", padding=5)
        log_frame.pack(fill='both', expand=True, padx=10, pady=(5, 10))

        self.log_text = scrolledtext.ScrolledText(
            log_frame, wrap='word', height=15,
            font=('Consolas', 10),
            bg='#1e1e1e', fg='#d4d4d4',
            insertbackground='white'
        )
        self.log_text.pack(fill='both', expand=True)
        self.log_text.config(state='disabled')

        # 底部说明
        tip = ("说明：Excel A列=标题，I列=链接。每篇文章保存1个txt+1张封面图。"
               "动态页面请勾选浏览器渲染模式。")
        ttk.Label(self.root, text=tip, foreground='gray', wraplength=680).pack(
            side='bottom', padx=10, pady=(0, 10))

    def _log(self, msg):
        self.log_queue.put(msg)

    def _progress(self, cur, total):
        self.progress_queue.put((cur, total))

    def _poll_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self._append_log(msg)
        except queue.Empty:
            pass

        try:
            while True:
                cur, total = self.progress_queue.get_nowait()
                self.progress['maximum'] = total
                self.progress['value'] = cur
                self.status_var.set(f"进度: {cur}/{total}")
        except queue.Empty:
            pass

        self.root.after(100, self._poll_queue)

    def _append_log(self, msg):
        self.log_text.config(state='normal')
        self.log_text.insert('end', msg + '\n')
        self.log_text.see('end')
        self.log_text.config(state='disabled')

    def _choose_excel(self):
        path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_var.set(path)
            # 如果用户没有手动设置过输出目录，自动设置为Excel同级目录下的"采集"文件夹
            if not self._output_manual_set:
                excel_dir = os.path.dirname(path)
                output_dir = os.path.join(excel_dir, "采集")
                self.output_var.set(output_dir)

    def _choose_output(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.output_var.set(path)
            self._output_manual_set = True  # 标记用户手动设置了

    def _start_collect(self):
        excel_path = self.excel_var.get().strip()
        output_dir = self.output_var.get().strip()
        use_selenium = self.selenium_var.get()

        if not excel_path:
            messagebox.showwarning("提示", "请选择Excel文件！")
            return
        if not os.path.exists(excel_path):
            messagebox.showerror("错误", "Excel文件不存在！")
            return
        if not output_dir:
            messagebox.showwarning("提示", "请选择输出目录！")
            return

        if use_selenium and not SELENIUM_AVAILABLE:
            messagebox.showwarning("提示", "未安装 selenium，请先运行: pip install selenium")
            return

        os.makedirs(output_dir, exist_ok=True)

        self.start_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.status_var.set("采集中...")

        self.collector = ArticleCollector(
            log_callback=self._log,
            progress_callback=self._progress,
            use_selenium=use_selenium
        )

        self.thread = threading.Thread(
            target=self._run_collect,
            args=(excel_path, output_dir),
            daemon=True
        )
        self.thread.start()

    def _run_collect(self, excel_path, output_dir):
        try:
            self.collector.collect(excel_path, output_dir)
        except Exception as e:
            self._log(f"\n程序异常: {e}")
            import traceback
            self._log(traceback.format_exc())
        finally:
            self.root.after(0, self._on_collect_finish)

    def _on_collect_finish(self):
        self.start_btn.config(state='normal')
        self.stop_btn.config(state='disabled')
        self.status_var.set("采集结束")

    def _stop_collect(self):
        if self.collector:
            self.collector.stop()
            self._log("正在停止...")
            self.stop_btn.config(state='disabled')

    def _open_output(self):
        output_dir = self.output_var.get().strip()
        if not output_dir:
            return
        os.makedirs(output_dir, exist_ok=True)
        try:
            if sys.platform == 'win32':
                os.startfile(output_dir)
            elif sys.platform == 'darwin':
                os.system(f'open "{output_dir}"')
            else:
                os.system(f'xdg-open "{output_dir}"')
        except Exception as e:
            messagebox.showerror("错误", f"无法打开目录: {e}")

    def _clear_log(self):
        self.log_text.config(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.config(state='disabled')


def main():
    root = tk.Tk()

    try:
        style = ttk.Style()
        if 'clam' in style.theme_names():
            style.theme_use('clam')
    except Exception:
        pass

    app = App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
