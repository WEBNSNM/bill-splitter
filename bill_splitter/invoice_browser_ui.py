import base64
import json
import queue
import shutil
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .invoice_batch import InvoiceResult, run_invoice
from .invoice_batch_ui import build_batch_tab
from .invoices import verification_name

RULE_COLORS = {'红色': 'red', '蓝色': 'blue'}
CANCEL = object()
DEFAULT_CONFIG = Path(__file__).resolve().parent.parent / 'assets' / 'invoice_check.json'


def config_path():
    """查验配置随项目走：源码运行用项目内 assets 文件，打包运行用 EXE 同目录的文件。"""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent / DEFAULT_CONFIG.name
    return DEFAULT_CONFIG


def ensure_config(target=None, default=DEFAULT_CONFIG):
    """配置不存在时从内置默认复制一份；已存在则保留手动修改。"""
    target = Path(target or config_path())
    if not target.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(default, target)
    return target


def unique_pdf_path(directory, stem):
    target = Path(directory) / f'{stem}.pdf'
    sequence = 2
    while target.exists():
        target = Path(directory) / f'{stem}_{sequence}.pdf'
        sequence += 1
    return target


def open_invoice_browser_test(parent):
    window = tk.Toplevel(parent)
    window.title('发票查验')
    window.transient(parent)
    window.minsize(650, 420)
    tabs = ttk.Notebook(window)
    tabs.pack(fill='both', expand=True, padx=10, pady=10)
    form = ttk.Frame(tabs, padding=12)
    batch = ttk.Frame(tabs, padding=12)
    tabs.add(form, text='单张查验')
    tabs.add(batch, text='批量查验')
    running = False

    def busy(value=None):
        nonlocal running
        if value is not None:
            running = value
            window.protocol('WM_DELETE_WINDOW', window.bell if running else window.destroy)
        return running
    form.columnconfigure(1, weight=1)
    form.rowconfigure(6, weight=1)
    sample_path = tk.StringVar(master=window)
    save_dir = tk.StringVar(master=window)
    save_name = tk.StringVar(master=window)
    status = tk.StringVar(master=window)
    captcha_text = tk.StringVar(master=window)
    completed = queue.Queue()
    answers = queue.Queue()

    def choose(variable, filetypes):
        selected = filedialog.askopenfilename(parent=window, filetypes=filetypes)
        if selected:
            variable.set(selected)
        return bool(selected)

    def choose_sample():
        if not choose(sample_path, [('PDF 文件', '*.pdf')]):
            return
        # 选择源发票时即读取备注和金额，查验成功后直接用于另存命名
        try:
            save_name.set(verification_name(sample_path.get()))
        except Exception as error:
            save_name.set('')
            messagebox.showwarning('发票查验自测', f'无法从源发票读取备注和金额：{error}\n查验结果将不会另存。',
                                   parent=window)

    def choose_dir():
        selected = filedialog.askdirectory(parent=window)
        if selected:
            save_dir.set(selected)

    config_file = config_path()

    def load_settings():
        return json.loads(ensure_config(config_file).read_text(encoding='utf-8-sig'))

    build_batch_tab(batch, window, load_settings, busy)

    def edit_config():
        try:
            ensure_config(config_file)
        except OSError as error:
            messagebox.showerror('发票查验自测', f'无法创建配置文件：{error}', parent=window)
            return
        subprocess.Popen(['notepad.exe', str(config_file)])

    # 配置固定使用项目内的文件，可点「编辑」手动修改后保存
    ttk.Label(form, text='查验配置').grid(row=0, column=0, sticky='w', pady=6)
    ttk.Label(form, text=str(config_file), foreground='#666').grid(row=0, column=1, sticky='w', padx=10)
    ttk.Button(form, text='编辑', command=edit_config).grid(row=0, column=2)
    ttk.Label(form, text='源发票').grid(row=1, column=0, sticky='w', pady=6)
    ttk.Entry(form, textvariable=sample_path, state='readonly').grid(row=1, column=1, sticky='ew', padx=10)
    ttk.Button(form, text='选择', command=choose_sample).grid(row=1, column=2)
    ttk.Label(form, text='另存名称').grid(row=2, column=0, sticky='w', pady=6)
    ttk.Label(form, textvariable=save_name).grid(row=2, column=1, columnspan=2, sticky='w', padx=10)
    ttk.Label(form, text='保存目录').grid(row=3, column=0, sticky='w', pady=6)
    ttk.Entry(form, textvariable=save_dir).grid(row=3, column=1, sticky='ew', padx=10)
    ttk.Button(form, text='选择', command=choose_dir).grid(row=3, column=2)

    captcha_frame = ttk.LabelFrame(form, text='验证码（请看图输入）', padding=10)
    captcha_image = ttk.Label(captcha_frame)
    captcha_image.grid(row=0, column=0, rowspan=2, padx=(0, 12))
    captcha_prompt = tk.Label(captcha_frame, font=('Microsoft YaHei UI', 12, 'bold'))
    captcha_prompt.grid(row=0, column=1, columnspan=3, sticky='w')
    captcha_entry = ttk.Entry(captcha_frame, textvariable=captcha_text, width=12, font=('Consolas', 14))
    captcha_entry.grid(row=1, column=1, sticky='w')

    def answer(value):
        if value is not None and value is not CANCEL and not value.strip():
            captcha_entry.focus_set()
            return
        captcha_frame.grid_remove()
        status.set('正在 Edge 中运行自测…')
        answers.put(value.strip() if isinstance(value, str) else value)

    ttk.Button(captcha_frame, text='填入并查验', style='Primary.TButton',
               command=lambda: answer(captcha_text.get())).grid(row=1, column=2, padx=8)
    ttk.Button(captcha_frame, text='换一张', command=lambda: answer(None)).grid(row=1, column=3)
    ttk.Button(captcha_frame, text='取消', command=lambda: answer(CANCEL)).grid(row=1, column=4, padx=(8, 0))
    captcha_entry.bind('<Return>', lambda _event: answer(captcha_text.get()))

    report_view = tk.Text(form, height=8, wrap='word', state='disabled')
    report_view.grid(row=6, column=0, columnspan=3, sticky='nsew', pady=10)

    def worker(config, sample, target):
        report = {'passed': False, 'steps': []}
        result = InvoiceResult(sample)
        try:
            from playwright.sync_api import sync_playwright

            if not sample.is_file() or sample.suffix.lower() != '.pdf':
                raise ValueError('请选择有效的 PDF 源发票')
            settings = json.loads(config.read_text(encoding='utf-8-sig'))
            timeout = settings.get('manual_timeout_ms', 180000) / 1000

            def on_captcha(prompt, rule, image):
                completed.put(('captcha', prompt, rule, image))
                try:
                    value = answers.get(timeout=timeout)
                except queue.Empty:
                    raise TimeoutError('等待输入验证码超时') from None
                if value is CANCEL:
                    raise RuntimeError('已取消')
                return value

            completed.put(('running',))
            with sync_playwright() as playwright:
                browser = playwright.chromium.launch(channel='msedge', headless=False)
                try:
                    report['steps'] = run_invoice(
                        browser, settings, result, target, on_captcha, lambda _result: None,
                        on_manual=lambda: completed.put(None),
                        on_keep_open=lambda error: completed.put(('keep_open', error)),
                    )
                finally:
                    browser.close()
            result.finish()
            report['passed'] = True
        except Exception as error:
            report['error'] = str(error)
            result.status, result.reason = '失败', str(error)
        report['商品核对'] = {'接口条数': result.interface_count,
                          '查验 PDF 条数': result.pdf_count, '状态': result.status,
                          '原因': result.reason}
        completed.put(report)

    def show_captcha(prompt, rule, image):
        try:
            photo = tk.PhotoImage(master=window, data=base64.b64encode(image).decode('ascii'))
            if photo.width() < 200:
                photo = photo.zoom(2)
            captcha_image.configure(image=photo, text='')
            captcha_image.image = photo
        except tk.TclError:
            captcha_image.configure(image='', text='图片无法显示，请查看 Edge 页面')
        captcha_prompt.configure(text=f'{prompt or "请输入验证码"}（规则：{rule}）',
                                 fg=RULE_COLORS.get(rule, 'black'))
        captcha_text.set('')
        captcha_frame.grid(row=5, column=0, columnspan=3, sticky='ew', pady=6)
        status.set('请看图输入验证码')
        window.lift()
        captcha_entry.focus_set()

    def show_report():
        try:
            report = completed.get_nowait()
        except queue.Empty:
            window.after(150, show_report)
            return
        if report is None:
            status.set('请在 Edge 中输入验证码并点击查验')
            window.after(150, show_report)
            return
        if report == ('running',):
            status.set('正在 Edge 中运行自测…')
            window.after(150, show_report)
            return
        if isinstance(report, tuple) and report[0] == 'keep_open':
            captcha_frame.grid_remove()
            error = report[1]
            status.set(('出错，' if error else '') + '浏览器已保留，关闭 Edge 窗口后显示完整报告')
            if error:
                report_view.configure(state='normal')
                report_view.delete('1.0', 'end')
                report_view.insert('1.0', f'错误：{error}')
                report_view.configure(state='disabled')
            window.after(150, show_report)
            return
        if isinstance(report, tuple):
            show_captcha(*report[1:])
            window.after(150, show_report)
            return
        captcha_frame.grid_remove()
        report_view.configure(state='normal')
        report_view.delete('1.0', 'end')
        report_view.insert('1.0', json.dumps(report, ensure_ascii=False, indent=2))
        report_view.configure(state='disabled')
        if not report['passed']:
            status.set('查验失败')
        else:
            counts = report['商品核对']
            numbers = [str(counts[key]) if counts[key] is not None else '—'
                       for key in ('接口条数', '查验 PDF 条数')]
            status.set(f"已保存 · {counts['状态']} · 接口 / PDF：{' / '.join(numbers)}")
        start_button.configure(state='normal')
        busy(False)

    def start():
        if busy():
            return
        directory = save_dir.get().strip()
        if not directory:
            messagebox.showinfo('发票查验自测', '请选择保存目录。', parent=window)
            return
        if not Path(directory).is_dir():
            messagebox.showinfo('发票查验自测', '保存目录不存在。', parent=window)
            return
        if not sample_path.get():
            messagebox.showinfo('发票查验自测', '请选择源发票 PDF。', parent=window)
            return
        if not save_name.get():
            messagebox.showinfo('发票查验自测', '源发票未读取到备注和金额，无法另存。', parent=window)
            return
        try:
            ensure_config(config_file)
        except OSError as error:
            messagebox.showerror('发票查验自测', f'无法创建配置文件：{error}', parent=window)
            return
        target = unique_pdf_path(directory, save_name.get())
        while not answers.empty():
            answers.get_nowait()
        start_button.configure(state='disabled')
        status.set('正在准备源发票…')
        busy(True)
        threading.Thread(target=worker, args=(config_file, Path(sample_path.get()), target),
                         daemon=True).start()
        window.after(150, show_report)

    start_button = ttk.Button(form, text='开始查验', style='Primary.TButton', command=start)
    start_button.grid(row=4, column=0, sticky='w', pady=6)
    ttk.Label(form, textvariable=status).grid(row=4, column=1, columnspan=2, sticky='w', padx=10)
