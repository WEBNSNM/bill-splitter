import os
import queue
import threading
import tkinter as tk
from io import BytesIO
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

from .invoice_batch import (
    InvoiceResult, create_batch_directory, find_verified_invoices, run_batch, write_batch_report,
)


def build_batch_tab(form, window, load_settings, busy):
    sources = []
    challenges = {}
    directory = tk.StringVar(master=form)
    concurrency = tk.StringVar(master=form, value='3')
    progress = tk.StringVar(master=form, value='已选 0 张')
    selected_reason = tk.StringVar(master=form)
    stop = threading.Event()
    report_path = None
    last_output = None
    displayed = {}
    row_ids = {}
    retry_states = {'待复核', '失败', '已停止', '未处理'}
    terminal_states = retry_states | {'通过'}

    toolbar = ttk.Frame(form)
    toolbar.pack(fill='x', pady=(0, 8))
    ttk.Label(toolbar, text='保存目录').pack(side='left')
    ttk.Entry(toolbar, textvariable=directory, state='readonly').pack(side='left', fill='x', expand=True, padx=8)

    def choose_directory():
        path = filedialog.askdirectory(parent=window)
        if path:
            directory.set(path)

    folder_button = ttk.Button(toolbar, text='选择', command=choose_directory)
    folder_button.pack(side='left')
    ttk.Label(toolbar, text='并发数').pack(side='left', padx=(12, 4))
    spin = ttk.Spinbox(toolbar, from_=1, to=10, width=4, textvariable=concurrency)
    spin.pack(side='left')

    actions = ttk.Frame(form)
    actions.pack(fill='x', pady=(0, 8))
    ttk.Label(actions, textvariable=progress).pack(side='right')
    bar = ttk.Progressbar(form, mode='determinate')
    bar.pack(fill='x', pady=(0, 8))

    columns = ('source', 'status', 'interface', 'pdf')
    table_frame = ttk.Frame(form)
    table_frame.pack(fill='both', expand=True)
    table = ttk.Treeview(table_frame, columns=columns, show='headings', height=7, selectmode='browse')
    scrollbar = ttk.Scrollbar(table_frame, orient='vertical', command=table.yview)
    table.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side='right', fill='y')
    table.pack(side='left', fill='both', expand=True)
    for column, label, width in zip(columns, ('源发票', '状态', '接口条数', 'PDF 条数'),
                                    (310, 106, 84, 84)):
        table.heading(column, text=label)
        table.column(column, width=width, stretch=column == 'source', anchor='w' if column == 'source' else 'center')
    ttk.Label(form, textvariable=selected_reason, wraplength=680).pack(fill='x', pady=4)

    captcha_frame = ttk.LabelFrame(form, text='待填验证码', padding=4)
    captcha_frame.pack(fill='x', pady=(4, 0))
    canvas = tk.Canvas(captcha_frame, height=165, highlightthickness=0)
    scroll = ttk.Scrollbar(captcha_frame, orient='vertical', command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set)
    scroll.pack(side='right', fill='y')
    canvas.pack(side='left', fill='x', expand=True)
    cards = ttk.Frame(canvas)
    card_window = canvas.create_window(0, 0, window=cards, anchor='nw')
    cards.bind('<Configure>', lambda _event: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<Configure>', lambda event: canvas.itemconfigure(card_window, width=event.width))
    cards.columnconfigure(1, weight=1)

    def show_reason(_event=None):
        selected = table.selection()
        result = displayed.get(selected[0]) if selected else None
        selected_reason.set((result.reason or str(result.output or '')) if result else '')

    table.bind('<<TreeviewSelect>>', show_reason)

    def show_result(result):
        source = result.source
        if source not in row_ids:
            row_ids[source] = table.insert('', 'end')
        row = row_ids[source]
        displayed[row] = result
        counts = tuple('—' if count is None else count for count in (result.interface_count, result.pdf_count))
        table.item(row, values=(source.name, result.status, *counts))
        if result.status != '等待验证码' and source in challenges:
            challenges.pop(source).destroy()
        if table.selection() == (row,):
            show_reason()

    def show_captcha(source, prompt, rule, data, answers):
        if source in challenges:
            challenges.pop(source).destroy()
        card = ttk.Frame(cards, padding=4)
        challenges[source] = card
        card.pack(fill='x')
        card.columnconfigure(1, weight=1)
        try:
            with Image.open(BytesIO(data)) as image:
                image.thumbnail((180, 55))
                card.photo = ImageTk.PhotoImage(image.convert('RGB'), master=card)
            ttk.Label(card, image=card.photo).grid(row=0, column=0, rowspan=2, padx=(0, 8))
        except (OSError, tk.TclError):
            ttk.Label(card, text='图片无法显示').grid(row=0, column=0, padx=(0, 8))
        ttk.Label(card, text=source.name, wraplength=260).grid(row=0, column=1, sticky='w')
        ttk.Label(card, text=f'{prompt}  {rule}', wraplength=260).grid(row=1, column=1, sticky='w')
        entry = ttk.Entry(card, width=12)
        entry.grid(row=0, column=2, rowspan=2, padx=6)

        def submit(refresh=False):
            value = None if refresh else entry.get().strip()
            if value == '':
                entry.focus_set()
                return
            answers.put(value)
            challenges.pop(source).destroy()
            if challenges:
                next_card = next(iter(challenges.values()))
                next_card.entry.focus_set()
                canvas.update_idletasks()
                canvas.yview_moveto(next_card.winfo_y() / max(cards.winfo_height(), 1))

        card.entry = entry
        entry.bind('<Return>', lambda _event: submit())
        ttk.Button(card, text='查验', command=submit).grid(row=0, column=3, rowspan=2, padx=(0, 4))
        ttk.Button(card, text='换一张', command=lambda: submit(True)).grid(row=0, column=4, rowspan=2)
        if len(challenges) == 1:
            entry.focus_set()

    def choose_files():
        nonlocal report_path, last_output
        paths = filedialog.askopenfilenames(parent=window, filetypes=[('PDF 文件', '*.pdf')])
        if not paths:
            return
        sources[:] = list(dict.fromkeys(map(Path, paths)))
        window.geometry(f'{max(window.winfo_width(), 850)}x{max(window.winfo_height(), 620)}')
        table.delete(*table.get_children())
        displayed.clear()
        row_ids.clear()
        selected_reason.set('')
        report_path = None
        last_output = None
        retry_button.state(['disabled'])
        report_button.state(['disabled'])
        for source in sources:
            show_result(InvoiceResult(source))
        progress.set(f'已选 {len(sources)} 张')
        bar.configure(maximum=len(sources), value=0)

    def open_report():
        try:
            os.startfile(report_path)
        except OSError as error:
            messagebox.showerror('查验报告', str(error), parent=window)

    def start(retry=False):
        nonlocal last_output
        if busy():
            return
        output = last_output if retry else Path(directory.get())
        try:
            limit = int(concurrency.get())
            if not 1 <= limit <= 10:
                raise ValueError
        except ValueError:
            messagebox.showinfo('批量查验', '并发数须为 1–10 的整数。', parent=window)
            return
        if not sources or output is None or (not retry and not directory.get()) or not output.is_dir():
            messagebox.showinfo('批量查验', '请选择源发票和有效的保存目录。', parent=window)
            return
        if retry:
            pending = [result.source for result in displayed.values() if result.status in retry_states]
            if not pending:
                return
        else:
            pending = sources
        verified = find_verified_invoices(output, pending)
        results = [InvoiceResult(source) for source in pending if source not in verified]
        skip_count = len(sources) - len(results)
        skipped = f' · 已跳过 {skip_count}' if skip_count else ''
        if not results:
            for result in verified.values():
                show_result(result)
            progress.set(f'全部已查验{skipped}')
            bar.configure(maximum=skip_count, value=skip_count)
            retry_button.state(['disabled'])
            return
        try:
            settings = load_settings()
            batch_directory = create_batch_directory(output)
        except Exception as error:
            messagebox.showerror('批量查验', str(error), parent=window)
            return
        stop.clear()
        last_output = output
        busy(True)
        for result in (*verified.values(), *results):
            show_result(result)
        for control in (choose_button, folder_button, spin, start_button, retry_button, report_button):
            control.state(['disabled'])
        stop_button.state(['!disabled'])
        events = queue.Queue()
        progress.set(f'已完成 0 / {len(results)}{skipped}')
        bar.configure(maximum=len(results), value=0)

        def work():
            error = None
            report = batch_directory / '查验报告.csv'
            try:
                run_batch(results, settings, batch_directory, limit, events, stop)
            except Exception as exc:
                error = str(exc)
                for result in results:
                    if result.status not in terminal_states:
                        result.status, result.reason = '未处理', error
                        events.put(('status', result))
            try:
                write_batch_report(report, results)
            except Exception as exc:
                error = f'{error}\n报告保存失败：{exc}' if error else f'报告保存失败：{exc}'
                report = None
            events.put(('done', report, error))

        def poll():
            nonlocal report_path
            for _ in range(100):
                try:
                    kind, *event = events.get_nowait()
                except queue.Empty:
                    break
                if kind == 'status':
                    show_result(event[0])
                elif kind == 'captcha':
                    if not stop.is_set():
                        show_captcha(*event)
                else:
                    report_path, error = event
                    for control in (choose_button, folder_button, spin, start_button):
                        control.state(['!disabled'])
                    stop_button.state(['disabled'])
                    if report_path:
                        report_button.state(['!disabled'])
                    if any(result.status in retry_states for result in displayed.values()):
                        retry_button.state(['!disabled'])
                    busy(False)
                    counts = {status: sum(result.status == status for result in results) for status in terminal_states}
                    failed = counts['失败'] + counts['未处理'] + counts['已停止']
                    progress.set(f"通过 {counts['通过']} · 待复核 {counts['待复核']} · 失败或未完成 {failed}{skipped}")
                    bar.configure(value=len(results))
                    if error:
                        messagebox.showerror('批量查验', error, parent=window)
                    return
            done = sum(displayed[row_ids[result.source]].status in terminal_states for result in results)
            progress.set(f'已完成 {done} / {len(results)} · 等待验证码 {len(challenges)}{skipped}')
            bar.configure(value=done)
            window.after(100, poll)

        threading.Thread(target=work, daemon=True).start()
        window.after(100, poll)

    def stop_batch():
        stop.set()
        stop_button.state(['disabled'])
        for card in challenges.values():
            card.destroy()
        challenges.clear()

    choose_button = ttk.Button(actions, text='选择 PDF', command=choose_files)
    choose_button.pack(side='left', padx=(0, 4))
    start_button = ttk.Button(actions, text='开始查验', style='Primary.TButton', command=start)
    start_button.pack(side='left', padx=4)
    retry_button = ttk.Button(actions, text='重试失败 PDF', state='disabled', command=lambda: start(retry=True))
    retry_button.pack(side='left', padx=4)
    stop_button = ttk.Button(actions, text='停止', state='disabled', command=stop_batch)
    stop_button.pack(side='left', padx=4)
    report_button = ttk.Button(actions, text='查看报告', state='disabled', command=open_report)
    report_button.pack(side='left', padx=4)
