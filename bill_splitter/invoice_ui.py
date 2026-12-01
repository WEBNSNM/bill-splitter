from queue import Empty, Queue
from threading import Thread
from tkinter import Toplevel, filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from .invoices import export_group, plan_invoices


def open_invoices(parent):
    paths = filedialog.askopenfilenames(parent=parent, title='选择发票 PDF 及配套文件',
                                        filetypes=[('电子发票', '*.pdf *.ofd *.xml')])
    if not paths:
        return
    win = Toplevel(parent)
    win.title('发票重命名预览')
    win.geometry('880x520')
    bar = ttk.Frame(win, padding=8)
    bar.pack(side='bottom', fill='x')
    preview = ScrolledText(win, wrap='word', padx=10, pady=10)
    preview.pack(fill='both', expand=True)
    preview.configure(state='disabled')
    status = ttk.Label(bar, text='正在读取发票，请稍候…')
    status.pack(side='left')
    plans = []

    def export():
        folder = filedialog.askdirectory(parent=win, title='选择重命名副本的保存位置')
        if not folder:
            return
        failures = []
        for group in plans:
            try:
                export_group(group, folder)
            except OSError as exc:
                failures.append(f'{group[0][1]}：{exc}')
        summary = f'已导出 {len(plans) - len(failures)} 组发票。'
        if failures:
            messagebox.showwarning('导出结果', summary + '\n' + '\n'.join(failures), parent=win)
        else:
            messagebox.showinfo('导出结果', summary, parent=win)

    button = ttk.Button(bar, text='导出重命名副本', command=export, state='disabled')
    button.pack(side='right')
    results = Queue()

    def read_batch():
        try:
            results.put(plan_invoices(paths))
        except Exception as exc:
            results.put(([], [str(exc)]))

    def show_results():
        try:
            batch, errors = results.get_nowait()
        except Empty:
            win.after(100, show_results)
            return
        plans.extend(batch)
        preview.configure(state='normal')
        for group in plans:
            for source, name in group:
                preview.insert('end', f'{source.name}\n  → {name}\n')
            preview.insert('end', '\n')
        for error in errors:
            preview.insert('end', f'待核对：{error}\n')
        preview.configure(state='disabled')
        status.configure(text=f'可导出 {len(plans)} 组，待核对 {len(errors)} 项')
        if plans:
            button.configure(state='normal')

    Thread(target=read_batch, daemon=True).start()
    win.after(100, show_results)
