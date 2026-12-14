"""Natural-language entry for whole-presentation edits."""
from base64 import b64decode
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import queue
import sys
import threading
import tkinter as tk
from tkinter import messagebox, ttk

import pythoncom
import win32com.client

import deck_ai_agent
from deck_object_tools import LABELS


LOG = logging.getLogger('deck_ai')


def connect_deck(name):
    target = os.path.normcase(name)
    if os.path.isabs(name):
        # Resolve the running document first; more than one PowerPoint process can be running.
        rot = pythoncom.GetRunningObjectTable()
        context = pythoncom.CreateBindCtx(0)
        for moniker in rot.EnumRunning():
            try:
                if os.path.normcase(moniker.GetDisplayName(context, None)) != target:
                    continue
                deck = win32com.client.gencache.EnsureDispatch(rot.GetObject(moniker).QueryInterface(pythoncom.IID_IDispatch))
                if os.path.normcase(deck.FullName) == target and deck.Windows.Count:
                    return deck.Application, deck
            except (AttributeError, TypeError, pythoncom.com_error):
                continue
    try:
        app = win32com.client.gencache.EnsureDispatch(win32com.client.GetActiveObject('PowerPoint.Application'))
        matches = [deck for deck in app.Presentations if os.path.normcase(deck.FullName) == target and deck.Windows.Count]
        if len(matches) == 1:
            return app, matches[0]
    except pythoncom.com_error as error:
        raise RuntimeError('无法连接正在运行的 PowerPoint，请从该课件重新打开助手。') from error
    raise RuntimeError('打开此入口时的课件已关闭或改名，请从需要修改的课件重新打开。')


def deck_window(app, deck):
    try:
        window = app.ActiveWindow
        if window and window.Presentation.FullName == deck.FullName:
            return window
    except (AttributeError, pythoncom.com_error):
        pass
    return deck.Windows.Item(1)


class DeckAi:
    def __init__(self, root, name):
        self.root = root
        self.messages = queue.Queue()
        self.cancel = threading.Event()
        self.state = 'ready'
        self.preview = None
        self.row_details = {}
        self.polish_panel = None
        self.sync_panel = None
        _, deck = connect_deck(name)
        self.name = name
        root.title('AI 改整份课件')
        root.geometry('720x485')
        root.minsize(580, 390)
        root.protocol('WM_DELETE_WINDOW', self.close)
        view = ttk.Frame(root, padding=16)
        view.pack(fill='both', expand=True)
        ttk.Label(view, text='课件 · ' + deck.Name).pack(anchor='w')
        ttk.Label(view, text='输入要对整份课件做的修改').pack(anchor='w', pady=(12, 4))
        self.prompt = tk.Text(view, height=3, wrap='word')
        self.prompt.pack(fill='x')
        self.prompt.bind('<<Modified>>', self.on_prompt_changed)
        ttk.Label(view, text='例如：把第 3 页写着「重点字词」的文本框往下移 5 磅。').pack(anchor='w', pady=(5, 0))
        ttk.Label(view, text='模型会收到指令和它查到的对象信息。「直接修改」会执行校验通过的改动，「扫描并预览」可先核对。',
                  wraplength=620).pack(anchor='w', pady=(4, 12))

        table = ttk.Frame(view)
        table.pack(fill='both', expand=True)
        self.rows = ttk.Treeview(table, columns=('page', 'quote', 'offset'), show='headings')
        self.rows.heading('page', text='页码')
        self.rows.heading('quote', text='对象或对应文字')
        self.rows.heading('offset', text='预计修改（双击查看详情）')
        self.rows.column('page', width=65, stretch=False, anchor='center')
        self.rows.column('quote', width=200)
        self.rows.column('offset', width=340)
        self.rows.bind('<Double-1>', self.show_details)
        scrollbar = ttk.Scrollbar(table, orient='vertical', command=self.rows.yview)
        self.rows.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side='right', fill='y')
        self.rows.pack(side='left', fill='both', expand=True)

        self.status = tk.StringVar(value='生成预览后，可以核对受影响的页和文字。')
        ttk.Label(view, textvariable=self.status, wraplength=550).pack(fill='x', pady=(8, 6))
        buttons = ttk.Frame(view)
        buttons.pack(fill='x')
        self.polish_button = ttk.Button(buttons, text='整稿美化副本', command=self.open_polish)
        self.polish_button.pack(side='left')
        self.sync_button = ttk.Button(buttons, text='跨页同步相似对象', command=self.open_geometry_sync)
        self.sync_button.pack(side='left', padx=6)
        ttk.Button(buttons, text='关闭', command=self.close).pack(side='right')
        self.apply_button = ttk.Button(buttons, text='批量应用', command=self.apply, state='disabled')
        self.apply_button.pack(side='right', padx=6)
        self.scan_button = ttk.Button(buttons, text='扫描并预览', command=self.scan)
        self.scan_button.pack(side='right')
        self.direct_button = ttk.Button(buttons, text='直接修改', command=lambda: self.scan(direct=True))
        self.direct_button.pack(side='right', padx=(0, 6))
        self.prompt.focus_set()
        self.root.after(100, self.check_messages)

    def open_polish(self):
        from deck_polish_panel import PolishPanel
        if self.polish_panel and self.polish_panel.window.winfo_exists():
            self.polish_panel.window.lift()
            return
        self.polish_panel = PolishPanel(self.root, connect_deck, self.name,
                                        self.prompt.get('1.0', 'end-1c').strip())

    def open_geometry_sync(self):
        from deck_geometry_sync import SyncPanel
        if self.sync_panel and self.sync_panel.window.winfo_exists():
            self.sync_panel.window.lift()
            return
        try:
            app, deck = connect_deck(self.name)
            self.sync_panel = SyncPanel(self.root, app, deck, deck_window(app, deck))
        except (AttributeError, ValueError, RuntimeError, pythoncom.com_error) as error:
            messagebox.showerror('无法打开跨页同步', str(error), parent=self.root)

    def on_prompt_changed(self, _event):
        if not self.prompt.edit_modified():
            return
        self.prompt.edit_modified(False)
        if self.preview is not None:
            self.reset_preview()
            self.status.set('指令已更新，请重新扫描。')

    def reset_preview(self):
        self.preview = None
        self.row_details.clear()
        self.rows.delete(*self.rows.get_children())
        self.apply_button.configure(state='disabled')

    def start(self, kind, work):
        self.state = kind
        self.scan_button.configure(state='disabled')
        self.direct_button.configure(state='disabled')
        self.polish_button.configure(state='disabled')
        self.sync_button.configure(state='disabled')
        self.apply_button.configure(state='disabled')
        self.prompt.configure(state='disabled')

        def run():
            pythoncom.CoInitialize()
            try:
                self.messages.put(('done', work()))
            except Exception as error:
                LOG.exception('%s failed', kind)
                self.messages.put(('error', str(error)))
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=run, daemon=True).start()

    def progress(self, page, total):
        self.messages.put(('status', f'正在检查第 {page} / {total} 页…'))

    def scan(self, *, direct=False):
        instruction = self.prompt.get('1.0', 'end-1c').strip()
        if not instruction:
            self.status.set('请先输入修改要求。')
            return
        self.reset_preview()
        self.status.set('正在理解指令…')

        def work():
            app, deck = connect_deck(self.name)
            plan = deck_ai_agent.plan(app, deck, instruction, self.progress, self.cancel.is_set,
                                      lambda value: self.messages.put(('status', value)))
            return plan, direct

        self.start('scanning', work)

    def apply(self):
        if self.preview is None or not self.preview.can_apply:
            return
        plan = self.preview
        self.status.set('正在复核课件并应用…')

        def work():
            app, deck = connect_deck(self.name)
            if deck.ReadOnly or deck.Final:
                raise RuntimeError('当前课件处于只读状态或已标记为最终版本。请先启用编辑。')
            window = deck_window(app, deck)
            window.Activate()
            count = plan.apply(app, deck, self.progress)
            page = plan.first_page
            shown = False
            if page:
                try:
                    window.View.GotoSlide(page)
                    shown = int(window.View.Slide.SlideIndex) == page
                except (AttributeError, pythoncom.com_error):
                    LOG.exception('Unable to show changed slide %s', page)
            LOG.info('Verified %s edits; first slide=%s; shown=%s', count, page, shown)
            return count, plan.item_label, page, shown

        self.start('applying', work)

    def check_messages(self):
        try:
            while True:
                event, data = self.messages.get_nowait()
                if event == 'status':
                    self.status.set(data)
                    continue
                previous = self.state
                self.state = 'ready'
                self.scan_button.configure(state='normal')
                self.direct_button.configure(state='normal')
                self.polish_button.configure(state='normal')
                self.sync_button.configure(state='normal')
                self.prompt.configure(state='normal')
                if event == 'error':
                    self.reset_preview()
                    self.status.set(data)
                    messagebox.showerror('课件修改未完成', data, parent=self.root)
                elif previous == 'applying':
                    self.preview = None
                    count, label, page, shown = data
                    where = f'已跳到第 {page} 页。' if shown else f'首处改动在第 {page} 页。'
                    self.status.set(f'已写入并核对 {count} {label}。{where}可以在 PowerPoint 中撤销。')
                    if shown:
                        self.root.iconify()
                    else:
                        messagebox.showinfo('已写入课件', self.status.get(), parent=self.root)
                else:
                    plan, direct = data
                    self.show_preview(plan)
                    if direct and plan.can_apply:
                        self.apply()
                    elif direct:
                        messagebox.showinfo('没有应用改动', plan.message, parent=self.root)
        except queue.Empty:
            pass
        self.root.after(100, self.check_messages)

    def show_preview(self, plan):
        self.preview = plan
        if plan.brush:
            for move in plan.brush.moves:
                direction = '下移' if move.delta > 0 else '上移'
                row = self.rows.insert('', 'end', values=(move.page, move.quote, f'{direction} {abs(move.delta):.2f} pt'))
                self.row_details[row] = f'第 {move.page} 页衬条「{move.quote}」：{direction} {abs(move.delta):.2f} pt'
        for change in plan.changes:
            label = LABELS[change.key]
            before, after = str(change.before), str(change.after)
            brief = f'{label}：{before[:30]} → {after[:30]}'.replace('\r', ' ').replace('\n', ' ')
            row = self.rows.insert('', 'end', values=(change.page, change.name, brief))
            self.row_details[row] = f'第 {change.page} 页 · {change.name}\n{label}\n\n原值：{before}\n\n新值：{after}'
        if plan.can_apply:
            self.apply_button.configure(state='normal')
        self.status.set(plan.message)

    def show_details(self, event):
        text = self.row_details.get(self.rows.identify_row(event.y))
        if text:
            messagebox.showinfo('修改预览', text, parent=self.root)

    def close(self):
        if self.polish_panel and self.polish_panel.window.winfo_exists():
            if self.polish_panel.busy:
                self.polish_panel.cancel()
                return
            self.polish_panel.close()
        if self.state == 'applying':
            self.status.set('正在应用，完成后可以关闭。')
            return
        self.cancel.set()
        self.root.destroy()


def main(deck_path=None):
    log_path = Path(os.environ['LOCALAPPDATA']) / 'PPT校对助手' / 'ai-deck.log'
    handler = RotatingFileHandler(log_path, maxBytes=256000, backupCount=1, encoding='utf-8')
    handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
    LOG.addHandler(handler)
    LOG.setLevel(logging.INFO)
    root = tk.Tk()
    try:
        if deck_path is None:
            if len(sys.argv) >= 3 and sys.argv[1] == '--file':
                path_file = Path(sys.argv[2])
                deck_path = path_file.read_text('utf-8-sig').strip()
                try:
                    path_file.unlink(missing_ok=True)
                except OSError:
                    pass
            elif len(sys.argv) >= 2:
                deck_path = b64decode(sys.argv[1], validate=True).decode('utf-8')
            else:
                app = win32com.client.GetActiveObject('PowerPoint.Application')
                deck_path = app.ActiveWindow.Presentation.FullName
        DeckAi(root, deck_path)
    except Exception as error:
        root.withdraw()
        messagebox.showerror('AI 改整份课件', str(error), parent=root)
        root.destroy()
        return
    root.mainloop()


if __name__ == '__main__':
    main()
