"""Whole-deck editing powered by the local Codex CLI on an isolated copy."""
from pathlib import Path
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import threading
import time

import deck_polish


LOG = logging.getLogger('deck_ai')
DEFAULT_MODEL = 'gpt-6.2-sol'
DEFAULT_REASONING = 'medium'


def find_codex():
    """Locate a working local codex.exe (skipping broken npm shims)."""
    candidates = []
    home = Path.home()
    releases = home / '.codex' / 'packages' / 'app-server-daemon' / 'releases'
    if releases.is_dir():
        found = sorted(releases.glob('*/bin/codex.exe'),
                       key=lambda p: p.stat().st_mtime, reverse=True)
        candidates.extend(found)
    winapps = Path(os.environ.get('ProgramFiles', r'C:\Program Files')) / 'WindowsApps'
    if winapps.is_dir():
        try:
            for item in sorted(winapps.glob('OpenAI.Codex_*/app/resources/codex.exe'),
                               key=lambda p: p.stat().st_mtime, reverse=True):
                candidates.append(item)
        except OSError:
            pass
    for extra in (
        home / '.codex' / 'plugins' / '.plugin-appserver' / 'codex.exe',
        home / '.codex' / '.sandbox-bin' / 'codex.exe',
    ):
        if extra.is_file():
            candidates.append(extra)
    which = shutil.which('codex.exe') or shutil.which('codex')
    if which:
        candidates.append(Path(which))

    seen = set()
    for path in candidates:
        resolved = str(path)
        if resolved.lower() in seen or not path.is_file():
            continue
        seen.add(resolved.lower())
        try:
            proc = subprocess.run([resolved, '--version'], capture_output=True,
                                  encoding='utf-8', errors='replace', timeout=10,
                                  creationflags=subprocess.CREATE_NO_WINDOW)
            if proc.returncode == 0 and 'codex' in (proc.stdout + proc.stderr).lower():
                return resolved
        except (OSError, subprocess.SubprocessError):
            continue
    raise RuntimeError('没有找到可用的本机 Codex CLI。请确认已安装并登录 Codex。')


def _codex_model_settings():
    """Read model name from ~/.codex/config.toml without loading MCP servers."""
    model = DEFAULT_MODEL
    config = Path.home() / '.codex' / 'config.toml'
    if config.is_file():
        try:
            text = config.read_text(encoding='utf-8', errors='replace')
            match = re.search(r'(?m)^\s*model\s*=\s*"([^"]+)"', text)
            if match:
                model = match.group(1)
        except OSError:
            pass
    return model, DEFAULT_REASONING


def _python_exe():
    exe = Path(sys.executable)
    if exe.name.lower() == 'pythonw.exe':
        console = exe.with_name('python.exe')
        if console.is_file():
            return str(console)
    return str(exe)


def _officecli_exe():
    installed = Path(os.environ['LOCALAPPDATA']) / 'OfficeCLI' / 'officecli.exe'
    executable = str(installed) if installed.is_file() else shutil.which('officecli')
    if not executable:
        raise RuntimeError('没有找到本机 OfficeCLI。')
    return executable


def _kill_tree(pid):
    try:
        subprocess.run(['taskkill', '/F', '/T', '/PID', str(pid)],
                       capture_output=True, timeout=10,
                       creationflags=subprocess.CREATE_NO_WINDOW)
    except (OSError, subprocess.SubprocessError):
        pass


def _build_prompt(instruction, total_pages, slide_size, officecli_exe, python_exe, render_tool):
    pw, ph = slide_size
    return f"""你正在帮用户修改一份 PowerPoint 课件的可编辑副本。

【用户要求】
{instruction}

【当前工作目录与文件】
- `work.pptx`：你要直接原地修改的目标课件（共 {total_pages} 页，尺寸 {pw:.1f}pt × {ph:.1f}pt）。
- `original.pptx`：原稿备份，只读参考，绝对不要修改或覆盖它。
- `before/slide-1.png` 到 `before/slide-{total_pages}.png`：已经提前用 PowerPoint 渲染好的原稿逐页截图，可以直接查看。

【可用工具】
1. OfficeCLI：`"{officecli_exe}"`（环境变量 `OFFICECLI_NO_AUTO_RESIDENT=1` 已设置，可直接使用 `view` / `query` / `get` / `set` / `batch` / `raw` / `raw-set` / `validate`）。
2. Python：`"{python_exe}"`（可用标准库 `zipfile` + `lxml` 等直接分析或批量改 XML）。
3. PowerPoint 真实渲染脚本：
   `"{python_exe}" "{render_tool}" work.pptx after 1 2 3`
   （最后可列出要渲染的页码，不传页码则渲染全部页面；输出为 `after/slide-<页码>.png`）。

【执行要求】
1. 只修改当前工作目录下的 `work.pptx`（及临时辅助文件），绝对不要改动工作目录外的任何文件，不要关闭用户的 PowerPoint 进程。
2. 先结合 `before/` 里的页面截图和 `work.pptx` 的对象结构，判断哪些页需要改、怎么改。
3. 改排版时如果移动或调整文本框，注意检查是否有对应的衬条、高亮条或装饰边框，避免错位、遮挡、越界、裁切或新增孤立的 1~2 字短行。
4. 除非用户明确要求改文字内容、删页或改配色，否则保留原文字、备注、页数、图片和装饰风格。
5. 修改后务必用上面的 PowerPoint 渲染脚本导出修改页到 `after/`，亲自查看渲染图核对效果；如果不满意就继续调整，直到视觉效果自然美观。
6. 完成后运行 `"{officecli_exe}" validate work.pptx` 确保文件结构有效。
7. 最后在当前工作目录写入 UTF-8 编码的 `summary.json`，格式如下：
   {{"summary": "一句话总结整体改动", "pages": {{"1": "第1页具体改了什么", "2": "第2页具体改了什么"}}}}
   只写有改动的页码即可（键为字符串页码）。
"""


def _summarize_command(cmd):
    text = re.sub(r'\s+', ' ', str(cmd or '')).strip()
    if 'deck_render_tool.py' in text:
        return 'PowerPoint 渲染检查中…'
    if 'officecli' in text.lower():
        if 'validate' in text.lower():
            return 'OfficeCLI 校验文件结构…'
        if 'batch' in text.lower() or ' set ' in text.lower() or 'raw-set' in text.lower():
            return 'OfficeCLI 正在修改副本…'
        return 'OfficeCLI 正在读取课件结构…'
    if len(text) > 72:
        text = text[:72] + '…'
    return f'执行：{text}'


def _run_codex(codex_exe, folder, prompt, status, cancelled, log_cb=None):
    model, reasoning = _codex_model_settings()
    args = [
        codex_exe, 'exec',
        '--skip-git-repo-check',
        '--ephemeral',
        '--ignore-user-config',
        '-m', model,
        '-c', f'model_reasoning_effort={reasoning}',
        '-s', 'danger-full-access',
        '-C', str(folder),
        '--json',
        '-',
    ]
    env = dict(os.environ, OFFICECLI_NO_AUTO_RESIDENT='1')
    LOG.info('Starting codex exec model=%s reasoning=%s cwd=%s', model, reasoning, folder)
    proc = subprocess.Popen(
        args,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding='utf-8',
        errors='replace',
        env=env,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )

    last_message = ''
    recent_errors = []
    step_count = 0

    def emit(text):
        if log_cb:
            log_cb(text)

    def read_output():
        nonlocal last_message, step_count
        assert proc.stdout is not None
        for raw in proc.stdout:
            line = raw.strip()
            if not line:
                continue
            if not line.startswith('{'):
                if 'ERROR' in line or 'error' in line.lower():
                    recent_errors.append(line[:240])
                continue
            try:
                event = json.loads(line)
            except ValueError:
                continue
            etype = event.get('type')
            if etype == 'item.started':
                item = event.get('item') or {}
                if item.get('type') == 'command_execution':
                    step_count += 1
                    brief = _summarize_command(item.get('command'))
                    status(f'Codex 第 {step_count} 步：{brief}')
                    emit(f'[{step_count}] {brief}')
            elif etype == 'item.completed':
                item = event.get('item') or {}
                itype = item.get('type')
                if itype == 'agent_message':
                    msg = (item.get('text') or '').strip()
                    if msg:
                        last_message = msg
                        first_line = msg.splitlines()[0][:90]
                        status(f'Codex：{first_line}')
                        emit(f'Codex：{first_line}')
                elif itype == 'error':
                    err_text = str(item.get('message') or item.get('text') or '')[:240]
                    if err_text:
                        recent_errors.append(err_text)
            elif etype == 'error':
                err_text = str(event.get('message') or event.get('error') or '')[:240]
                if err_text:
                    recent_errors.append(err_text)
            elif etype == 'turn.failed':
                err = event.get('error') or {}
                err_text = str(err.get('message') or err)[:240]
                if err_text:
                    recent_errors.append(err_text)

    reader = threading.Thread(target=read_output, daemon=True)
    reader.start()
    try:
        assert proc.stdin is not None
        proc.stdin.write(prompt)
        proc.stdin.close()
    except OSError:
        pass

    while proc.poll() is None:
        if cancelled():
            LOG.info('Cancelling codex pid=%s', proc.pid)
            _kill_tree(proc.pid)
            reader.join(timeout=5)
            raise InterruptedError('已取消 Codex 修改。')
        time.sleep(0.2)

    reader.join(timeout=10)
    if cancelled():
        raise InterruptedError('已取消 Codex 修改。')
    LOG.info('Codex exited code=%s steps=%s', proc.returncode, step_count)
    if proc.returncode != 0:
        detail = recent_errors[-1] if recent_errors else f'退出码 {proc.returncode}'
        raise RuntimeError(f'Codex 未完成修改：{detail}')
    return last_message


def _load_summary(folder):
    path = folder / 'summary.json'
    if not path.is_file():
        return '', {}
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        summary = str(data.get('summary') or '').strip()
        pages = {}
        raw_pages = data.get('pages')
        if isinstance(raw_pages, dict):
            for k, v in raw_pages.items():
                try:
                    pages[int(k)] = str(v).strip()[:300]
                except (TypeError, ValueError):
                    continue
        return summary, pages
    except (OSError, ValueError, TypeError):
        return '', {}


def run(app, deck, folder, instruction, status, cancelled, log_cb=None):
    def checkpoint():
        if cancelled():
            raise InterruptedError('已取消 Codex 修改。')

    if deck.HasVBProject:
        raise RuntimeError('该文稿含 VBA 宏，本次 .pptx 副本无法保留宏。')

    codex_exe = find_codex()
    officecli_exe = _officecli_exe()
    python_exe = _python_exe()
    render_tool = Path(__file__).resolve().with_name('deck_render_tool.py')
    if not render_tool.is_file():
        raise RuntimeError('缺少渲染脚本 deck_render_tool.py。')

    source_name = deck.FullName
    folder = Path(folder)
    before_dir = folder / 'before'
    final_dir = folder / 'final'
    before_dir.mkdir(parents=True, exist_ok=True)
    final_dir.mkdir(parents=True, exist_ok=True)

    source = folder / 'original.pptx'
    work = folder / 'work.pptx'
    final = folder / 'polished.pptx'

    status('正在复制当前课件（包含未保存的内容）…')
    deck.SaveCopyAs(str(source), 24, -1)
    shutil.copyfile(source, work)

    before = {}
    with deck_polish._open(app, source) as snapshot:
        total = snapshot.Slides.Count
        size = (float(snapshot.PageSetup.SlideWidth), float(snapshot.PageSetup.SlideHeight))
        for page in range(1, total + 1):
            checkpoint()
            status(f'PowerPoint 正在渲染原稿 {page}/{total}…')
            img_path = before_dir / f'slide-{page}.png'
            deck_polish._render(snapshot.Slides(page), snapshot, img_path)
            before[page] = img_path

    checkpoint()
    status('正在启动 Codex 分析并修改副本…')
    prompt = _build_prompt(instruction, total, size, officecli_exe, python_exe, render_tool)
    last_message = _run_codex(codex_exe, folder, prompt, status, cancelled, log_cb=log_cb)

    checkpoint()
    if not work.is_file() or work.stat().st_size == 0:
        raise RuntimeError('Codex 未生成有效的修改副本。')

    status('PowerPoint 正在保存可编辑副本并嵌入已用字符…')
    deck_polish._embed_subset(app, work, final, folder)

    summary_text, page_notes = _load_summary(folder)
    after = {}
    changed_pages = set()
    with deck_polish._open(app, final) as saved:
        final_total = saved.Slides.Count
        for page in range(1, final_total + 1):
            checkpoint()
            status(f'PowerPoint 正在渲染修订稿 {page}/{final_total}…')
            img_path = final_dir / f'slide-{page}.png'
            deck_polish._render(saved.Slides(page), saved, img_path)
            after[page] = img_path
            if page in before and deck_polish._different(before[page], img_path):
                changed_pages.add(page)
            elif page not in before:
                changed_pages.add(page)

    pages = []
    max_pages = max(total, len(after))
    for page in range(1, max_pages + 1):
        b_img = before.get(page) or after.get(page)
        a_img = after.get(page) or before.get(page)
        changed = page in changed_pages
        note = page_notes.get(page)
        if not note:
            if changed:
                note = summary_text or 'Codex 已调整此页。'
            else:
                note = '原样保留。'
        pages.append(deck_polish.ComparedPage(page, b_img, a_img, changed, note))

    has_output = bool(changed_pages) or (work.read_bytes() != source.read_bytes())
    if not has_output and last_message and not summary_text:
        LOG.info('Codex finished without modifying work.pptx')
    return deck_polish.Result(source_name, final if has_output else None, tuple(pages))
