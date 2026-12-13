"""管理本机的定期检查。用户明确确认具体版本后才写入六个 Skill。"""
import argparse
from contextlib import contextmanager
from datetime import datetime
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import stat
import subprocess
import sys
import tempfile
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parent))
import github_update as g

HOME = Path(os.environ.get('LOCALAPPDATA') or Path.home()/'.local/state')
ID = sha256(os.fsencode(os.path.normcase(str(HOME / 'NetSkills')) + '|' +
                        os.path.normcase(str(g.ROOT)))).hexdigest()[:16]
TASK = 'NetInfringementSkills-Check-' + ID
STORE = HOME / 'NetInfringementSkills' / ID
LICENSE = 'net-intake/references/LICENSE.md'
ESSENTIAL = {LICENSE, 'net-intake/scripts/github_update.py',
             'net-intake/scripts/update_manager.py', 'net-intake/references/版本更新.md'}
NAMES = {'net-intake':'首次分析', 'net-assess':'全案分析', 'net-notice':'投诉与举报',
         'net-procedure':'禁令与保全', 'net-identity':'身份调查', 'net-pleadings':'起诉与证据册'}
TITLE = '网络侵权纠纷办案工具套件'


def now():
    return datetime.now().astimezone().isoformat(timespec='seconds')


def read_state():
    path = STORE / 'settings.json'
    return json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}


def replace_file(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix='.net-update-', delete=False) as tmp:
        name = Path(tmp.name)
        try:
            tmp.write(data)
            tmp.flush()
            os.fsync(tmp.fileno())
        except Exception:
            tmp.close()
            name.unlink(missing_ok=True)
            raise
    try:
        os.replace(name, path)
    finally:
        name.unlink(missing_ok=True)


def save(**changes):
    state = {**read_state(), **changes}
    replace_file(STORE/'settings.json', json.dumps(state, ensure_ascii=False, indent=2).encode())
    return state


def first_use():
    """一次展示独立问题，旧版已设置的检查计划不再询问。"""
    skip = {'询问': False}
    path = STORE / 'settings.json'
    offered = STORE / 'formats-offered'
    tools = STORE / 'tools-offered'
    if STORE.resolve().is_relative_to(g.ROOT) or not all(
            (g.ROOT / name / 'SKILL.md').is_file() for name in g.NAMES):
        return skip
    can_update = sys.platform == 'win32' and shutil.which('git') is not None
    if tools.exists() and offered.exists() and (path.exists() or not can_update):
        return skip
    questions = []
    setup = False
    try:
        with install_lock():
            if not tools.exists():
                tools.touch(exist_ok=False)
                setup = True
            if not offered.exists():
                offered.touch(exist_ok=False)
                if not any((STORE/'formats').glob('*.json')):
                    questions.append({'项目':'文书格式',
                        '问题':'要用你自己的文书格式吗？可提供一份或多份 Word 模板的本机路径。只提取排版，不沿用原文或签章。',
                        '选项':['提供模板','使用内置格式']})
            if can_update and not path.exists():
                with path.open('x', encoding='utf-8') as stream:
                    json.dump({'enabled': False, 'offered': True}, stream)
                questions.append({'项目':'每周检查',
                    '问题':'要开启每周更新检查吗？Windows 会每周到 GitHub 检查一次，发现新版时先问你是否安装。',
                    '选项':['开启','不开启']})
    except (ValueError, FileExistsError):
        return skip
    info = {}
    if setup:
        try:
            from setup_tools import inspect
            info = inspect()
        except (OSError, ImportError, ValueError, subprocess.SubprocessError):
            info = {'说明':'本机检测未完成，请单独运行工具检查。'}
        questions.insert(0,{'项目':'法律检索','问题':'缺少的检索服务用哪个渠道？',
                            '选项':['先用公开资料','北大法宝','元典']})
        missing={k:v['功能'] for k,v in info.get('本机检查',{}).items() if v['缺少']}
        speech=missing.pop('speech',None)
        if missing or speech:
            options=['、'.join(missing.values())] if missing else []
            prompt='需要我补装哪些工具？'
            if speech:
                options.append('以上功能及语音转写' if missing else '语音转写')
                prompt+='语音转写可能需要额外下载数 GB 的模型和运行库。'
            if 'docs' in missing and len(missing)>1:
                options.append('只配文书和证据册')
            questions.insert(0,{'项目':'本机工具','问题':prompt,'选项':options+['暂不安装']})
    return {'询问': True, '问题列表':questions, '首次工具检查':info} if questions else skip


# 任务只在本用户已登录时运行。路径和用户选择通过进程环境传递。
POWERSHELL = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$name = $env:NET_TASK
function Get-LocalSchedule {
    Get-ScheduledTask -TaskPath '\' -ErrorAction Stop | Where-Object { $_.TaskName -eq $name }
}
if ($env:NET_ACTION -eq 'enable') {
    $first = [datetime]::Today.AddHours([int]$env:NET_HOUR)
    if ($first -le [datetime]::Now) { $first = $first.AddDays(1) }
    $action = New-ScheduledTaskAction -Execute $env:NET_PYTHON -Argument $env:NET_ARGS -WorkingDirectory $env:NET_DIR
    $trigger = New-ScheduledTaskTrigger -Daily -DaysInterval ([int]$env:NET_DAYS) -At $first
    $user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
    $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 2) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    $plan = New-ScheduledTask -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Description 'Check GitHub for Net Infringement Skills updates. Ask before installing.'
    Register-ScheduledTask -TaskPath '\' -TaskName $name -InputObject $plan -Force | Out-Null
} elseif ($env:NET_ACTION -eq 'disable') {
    if (Get-LocalSchedule) { Unregister-ScheduledTask -TaskPath '\' -TaskName $name -Confirm:$false }
}
$item = Get-LocalSchedule
if ($item) {
    $time = (Get-ScheduledTaskInfo -TaskName $name -TaskPath '\').NextRunTime
    $next = if ($time) { $time.ToString('yyyy-MM-dd HH:mm') } else { '' }
    [pscustomobject]@{exists=$true; active=[bool]$item.Settings.Enabled; next=$next} | ConvertTo-Json -Compress
} else {
    [pscustomobject]@{exists=$false; active=$false; next=''} | ConvertTo-Json -Compress
}
"""


def schedule(action, days=7, hour=10):
    g.require(sys.platform == 'win32', '定期弹窗仅支持 Windows。其他系统可使用手动检查和安装。')
    runner = Path(sys.executable).with_name('pythonw.exe')
    if not runner.is_file():
        runner = Path(sys.executable)
    script = Path(__file__).resolve()
    args = subprocess.list2cmdline(['-I','-B','-X','utf8',str(script),'poll'])
    env = dict(os.environ, NET_TASK=TASK, NET_ACTION=action, NET_DIR=str(script.parent),
               NET_PYTHON=str(runner), NET_ARGS=args, NET_DAYS=str(days), NET_HOUR=str(hour))
    ps = Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/powershell.exe'
    r = subprocess.run([str(ps), '-NoProfile','-NonInteractive','-Command', POWERSHELL],
                       env=env, capture_output=True, timeout=45)
    g.require(r.returncode == 0, '无法操作 Windows 任务计划程序，请检查当前用户的权限和系统服务。')
    return json.loads(r.stdout.decode('utf-8-sig'))


def configure(action, days=7, hour=10):
    if action == 'disable':
        save(enabled=False)
    if action == 'enable':
        g.require(shutil.which('git'), '请先安装 Git 并确认本用户可以直接调用 git。')
        g.require(1 <= days <= 365 and 0 <= hour <= 23, '间隔应为 1 至 365 天，小时应为 0 至 23。')
        g.require(not STORE.resolve().is_relative_to(g.ROOT), '请将安装目录与更新记录分开。')
        STORE.mkdir(parents=True, exist_ok=True)
    task = schedule(action, days, hour)
    if action == 'enable':
        g.require(task['active'], '未能启用计划任务。')
        save(enabled=True, days=days, hour=hour, generation=os.urandom(8).hex(), skip=None)
    if action == 'disable':
        g.require(not task['exists'], '定期检查已在本地停用，系统任务尚未移除。')
    state = read_state()
    return dict(本地版本=g.manifest((g.ROOT/g.INFO).read_bytes())['version'],
                已启用=bool(state.get('enabled') and task['active']), 任务名称=TASK,
                已注册=task['exists'], 间隔天数=state.get('days'), 下次检查=task['next'],
                上次检查=state.get('last'), 上次结果=state.get('result'), 记录目录=str(STORE))


def checked_path(root, name):
    p = root
    for part in name.split('/'):
        p = p / part
        if p.is_symlink() or (p.exists() and getattr(p.lstat(), 'st_file_attributes', 0)
                              & stat.FILE_ATTRIBUTE_REPARSE_POINT):
            raise ValueError('目录或文件使用链接，请人工核对。')
    g.require(p.resolve().is_relative_to(root) and (not p.exists() or p.is_file()), '目标路径异常。')
    return p


def read_local(name):
    p = checked_path(g.ROOT, name)
    if not p.exists():
        return None
    g.require(p.stat().st_size <= 16_000_000, '本机文件过大，请人工核对。')
    return p.read_bytes()


@contextmanager
def install_lock():
    STORE.mkdir(parents=True, exist_ok=True)
    with (STORE/'install.lock').open('a+b') as f:
        f.seek(0)
        try:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise ValueError('另一项更新正在安装，请稍后再试。') from exc
        yield


def apply_release(folder, version):
    old_info, new_info = read_local(g.INFO), (folder/g.INFO).read_bytes()
    old, new = g.manifest(old_info), g.manifest(new_info)
    before, after = old['files'], new['files']
    g.require(old['repository'] == new['repository'] == g.SOURCE and
              version == new['version'] and g.semver(version) > g.version_order(old['version']),
              '来源或版本发生变化，请重新检查。')
    g.require(ESSENTIAL <= after.keys() and before.get(LICENSE) == after[LICENSE],
              '许可或更新所需文件发生变化，请先人工核对。')
    changes, own, defaults, conflicts = {}, [], {}, []
    for name in sorted(before.keys() | after.keys()):
        prior = read_local(name)
        actual = g.fingerprint(name, prior) if prior is not None else None
        target = None
        if name in after:
            target = checked_path(folder, name).read_bytes()
            g.require(g.fingerprint(name, target) == after[name], '暂存文件与版本清单不符。')
        if actual == after.get(name):
            continue
        if actual != before.get(name):
            if name.endswith('.docx'):
                own.append(name)
                if target is not None and before.get(name) != after.get(name):
                    defaults[name] = target
            elif before.get(name) != after.get(name) or prior is None:
                conflicts.append(name)
            continue
        changes[name] = (prior, target)
    g.require(not conflicts, '以下文件需要人工合并或恢复，未安装新版。\n' + '\n'.join(conflicts))
    changes[g.INFO] = (old_info, new_info)  # 最后写入版本号
    backup = STORE/'backups'/(datetime.now().strftime('%Y%m%d-%H%M%S-%f')+'-'+old['version'])
    backup.mkdir(parents=True, exist_ok=False)
    for name, (prior, _) in changes.items():
        if prior is not None:
            replace_file(backup/'旧版'/name, prior)
    for name, data in defaults.items():
        replace_file(backup/'新版模板'/name, data)
    replace_file(backup/'新增文件.json', json.dumps([n for n,(a,b) in changes.items() if a is None],
                                                ensure_ascii=False).encode())
    done = []
    try:
        for name, (prior, target) in changes.items():
            path = checked_path(g.ROOT, name)
            g.require(read_local(name) == prior, '安装期间本机文件发生变化。')
            if target is None:
                path.unlink()
            else:
                replace_file(path, target)
            done.append(name)
        for name, (_, target) in changes.items():
            g.require(read_local(name) == target, '安装后核对未通过。')
    except Exception as exc:
        pending = []
        for name in reversed(done):
            prior, target = changes[name]
            try:
                path = checked_path(g.ROOT, name)
                g.require(read_local(name) == target, '文件在安装中被其他程序更改。')
                if prior is None:
                    path.unlink()
                else:
                    replace_file(path, prior)
                g.require(read_local(name) == prior, '未恢复。')
            except Exception:
                pending.append(name)
        if pending:
            raise ValueError('恢复未完成，请检查备份 '+str(backup)+'\n'+'\n'.join(pending)) from exc
        raise ValueError('安装中断，本次已写入的改动已撤回。请关闭占用文件后重试。') from exc
    return dict(已安装=version, 保留本地模板=own, 新版模板另存=list(defaults), 备份=str(backup))


def install(version, expect, generation=None):
    g.semver(version)
    g.require(re.fullmatch(g.HEX, expect), '需要刚核对的完整提交号。')
    g.require(not STORE.resolve().is_relative_to(g.ROOT), '安装目录与备份目录必须分开。')
    with install_lock(), tempfile.TemporaryDirectory(prefix='net-install-') as temp:
        folder = Path(temp)/'skills'
        info = g.check(SimpleNamespace(url=g.SOURCE+'/releases/tag/'+version, expect=expect, stage=folder))
        g.require(info.get('已暂存') and info['提交'] == expect, '发布内容已改变，请重新确认。')
        if generation:
            state = read_state()
            g.require(state.get('enabled') and state.get('generation') == generation, '定期检查设置已更改，已取消安装。')
        return apply_release(folder, version)


def details(item):
    names = item['变更'] + item['新增'] + item['移除']
    areas = '、'.join(text for key,text in NAMES.items() if any(n.startswith(key+'/') for n in names))
    ver = item['远端']
    log = re.split(r'(?m)^##\s+', item['远端更新记录'].replace('\r',''))
    notes = next((v.partition('\n')[2].strip() for v in log if v.split('\n',1)[0].strip() == ver), '')
    notes = re.sub(r'[\x00-\x1f\u202a-\u202e\u2066-\u2069]+', ' ', notes)
    if len(notes) > 220:
        notes = notes[:219]+'…'
    own = sum(n.endswith('.docx') for n in item['需保留的本地改动'])
    headline = f"涉及{areas}。" if areas else '版本号更新。'
    counts = f"修改 {len(item['变更'])} 个文件，新增 {len(item['新增'])} 个，移除 {len(item['移除'])} 个。"
    local = f'检测到 {own} 份有本地改动的 Word 模板，将保留原状。' if own else '更新前会备份被替换的文件。'
    return '\n\n'.join(filter(None, [headline+counts, '发布说明\n'+notes if notes else '',
                    local+' 如本地脚本或说明与新版冲突，将停止安装。',
                    '来源  SimbaCD / -AI-Skills-for-Online-Infringement-Cases\n提交  '+item['提交'][:12]]))


def message(text, flags=0):
    import ctypes
    return ctypes.windll.user32.MessageBoxW(None, text, TITLE, flags | 0x10000)


def ask(item):
    header = f"{item['本地']}  →  {item['远端']}"
    body = details(item)
    try:
        import tkinter as tk
        from tkinter import ttk
        root = tk.Tk()
    except (ImportError, RuntimeError):
        return native_choice(header, body)
    except Exception:
        return native_choice(header, body)
    choice = ['later']
    def finish(value):
        choice[0] = value
        root.destroy()
    root.title(TITLE)
    root.resizable(False, False)
    frame = ttk.Frame(root, padding=22)
    frame.pack(fill='both')
    ttk.Label(frame, text='发现新版本    '+header, font=('Microsoft YaHei UI', 13, 'bold')).pack(anchor='w')
    ttk.Label(frame, text=body, wraplength=480, justify='left').pack(anchor='w', pady=18)
    buttons = ttk.Frame(frame)
    buttons.pack(fill='x')
    for label, key, side in [('跳过此版','skip','left'),('立即更新','install','right'),('下次再问','later','right')]:
        ttk.Button(buttons, text=label, command=lambda k=key:finish(k)).pack(side=side, padx=4)
    root.protocol('WM_DELETE_WINDOW', lambda:finish('later'))
    root.bind('<Escape>', lambda event:finish('later'))
    root.after(60*60*1000, lambda:finish('later'))
    root.update_idletasks()
    root.geometry('+%d+%d' % (max(0,(root.winfo_screenwidth()-root.winfo_width())//2),
                              max(0,(root.winfo_screenheight()-root.winfo_height())//2)))
    root.attributes('-topmost', True)
    root.after(900, lambda:root.attributes('-topmost', False))
    root.mainloop()
    return choice[0]


def native_choice(header, body):
    answer = message(header+'\n\n'+body+'\n\n现在更新吗？\n是  立即更新\n否  跳过此版\n取消或关闭  下次再问', 3|0x200|0x20)
    return {6:'install', 7:'skip'}.get(answer, 'later')


def error_text(exc):
    if type(exc) is ValueError:
        return str(exc)[:600]
    if isinstance(exc, (OSError, subprocess.TimeoutExpired)):
        return '操作未完成，请检查网络、Git 和文件权限。'
    return '无法完成检查或安装，请核对本地文件、版本清单和发布记录。'


def poll():
    settings = read_state()
    if not settings.get('enabled') or not settings.get('generation'):
        return '未启用'
    approved = False
    try:
        item = g.check(SimpleNamespace(url=None, stage=None, expect=None, newer_only=True))
        if item['状态'] != '有新版':
            result = item['状态']
        else:
            ver, commit = item['远端'], item['提交']
            token = ver+'@'+commit
            state = read_state()
            if not state.get('enabled') or settings['generation'] != state.get('generation'):
                return '已取消'
            if state.get('skip') == token:
                result = '已跳过 '+ver
            elif LICENSE in item['变更'] or any(n in ESSENTIAL for n in item['移除']):
                result = ver+' 的许可或更新文件发生变化，请先人工核对。'
                message(result, 0x30)
            else:
                decision = ask(item)
                if decision == 'install':
                    approved = True
                    answer = install(ver, commit, settings['generation'])
                    result = '已更新至 '+ver
                    extra = f"保留本地模板 {len(answer['保留本地模板'])} 份。"
                    if answer['新版模板另存']:
                        extra += '新版模板已另存至备份目录中的“新版模板”。'
                    message(result+'。请重新打开对话。\n'+extra+'\n备份目录\n'+answer['备份'], 0x40)
                elif decision == 'skip':
                    save(skip=token)
                    result = '已跳过 '+ver
                else:
                    result = '下次再问 '+ver
    except Exception as exc:
        result = error_text(exc)
        if approved:
            message(result, 0x30)
        save(last=now(), result=result)
        raise
    save(last=now(), result=result)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='action', required=True)
    sub.add_parser('first-use', help='首次使用时询问文书格式和适用的更新设置')
    enable = sub.add_parser('enable', help='为本用户开启或调整 Windows 定期检查')
    enable.add_argument('--days', type=int, default=7, help='间隔天数，默认 7')
    enable.add_argument('--hour', type=int, default=10, help='首次检查的本地整点，默认 10')
    sub.add_parser('disable', help='关闭定期检查并移除本套件的计划任务')
    sub.add_parser('status', help='查看计划和检查结果，不访问网络')
    sub.add_parser('poll', help='仅在已开启定期检查时执行一次检查并询问')
    manual = sub.add_parser('install', help='安装用户已确认的具体正式版本')
    manual.add_argument('--version', required=True)
    manual.add_argument('--expect', required=True)
    a = parser.parse_args()
    try:
        if a.action == 'first-use':
            answer = first_use()
        elif a.action == 'poll':
            answer = poll()
        elif a.action == 'install':
            answer = install(a.version, a.expect)
        elif a.action == 'enable':
            answer = configure(a.action, a.days, a.hour)
        else:
            answer = configure(a.action)
        if sys.stdout:
            print(json.dumps(answer, ensure_ascii=False, indent=2))
    except Exception as exc:
        if sys.stderr:
            print(error_text(exc), file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
