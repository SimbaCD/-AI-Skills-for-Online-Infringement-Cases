"""只读检查套件的 GitHub 版本，按需把核对过的版本写到一个新目录。"""
import argparse
import hashlib
import io
import json
import os
from pathlib import Path, PurePosixPath
import re
import subprocess
import tempfile
from urllib.request import Request, urlopen
from urllib.error import HTTPError, URLError

ROOT = Path(__file__).resolve().parents[2]
INFO = 'net-intake/references/版本.json'
NAMES = {'net-intake', 'net-assess', 'net-notice', 'net-procedure', 'net-identity', 'net-pleadings'}
SOURCE = 'https://github.com/SimbaCD/-AI-Skills-for-Online-Infringement-Cases'
TAG = r'v(0|[1-9]\d{0,5})\.(0|[1-9]\d{0,5})\.(0|[1-9]\d{0,5})'
HEX = r'[0-9a-f]{40}'
TEXT = {'.md', '.py', '.json', '.txt'}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def parse_url(value):
    m = re.fullmatch(r'https://github\.com/([A-Za-z0-9][A-Za-z0-9-]{0,38})/'
                     r'([A-Za-z0-9_-][A-Za-z0-9_.-]{0,99}?)(?:\.git)?'
                     r'(?:/releases(?:/latest|/tag/(' + TAG + r'))?)?/?', value)
    require(m and '..' not in m[2], '请使用 GitHub 仓库主页或 v主.次.修订 版本的发布链接。不要附带凭据或查询参数。')
    return 'https://github.com/' + m[1] + '/' + m[2], m[3]


def semver(tag):
    match = re.fullmatch(TAG, tag)
    require(match, '无法识别版本号。')
    return tuple(map(int, match.groups()))


def version_order(value):
    return (-1, -1, -1) if value == '未发布' else semver(value)


def fingerprint(name, data):
    if PurePosixPath(name).suffix in TEXT:
        data = data.replace(b'\r\n', b'\n')
    return hashlib.sha256(data).hexdigest()


def manifest(raw):
    data = json.loads(raw.decode('utf-8-sig'))
    version_order(data['version'])
    files = data['files']
    require(isinstance(files, dict) and len(files) <= 200, '清单格式不符。')
    require(all(n+'/SKILL.md' in files for n in NAMES), '缺少六个 Skill 的入口。')
    for name, sha in files.items():
        parts = name.split('/')
        require(name.casefold() != INFO.casefold() and parts[0] in NAMES and (
            parts[1:] == ['SKILL.md'] or
            (len(parts) == 3 and parts[1] in ('scripts','assets','references') and
             re.fullmatch(r'[\w一-龥（）-]+\.(md|py|docx|json)', parts[2]) and
             parts[2].split('.')[0].upper() not in {'NUL','CON','PRN','AUX',*('COM'+str(i) for i in range(10)),*('LPT'+str(i) for i in range(10))})
        ) and re.fullmatch('[a-f0-9]{64}',sha), '清单文件名或指纹无效。')
    require(len({k.casefold() for k in files}) == len(files), '存在同名文件。')
    return data


def git(root,*args,request=None):
    env = {k:v for k,v in os.environ.items() if not k.startswith('GIT_')}
    env.update(GIT_TERMINAL_PROMPT='0',GIT_ALLOW_PROTOCOL='https',GCM_INTERACTIVE='never')
    proc = subprocess.run(['git','-c','core.hooksPath='+str(root/'empty-hooks'),
                           '-c','http.followRedirects=false','-c','protocol.file.allow=never',*args],
                          cwd=root,capture_output=True,input=request or b'',timeout=55,env=env,
                          creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
    require(proc.returncode == 0, 'Git 未能读取版本。请核对仓库地址、网络、标签及私有仓库的本机访问权限。')
    return proc.stdout


def published(tag=None):
    if tag:
        semver(tag)
    endpoint = 'https://api.github.com/repos/' + SOURCE.removeprefix('https://github.com/') + '/releases/'
    url = endpoint + ('tags/' + tag if tag else 'latest')
    req = Request(url, headers={'User-Agent':'NetInfringementSkills', 'Accept':'application/vnd.github+json'})
    try:
        with urlopen(req, timeout=20) as response:
            require(response.geturl() == url, '发布查询地址发生变化，请核对仓库。')
            record = json.loads(response.read(2_000_000))
    except HTTPError as exc:
        raise ValueError(f'无法查询正式发布页（HTTP {exc.code}），未更新。') from exc
    except (URLError, TimeoutError, json.JSONDecodeError) as exc:
        raise ValueError('无法读取 GitHub 正式发布记录，未更新。') from exc
    selected = record['tag_name']
    semver(selected)
    require(record['draft'] is False and record['prerelease'] is False and record.get('published_at')
            and (not tag or tag == selected), '仅接受已发布且版本匹配的正式版本。')
    return selected


def read_remote(url, tag, root, newer_than=None):
    selected = published(tag)
    if newer_than and semver(selected) <= version_order(newer_than):
        return selected, None
    git(root, 'init','--bare','--quiet','--template=')
    key = 'refs/tags/'+selected
    refs = git(root, 'ls-remote', url, key, key+'^{}').decode().splitlines()
    refmap = {ref:sha for sha,ref in (s.split('\t') for s in refs if '\t' in s)}
    require(refmap, '已连接仓库，尚未找到首个提交或版本标签。')
    require(key in refmap, '没有指定的版本。')
    target = refmap.get(key+'^{}',refmap[key])
    require(re.fullmatch(HEX,target),'提交编号格式异常。')
    git(root,'fetch','--quiet','--depth=1','--no-tags','--no-recurse-submodules',url,key)
    commit = git(root,'rev-parse','FETCH_HEAD^{commit}').decode().strip()
    require(target == commit,'检查时远端发生变化，请重新核对。')
    return selected,commit


def blob(root,commit,name):
    spec = commit+':'+name
    require(int(git(root,'cat-file','-s',spec))<=4_000_000, '远端文件过大。')
    return git(root,'cat-file','blob',spec)


def local_changes(old,new):
    changes=[]
    for path in sorted(old.keys() | new.keys()):
        f=ROOT/path
        require(f.resolve().is_relative_to(ROOT) and not f.is_symlink(), '发现指向其他位置的路径，请人工核对。')
        if f.exists() and (not f.is_file() or f.stat().st_size>10_000_000):
            changes.append(path)
        else:
            val=fingerprint(path,f.read_bytes()) if f.exists() else None
            if val!=old.get(path) and val!=new.get(path):changes.append(path)
    return changes


def stage(root,commit,info,destination):
    data=manifest(info)
    require(not destination.exists() and not destination.is_symlink(),'请指定新的暂存目录。')
    require(not destination.resolve().is_relative_to(ROOT),'暂存目录须位于已安装的技能目录之外。')
    parts={INFO:info}
    # Inspect sizes and modes before reading tracked blobs. No checkout or remote code execution.
    entries={}
    for record in git(root,'ls-tree','-rlz',commit,'--','skills/').split(b'\0'):
        if not record:continue
        header,path=record.split(b'\t',1)
        mode,kind,oid,size=header.split()
        name=path.decode('utf-8').removeprefix('skills/')
        if name not in data['files']:continue
        require(mode in (b'100644',b'100755') and kind==b'blob' and int(size)<=4_000_000,'更新文件类型或大小异常。')
        entries[name]=(oid,int(size))
    require(entries.keys()==data['files'].keys(),'仓库缺少清单文件。')
    require(sum(size for oid,size in entries.values())<32_000_000,'更新包超出预期大小。')
    batch=b''.join(oid+b'\n' for oid,size in entries.values())
    output=io.BytesIO(git(root,'cat-file','--batch',request=batch))
    for name,(oid,size) in entries.items():
        require(output.readline().split()==[oid,b'blob',str(size).encode()],'Git 文件信息不符。')
        raw=output.read(size)
        require(output.read(1)==b'\n' and fingerprint(name,raw)==data['files'][name],'远端内容与清单不符，未写入更新。')
        parts[name]=raw
    destination.mkdir()
    for name,raw in parts.items():
        f=destination/name
        f.parent.mkdir(parents=True,exist_ok=True)
        with f.open('xb') as stream:stream.write(raw)


def platform_note(local, remote=None):
    key = 'net-notice/references/平台入口与官方模板.md'
    note = '本地平台指引的整理时间未核实。'
    try:
        path = ROOT/key
        if path.resolve().is_relative_to(ROOT) and not path.is_symlink():
            with path.open(encoding='utf-8-sig') as f:
                date = re.search(r'据\s*(20[0-9]{2})\s*年\s*(1[0-2]|[1-9])\s*月整理', f.read(220))
            if date:
                note = f'本地平台指引整理于 {date[1]} 年 {date[2]} 月。'
    except (OSError,UnicodeError,RuntimeError):
        pass
    if remote and local['files'].get(key) != remote['files'].get(key):
        note += '所查版本的指引文件有差异。'
    return note+'办理投诉时再核对相应平台的入口和表单。'


def check(args):
    local=manifest((ROOT/INFO).read_bytes())
    url,tag=parse_url(args.url or SOURCE)
    require(url.lower()==SOURCE.lower(),'与发布仓库不一致，未访问该地址。')
    require(local.get('repository')==SOURCE,'本机版本清单中的仓库地址不符。')
    with tempfile.TemporaryDirectory(prefix='net-skills-') as temp:
        folder=Path(temp)
        base=local['version'] if getattr(args,'newer_only',False) else None
        release,commit=read_remote(url,tag,folder,base)
        if not commit:
            return dict(状态='没有更高的正式版本',本地=base,远端=release,平台资料=platform_note(local))
        info=blob(folder,commit,'skills/'+INFO)
        remote=manifest(info)
        require(remote.get('repository')==SOURCE,'版本清单与仓库地址不符。')
        require(remote['version']==release,'标签与套件版本不一致。')
        old,new=local['files'],remote['files']
        edits=sorted(k for k in old.keys() & new.keys() if old[k]!=new[k])
        changes=local_changes(old,new)
        state=('有新版' if semver(release)>version_order(local['version']) else
               '版本较旧' if release!=local['version'] else '同版本内容不同，请人工核对' if old!=new else '版本相同')
        result=dict(仓库=url,本地=local['version'],远端=remote['version'],状态=state,提交=commit,
                    平台资料=platform_note(local,remote),
                    变更=edits,新增=sorted(new.keys()-old.keys()),移除=sorted(old.keys()-new.keys()),
                    需保留的本地改动=changes,远端更新记录=blob(folder,commit,'CHANGELOG.md').decode('utf-8-sig')[:4500])
        if args.stage:
            require(state=='有新版' and args.expect==commit,'仅可暂存已核对提交号的更高正式版本。')
            stage(folder,commit,info,args.stage)
            result['已暂存']=True
        return result


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('url',nargs='?')
    cli.add_argument('--stage',type=Path,help='核对后存至新的临时目录，不写入安装目录')
    cli.add_argument('--expect',help='暂存时必须指定刚才核对的完整提交号')
    try:
        print(json.dumps(check(cli.parse_args()),ensure_ascii=False,indent=2))
    except (OSError,subprocess.TimeoutExpired):
        cli.exit(1,'请检查 Git、网络及文件访问权限，未覆盖现有版本。\n')
    except (ValueError,KeyError,TypeError,AttributeError) as exc:
        cli.exit(1,('更新检查未完成：'+str(exc)[:150] if type(exc) is ValueError else '版本信息格式异常。')+'\n')
