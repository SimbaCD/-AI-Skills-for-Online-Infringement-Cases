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
    # 未发布工作稿不占用任何正式版本号，首个正式标签可作为更新来源。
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


def read_remote(url, tag, root, newer_than=None):
    git(root, 'init','--bare','--quiet','--template=')
    refs = git(root, 'ls-remote',url,'HEAD','refs/tags/v*').decode().splitlines()
    refmap = {ref:sha for sha,ref in (s.split('\t') for s in refs if '\t' in s)}
    tags = [ref[10:] for ref in refmap if ref.startswith('refs/tags/') and re.fullmatch(TAG,ref[10:])]
    selected = tag or max(tags,key=semver,default=None)
    if newer_than and (not selected or semver(selected) <= version_order(newer_than)):
        return selected, None
    key = 'refs/tags/'+selected if selected else 'HEAD'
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
            return dict(状态='没有更高的正式版本' if release else '尚无正式标签',本地=base)
        info=blob(folder,commit,'skills/'+INFO)
        remote=manifest(info)
        require(remote.get('repository')==SOURCE,'版本清单与仓库地址不符。')
        require(not release or remote['version']==release,'标签与套件版本不一致。')
        old,new=local['files'],remote['files']
        edits=sorted(k for k in old.keys() & new.keys() if old[k]!=new[k])
        changes=local_changes(old,new)
        state='未发布，仅预览' if not release else ('有新版' if semver(release)>version_order(local['version']) else
               '版本较旧' if release!=local['version'] else '同版本内容不同，请人工核对' if old!=new else '版本相同')
        result=dict(仓库=url,本地=local['version'],远端=remote['version'],状态=state,提交=commit,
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
