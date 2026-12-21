"""只读生成 GitHub 反馈草稿。只输出预先列出的技术字段，不接收日志或案件路径。"""
import argparse
from hashlib import sha256
from importlib import metadata
import json
from pathlib import Path
import re
import shutil
import sys

ROOT = Path(__file__).resolve().parents[2]
SKILLS = ('net-intake','net-assess','net-identity','net-notice','net-procedure','net-pleadings')
PACKAGES = {
    '安装':(), '更新':(), '法律检索':(), '链接读取':(), '其他':(),
    'Word制件':('python-docx','lxml'), '个人模板':('python-docx','lxml'),
    '个人偏好':(), '证据册':('pypdf','reportlab','Pillow','lxml'),
    'PDF取读':('pypdfium2','Pillow','rapidocr','onnxruntime'),
    '图片识别':('Pillow','rapidocr','onnxruntime'), '视频抽帧':('Pillow',),
    '语音转写':('openai-whisper','torch'), '时间线':(),
}
ERRORS = ('无法启动','缺少依赖','试用失败','结果不完整','结果有误','版本不符',
          '权限不足','网络异常','执行中断','无法保存','原因未明')


def status():
    version, code = '未知','未核实'
    try:
        meta = json.loads((ROOT/'net-intake/references/版本.json').read_text('utf-8-sig'))
        if re.fullmatch(r'v[0-9]{1,6}\.[0-9]{1,6}\.[0-9]{1,6}',meta['version']):
            version = meta['version']
        files = meta['files']
        valid = [k for k in files if k.partition('/')[0] in SKILLS and
                 re.fullmatch(r'net-[a-z]+/(?:SKILL\.md|scripts/[a-z_]+\.py)',k)]
        if not all(k+'/SKILL.md' in valid for k in SKILLS):
            return version, '清单缺少入口'
        missing = changed = 0
        for name in valid:
            path = ROOT/name
            if not path.resolve().is_relative_to(ROOT) or not path.is_file() or path.stat().st_size>2_000_000:
                missing += 1
            elif sha256(path.read_bytes().replace(b'\r\n',b'\n')).hexdigest()!=files[name]:
                changed += 1
        code = f'核对 {len(valid)} 项，缺失或不可读 {missing} 项，内容有差异 {changed} 项'
    except (OSError,ValueError,KeyError,TypeError,AttributeError,RuntimeError):
        pass
    return version,code


def package_version(name):
    try:
        v = metadata.version(name)
        return v if re.fullmatch(r'[0-9]{1,5}(?:\.[0-9]{1,5}){0,3}',v) else '已安装，版本略'
    except metadata.PackageNotFoundError:
        return '当前解释器未发现'
    except (ValueError,TypeError,OSError,KeyError):
        return '未核实'


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('area', choices=PACKAGES)
    cli.add_argument('symptom',choices=ERRORS,nargs='?',default='原因未明')
    args = cli.parse_args()
    version, code = status()
    system = {'win32':'Windows','darwin':'macOS','linux':'Linux'}.get(sys.platform,'其他')
    py = '.'.join(map(str,sys.version_info[:3]))
    print(f'[故障反馈] {args.area} · {args.symptom}\n')
    print(f'- 套件 {version}，{system}，Python {py}')
    print('- 本地入口和脚本与安装清单比对结果为'+code+'。')
    packages = PACKAGES[args.area]
    if packages:
        print('- 本次解释器中的依赖为'+'、'.join(k+' '+package_version(k) for k in packages)+'。')
    commands = {'安装':['git','ffmpeg','ffprobe'],'更新':['git'],
                '视频抽帧':['ffmpeg','ffprobe'],'语音转写':['ffmpeg']}
    for name in commands.get(args.area,[]):
        print('- '+name+(' 已找到' if shutil.which(name) else ' 未在当前环境找到'))
    print('- 以上只反映本机检查结果，未复现故障。')


if __name__=='__main__':
    main()
