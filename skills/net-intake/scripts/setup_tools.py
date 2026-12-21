"""按需检查、安装和试用本地工具。只在明确选择安装后下载软件或模型。"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import venv

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from update_manager import STORE, install_lock

ENV = STORE / 'python'
PY = ENV / ('Scripts/python.exe' if os.name == 'nt' else 'bin/python')
BASE = Path(os.environ.get('XDG_CACHE_HOME') or Path.home()/'.cache')/'whisper/base.pt'
MODEL = STORE/'models/base.pt'
MODEL_SHA = 'ed3a0b6b1c0edf879ad9b11b1af5a0e6ab5db9205f891f668f8b0e6c6326e34e'
# 六个目录单独安装时，仓库根目录的 requirements.txt 不一定存在。
CORE = ('python-docx>=1.2,<2','lxml>=5,<7','Pillow>=11,<14','pypdf>=6.10,<7',
        'reportlab>=4.3,<5','pypdfium2>=4.30,<6')
PACKAGES = {'docs':CORE, 'video':('Pillow>=11,<14',),
            'ocr':('rapidocr>=3,<4','onnxruntime>=1.18,<2','Pillow>=11,<14','pypdfium2>=4.30,<6'),
            'speech':('openai-whisper>=20250625','torch>=2.6')}
LABEL = {'docs':'文书和证据册','video':'视频抽帧','ocr':'截图和扫描件识别','speech':'语音转写'}
# 只查看安装包元数据。发现不等于试用成功。
INVENTORY = """
import importlib.metadata as md,json,sys,re
def fits(spec):
    name,low,high=re.fullmatch(r'([\\w-]+)>=(\\d+(?:\\.\\d+)*)(?:,<(\\d+))?',spec).groups()
    try:
        v=md.version(name)
    except md.PackageNotFoundError:
        return False
    digits=lambda s: tuple(int(x) for x in re.match(r'[0-9.]+',s)[0].strip('.').split('.'))
    return digits(v)>=digits(low) and (not high or digits(v)[0]<int(high))
print(json.dumps({k:[s for s in arr if not fits(s)] for k,arr in json.loads(sys.argv[1]).items()}))
"""
DOC_TEST = """
import io,docx,lxml,pypdf,pypdfium2 as pdfium
from PIL import Image
from reportlab.pdfgen.canvas import Canvas
buf=io.BytesIO()
d=docx.Document()
d.add_paragraph('test')
d.save(buf)
assert docx.Document(buf).paragraphs[0].text=='test'
buf=io.BytesIO()
c=Canvas(buf)
c.drawString(30,600,'test')
c.save()
assert len(pypdf.PdfReader(buf).pages)==1
pdf=pdfium.PdfDocument(buf.getvalue())
assert len(pdf)==1
pdf.close()
"""
OCR_TEST = """
from rapidocr import RapidOCR
from PIL import Image, ImageDraw, ImageFont
import numpy as np
im=Image.new('RGB',(650,125),'white')
ImageDraw.Draw(im).text((32,18),'TEST 12345',fill='black',font=ImageFont.load_default(size=65))
r=RapidOCR()(np.array(im))
assert '12345' in ''.join(r.txts or []).replace(' ','')
"""
SPEECH_TEST = """
import sys,whisper,torch,numpy as np
torch.set_num_threads(min(4,torch.get_num_threads()))
m=whisper.load_model(sys.argv[1],device='cpu')
with torch.no_grad():
    out=m.encoder(torch.zeros(1,m.dims.n_mels,3000))
assert out.shape[1]==m.dims.n_audio_ctx
"""


def execute(args, seconds=45, cwd=None):
    # 不把包源账号、代理、外部程序的错误正文写入报告。
    return subprocess.run(list(map(str,args)), cwd=cwd, stdin=subprocess.DEVNULL,
                          capture_output=True, timeout=seconds, check=True).stdout


def inventory():
    options = []
    for exe in dict.fromkeys([PY, Path(sys.executable)]):
        if not exe.is_file():
            continue
        try:
            missing=json.loads(execute([exe,'-I','-B','-X','utf8','-c',INVENTORY,json.dumps(PACKAGES)]))
            options.append((exe,missing))
        except (OSError, subprocess.SubprocessError, ValueError):
            continue
    if not options:
        raise ValueError('无法识别 Python 环境。')
    return {k:min(options,key=lambda row:len(row[1][k])) for k in PACKAGES}


def model():
    for path in (MODEL,BASE):
        if path.is_file() and path.stat().st_size==145262807:
            with path.open('rb') as f:
                if hashlib.file_digest(f,'sha256').hexdigest()==MODEL_SHA:
                    return path
    return None


def inspect():
    choices=inventory()
    tools = {}
    for name in ('ffmpeg','ffprobe','git'):
        try:
            execute([name,'--version' if name=='git' else '-version'], seconds=10)
            tools[name] = True
        except (OSError, subprocess.SubprocessError):
            tools[name] = False
    data={}
    for k,(exe,missing) in choices.items():
        needs=missing[k].copy()
        if k in ('video','speech') and not tools['ffmpeg']:
            needs.append('FFmpeg')
        if k=='video' and not tools['ffprobe']:
            needs.append('FFprobe')
        data[k]={'功能':LABEL[k],'缺少':needs,'解释器':str(exe)}
        if k=='speech':
            location=model()
            if location:
                data[k]['模型']=str(location)
            else:
                needs.append('Whisper base 多语模型')
    return {'本机检查':data,'命令':tools,'说明':'尚未试运行。法规、案例和网页访问由当前助手检查。'}


def install(groups, download_model=False, repair=False):
    with install_lock():
        chosen=inventory()
        required=list(dict.fromkeys(pkg for k in groups if repair or chosen[k][1][k]
                                    for pkg in PACKAGES[k]))
        if required:
            if not PY.exists():
                if ENV.exists() and not (ENV/'pyvenv.cfg').is_file():
                    raise ValueError('独立环境目录已被占用，未覆盖。')
                venv.EnvBuilder(with_pip=True).create(str(ENV))
            # 不用系统 pip，也不通过用户配置的目标目录安装。
            check=execute([PY,'-I','-B','-c','import sys; print(sys.prefix!=sys.base_prefix)'])
            if check.strip()!=b'True':
                raise ValueError('无法确认独立环境，停止安装。')
            env={k:v for k,v in os.environ.items() if k.upper() not in
                 ('PIP_TARGET','PIP_PREFIX','PIP_ROOT','PIP_USER','PYTHONHOME','PYTHONPATH')}
            cmd=[str(PY),'-I','-B','-m','pip','--require-virtualenv','--disable-pip-version-check',
                 'install','--no-input','--no-user',*required]
            subprocess.run(cmd,env=env,check=True,capture_output=True,timeout=1800)
        if 'speech' in groups and download_model and not model():
            exe,missing=inventory()['speech']
            if missing['speech']:
                raise ValueError('语音依赖未就绪，跳过下载。')
            MODEL.parent.mkdir(parents=True,exist_ok=True)
            with tempfile.TemporaryDirectory(dir=MODEL.parent) as tmp:
                execute([exe,'-I','-B','-c',
                         'import whisper,sys; whisper.load_model("base",device="cpu",download_root=sys.argv[1])',tmp],1200)
                sample=Path(tmp)/'base.pt'
                with sample.open('rb') as f:
                    if hashlib.file_digest(f,'sha256').hexdigest()!=MODEL_SHA:
                        raise ValueError('模型校验失败。')
                if MODEL.exists():
                    raise ValueError('本机已有不同的模型，不覆盖。')
                sample.replace(MODEL)


def verify(groups):
    result=inspect()
    result['说明']='只验证所选功能。法规、案例和网页访问由当前助手检查。未试用代表尚未核实。'
    for group in groups:
        row=result['本机检查'][group]
        if row['缺少']:
            row['试用']='缺少依赖'
            continue
        cmd=[row['解释器'],'-I','-B','-X','utf8']
        try:
            with tempfile.TemporaryDirectory() as temp:
                if group=='video':
                    f=Path(temp)/'sample.mp4'
                    execute(['ffmpeg','-nostdin','-loglevel','error','-f','lavfi','-i',
                             'color=c=blue:s=320x240:d=1','-c:v','mpeg4',f],cwd=temp)
                    preview = Path(temp)/'overview'
                    review = Path(temp)/'review'
                    execute(cmd+[HERE/'read_video.py',f,'--overview','--out',preview],cwd=temp)
                    execute(cmd+[HERE/'read_video.py',f,'--review','0','0.2','--out',review],cwd=temp)
                    index = json.loads((review/'review.json').read_text(encoding='utf-8'))
                    if not (preview/'overview.jpg').is_file() or not index['frames']:
                        raise ValueError('缺少视频总览或复核画面')
                elif group=='speech':
                    execute(['ffmpeg','-version'],cwd=temp)
                    row['模型']=str(model())
                    execute(cmd+['-c',SPEECH_TEST,row['模型']],180,temp)
                else:
                    execute(cmd+['-c',DOC_TEST if group=='docs' else OCR_TEST],180,temp)
                row['试用']='通过' if group!='speech' else '本地模型加载和推理通过，未测试实际录音'
        except (OSError,subprocess.SubprocessError,ValueError,KeyError) as exc:
            row['试用']='未通过'
            row['原因']=type(exc).__name__
    return result


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    sub=parser.add_subparsers(dest='action',required=True)
    sub.add_parser('inspect')
    for name in ['install','verify']:
        op=sub.add_parser(name)
        op.add_argument('groups',nargs='+',choices=PACKAGES.keys())
        if name=='install':
            op.add_argument('--download-model',action='store_true')
            op.add_argument('--repair',action='store_true',help='在套件独立环境重建缺少或不可用的功能')
    args=parser.parse_args()
    try:
        if args.action=='install':
            install(args.groups,args.download_model,args.repair)
        report=inspect() if args.action=='inspect' else verify(args.groups)
        print(json.dumps(report,ensure_ascii=False,indent=2))
        if any(row.get('试用') in ('未通过','缺少依赖') for row in report['本机检查'].values()):
            return 1
    except (OSError,ValueError,subprocess.SubprocessError,ImportError) as error:
        if isinstance(error,subprocess.CalledProcessError):
            lines=error.stderr.decode('utf8','replace') if error.stderr else ''
            fault=next((x for x in ('No matching distribution','No space left','Permission denied',
                    'SSL','Connection','timed out','No module named pip','ResolutionImpossible') if x in lines),'安装或测试失败')
            print(fault,file=sys.stderr)
        else:
            print('工具配置未完成。请检查 Python 版本、独立环境、网络及磁盘权限。',file=sys.stderr)
        return 1
    return 0


if __name__=='__main__':
    raise SystemExit(main())
