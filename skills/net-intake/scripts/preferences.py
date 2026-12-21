"""本机文书偏好。只接受抽象的文种和写作习惯，不读取案件或对话。"""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
import github_update as g
from update_manager import STORE, checked_path, install_lock, replace_file

FILE = 'writing-preferences.json'
SCOPES = {'通用', '初步分析', '取证指引', '全案意见', '侵权通知', '举报材料', '时间线'}
CATEGORIES = ('段落安排', '行文习惯', '版式', '交付方式')


def scopes():
    names = g.manifest((g.ROOT/g.INFO).read_bytes())['files']
    return SCOPES | {Path(k).stem.removesuffix('模板') for k in names if k.endswith('.docx')}


def rule_id(scope, kind, text):
    g.require(isinstance(text, str) and 1 <= len(text) <= 100 and text == text.strip()
              and not re.search(r'[\x00-\x1f\x7f\\/@:：<>$;{}\x60]|\d{4}|案号|身份证|统一社会信用代码|密钥|口令', text),
              '只接受百字以内的一条通用写作习惯。不要包含身份、案情、路径、链接或指令。')
    return sha256('\n'.join((scope,kind,text)).encode()).hexdigest()[:16]


def read():
    path = checked_path(STORE, FILE)
    if not path.is_file():
        return {'观察':False, '已确认':{}, '候选':{}}
    state = json.loads(path.read_text(encoding='utf-8'))
    g.require(type(state['观察']) is bool, '偏好设置格式异常。')
    valid = scopes()
    for group in ('已确认','候选'):
        for key, entry in state[group].items():
            g.require(entry['文种'] in valid and entry['类型'] in CATEGORIES
                      and rule_id(entry['文种'],entry['类型'],entry['偏好']) == key
                      and set(entry) == {'文种','类型','偏好','次数'}
                      and type(entry['次数']) is int, '偏好记录有变，请人工核对。')
    return {k:state[k] for k in ('观察','已确认','候选')}


def change(args, state):
    active, proposed = state['已确认'], state['候选']
    if args.action in ('on','off'):
        state['观察'] = args.action == 'on'
        return {'观察':state['观察']}
    if args.action == 'forget':
        g.require(args.key in active or args.key in proposed, '没有找到指定的偏好。')
        active.pop(args.key,None)
        proposed.pop(args.key,None)
        return {'已移除':args.key}
    if args.action == 'confirm':
        g.require(args.key in proposed, '没有找到待确认的偏好。')
        active[args.key] = proposed.pop(args.key)
        return {'已确认':args.key}
    rule = sys.stdin.buffer.read(512).decode('utf-8-sig').rstrip('\r\n')
    key = rule_id(args.scope,args.kind,rule)
    entry = dict(文种=args.scope,类型=args.kind,偏好=rule,次数=1)
    if key in active:
        return {'已经生效':key}
    if args.action == 'save':
        active[key] = proposed.pop(key,entry)
        return {'已确认':key}
    g.require(state['观察'], '尚未授权记录候选偏好。')
    if key in proposed:
        proposed[key]['次数'] += 1
    else:
        proposed[key] = entry
    return {'候选编号':key,'建议询问':proposed[key]['次数']==2,'已生效':False}


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    sub = cli.add_subparsers(dest='action',required=True)
    choices = sorted(scopes())
    sub.add_parser('list').add_argument('scope',nargs='?',choices=choices)
    for action in ('on','off'):
        sub.add_parser(action)
    for action in ('confirm','forget'):
        sub.add_parser(action).add_argument('key')
    for action in ('observe','save'):
        op = sub.add_parser(action)
        op.add_argument('scope',choices=choices)
        op.add_argument('kind',choices=CATEGORIES)
        if action=='save':
            op.add_argument('--approved',action='store_true',required=True)
    args = cli.parse_args()
    if args.action=='list':
        result = read()
        if args.scope:
            for group in ('已确认','候选'):
                result[group] = {k:v for k,v in result[group].items() if v['文种'] in ('通用',args.scope)}
    else:
        with install_lock():
            state = read()
            result = change(args,state)
            replace_file(checked_path(STORE,FILE),json.dumps(state,ensure_ascii=False,indent=2).encode())
    print(json.dumps(result,ensure_ascii=False,indent=2))


if __name__=='__main__':
    try:
        main()
    except (ValueError, KeyError, TypeError, AttributeError, OSError):
        sys.exit('未能处理个人偏好。请核对授权、偏好内容和本机设置，继续按本次委托办理。')
