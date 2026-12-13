"""为 Codex 接入用户选择的法规或案例服务。只传环境变量名，不接收密钥值。"""
import argparse
import json
import os
import subprocess
from urllib.parse import urlsplit

# 接入说明见 references/安装配置.md。仅支持核过的官方 HTTPS 地址。
SERVICES = {
    'pkulaw': ('PKULAW_ACCESS_TOKEN', {
        'law':'https://apim-gateway.pkulaw.com/mcp-law-search-service',
        'case':'https://apim-gateway.pkulaw.com/mcp-case'}),
    'yuandian': ('YUANDIAN_API_KEY', {
        'law':'https://open.chineselaw.com/mcp/law/stream',
        'case':'https://open.chineselaw.com/mcp/case/stream'})
}


def cli(*args):
    return subprocess.run(['codex','mcp',*args],capture_output=True,check=True,
                          stdin=subprocess.DEVNULL,timeout=35).stdout


def existing():
    # 只使用服务名、启用状态和地址，不向对话返回配置原文或请求头。
    records=json.loads(cli('list','--json'))
    if not isinstance(records,list):
        raise ValueError('无法核实已有配置。')
    result={}
    for row in records:
        url=urlsplit((row.get('transport') or {}).get('url') or '')
        result[row['name']]=(url.scheme,url.hostname,url.path.rstrip('/'),row.get('enabled',True))
    return result


def connect(provider, groups, apply=False):
    var, urls=SERVICES[provider]
    results={}
    for kind in dict.fromkeys(groups):
        name=provider+'-'+kind
        url=urls[kind]
        target=urlsplit(url)
        paths={target.path}
        if provider=='pkulaw':
            paths.add('/mcp-law' if kind=='law' else '/mcp-case-search-service')
        try:
            servers=existing()
            matches=[enabled for scheme,host,path,enabled in servers.values()
                     if scheme=='https' and host==target.hostname and path in paths]
            if matches:
                state='已有配置，需验证调用' if any(matches) else '已有停用项，保留用户设置'
            elif name in servers:
                state='同名配置已存在，未覆盖'
            elif not os.environ.get(var):
                state='等待本机授权，请在安全设置中配置 '+var
            elif not apply:
                state='可接入'
            else:
                cli('add',name,'--url',url,'--bearer-token-env-var',var)
                record=existing().get(name)
                state=('已配置，需在助手中验证调用' if record==('https',target.hostname,target.path,True)
                       else '未能确认配置')
        except (OSError,subprocess.SubprocessError,ValueError,TypeError,KeyError,AttributeError):
            state='Codex 配置检查未通过，请使用宿主的连接设置'
        results[kind]=state
    return results


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('provider',choices=SERVICES.keys())
    p.add_argument('groups',nargs='+',choices=['law','case'])
    p.add_argument('--apply',action='store_true',help='经用户选择后，只添加缺少的连接')
    a=p.parse_args()
    print(json.dumps(connect(a.provider,a.groups,a.apply),ensure_ascii=False))
