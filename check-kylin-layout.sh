#!/usr/bin/env bash
# 银河麒麟 / Linux：只读排版诊断；写入一份本地 TXT 报告。
set -u
usage() {
    cat <<'HELP'
用法：bash check-kylin-layout.sh [有问题的.docx] [--reference 对照.docx] [--app PDFWord程序或其目录]
可单独运行以检查设备。建议使用平时打开 WPS 的用户，在桌面终端中运行。
报告写到当前目录；不可写时写到用户主目录。不需要 sudo，不联网。
HELP
}
doc=''
ref=''
app=''
while [ "$#" -gt 0 ]; do
    case "$1" in
        --help|-h) usage; exit 0 ;;
        --reference|--app)
            [ "$#" -ge 2 ] || { usage >&2; exit 2; }
            if [ "$1" = --reference ]; then ref=$2; else app=$2; fi
            shift 2 ;;
        --*) usage >&2; exit 2 ;;
        *) [ -z "$doc" ] || { usage >&2; exit 2; }; doc=$1; shift ;;
    esac
done
if [ -n "$ref" ] && [ -z "$doc" ]; then usage >&2; exit 2; fi
umask 077
report=$(mktemp "$PWD/PDFWord-排版检查-XXXXXX.txt" 2>/dev/null) ||
    report=$(mktemp "$HOME/PDFWord-排版检查-XXXXXX.txt") || exit 1
script_dir=$(cd -- "$(dirname -- "$0")" && pwd -P)
{
    echo 'PDFWord 麒麟排版检查 v1'
    echo '此报告仅保存在本机。文档仅用于读取格式，不输出正文、文件名或用户目录。'
    echo
    echo '[设备]'
    uname -smr
    if [ -r /etc/os-release ]; then
        sed -n '/^PRETTY_NAME=/p; /^VERSION_ID=/p; /^ID=/p' /etc/os-release
    fi
    getconf GNU_LIBC_VERSION 2>/dev/null || :
    printf '桌面=%s 会话=%s 语言=%s Qt缩放=%s 字体DPI=%s\n' "${XDG_CURRENT_DESKTOP:-未知}" "${XDG_SESSION_TYPE:-未知}" "${LC_ALL:-${LANG:-未知}}" "${QT_SCALE_FACTOR:-默认}" "${QT_FONT_DPI:-默认}"
    if [ -n "${DISPLAY:-}" ] && command -v xrdb >/dev/null && command -v timeout >/dev/null; then
        timeout 3 xrdb -query 2>/dev/null | awk '/^Xft.dpi:/ {print}'
    fi
    if command -v python3 >/dev/null; then
        PYTHONIOENCODING=utf-8 python3 - "$doc" "$ref" "$app" "$script_dir" <<'PY'
import collections
import configparser
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile

doc, reference, app, here = sys.argv[1:]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def clean(value):
    return ' '.join(str(value).split())[:140]

def run(*args):
    if not shutil.which(args[0]):
        return ''
    try:
        p = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=12)
        return p.stdout.decode('utf-8', 'replace').strip() if p.returncode == 0 else ''
    except (OSError, subprocess.TimeoutExpired):
        return ''

def digest(path):
    h = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1024*1024), b''):
            h.update(block)
    return h.hexdigest()

print('\n[WPS 与转换器]')
packages = run('dpkg-query', '-W', '-f=${binary:Package}\t${Version}\t${db:Status-Status}\n', '*wps*')
installed = [' '.join(s.split()[:2]) for s in packages.splitlines() if s.endswith('\tinstalled')]
if not installed:
    installed = [s for s in run('rpm', '-qa', '--qf', '%{NAME} %{VERSION}-%{RELEASE}\n', '*wps*').splitlines() if s]
print('WPS 软件包：'+('; '.join(clean(s) for s in installed) or '未取得包版本，请补充 WPS「关于」中的版本号'))
print('wps 启动命令：'+('可用' if shutil.which('wps') else '未在 PATH 中找到'))
configs = [Path('/opt/kingsoft/wps-office/office6/cfgs/setup.cfg')]
if shutil.which('wps'):
    launcher = Path(shutil.which('wps')).resolve()
    configs.insert(0, launcher.parent/'office6'/'cfgs'/'setup.cfg')
for cfg in dict.fromkeys(configs):
    if not cfg.is_file():
        continue
    parser = configparser.ConfigParser(interpolation=None, strict=False)
    try:
        parser.read(str(cfg), encoding='utf-8-sig')
        version = [parser.get('Version', k, fallback='') for k in ('MajorVersion','FirstVersion','SecondVersion','Version')]
        if all(v.isdigit() for v in version):
            print('WPS 安装配置版本：'+'.'.join(version))
            break
    except (configparser.Error, OSError, UnicodeError):
        continue
candidates = [Path(app)] if app else [Path(here), Path.cwd()]
exe = None
for path in candidates:
    for trial in ([path/'PDFWord', path/'PDFWord-Kylin'/'PDFWord', path/'PDFWord'/'PDFWord'] if path.is_dir() else [path]):
        if trial.is_file():
            exe = trial
            break
    if exe:
        break
if exe:
    try:
        exe = exe.resolve()
        print('转换器 SHA256：'+digest(exe))
        source = exe.parent/'source'/'article.py'
        if source.is_file():
            code = source.read_text(encoding='utf-8')
            print('随包 article.py SHA256：'+digest(source))
            if 'cell.paragraphs[0].paragraph_format.page_break_before = True' in code:
                print('随包源码含旧版续表强制分页逻辑。')
    except (OSError, UnicodeError):
        print('无法读取转换器指纹。')
else:
    print('未定位转换器。可用 --app 指定实际使用的 PDFWord 可执行文件。')

def children(node, key):
    return node.findall(key.replace('w:', W)) if node is not None else []

def attr(node, key='val', default=''):
    return node.get(W+key, default) if node is not None else default

def on(node):
    return node is not None and attr(node).lower() not in ('false','0','off')

def xml(z, name):
    if z.getinfo(name).file_size > 64*1024*1024:
        raise ValueError('XML too large')
    return ET.fromstring(z.read(name))

fonts = {'仿宋','FangSong','楷体','楷体_GB2312','方正楷体','方正楷体_GBK','宋体','黑体','Times New Roman'}
def inspect(argument, label):
    if not argument:
        return None
    print('\n['+label+']')
    try:
        path = Path(argument)
        print('文件 SHA256：'+digest(path))
        with zipfile.ZipFile(str(path)) as z:
            root = xml(z,'word/document.xml')
            names = set(z.namelist())
            styles = xml(z,'word/styles.xml') if 'word/styles.xml' in names else ET.Element('empty')
            font_table = xml(z,'word/fontTable.xml') if 'word/fontTable.xml' in names else ET.Element('empty')
            print('含字体嵌入引用：'+('、'.join(clean(attr(f,'name')) for f in children(font_table,'w:font')
                       if any(c.tag.startswith(W+'embed') for c in f)) or '无'))
        body = root.find(W+'body')
        if body is None:
            raise ValueError('no document body')
        by_id = {attr(s,'styleId'):s for s in children(styles,'w:style')}
        default = next((k for k,s in by_id.items() if attr(s,'type')=='paragraph' and attr(s,'default') in ('1','true')),'')
        default_pr = styles.find(W+'docDefaults/'+W+'pPrDefault/'+W+'pPr')
        def flag(p, name):
            props = p.find(W+'pPr')
            key = attr(props.find(W+'pStyle') if props is not None else None) or default
            seen = set()
            while True:
                value = props.find(W+name) if props is not None else None
                if value is not None:
                    return on(value)
                if key not in by_id or key in seen:
                    return default_pr is not None and on(default_pr.find(W+name))
                seen.add(key)
                style = by_id[key]
                key = attr(style.find(W+'basedOn'))
                props = style.find(W+'pPr')
        def page_br(p):
            return sum(attr(b,'type')=='page' for b in p.iter(W+'br'))
        tables = children(body,'w:tbl')
        paras = children(body,'w:p')
        section_list = list(root.iter(W+'sectPr'))
        counts = {'正文段前分页':sum(flag(p,'pageBreakBefore') for p in paras),
                  '正文手动分页符':sum(page_br(p) for p in paras),
                  '表内强制分页':0,'顶层表数':len(tables),'节数':len(section_list)}
        for i, sec in enumerate(section_list,1):
            sz, mar = sec.find(W+'pgSz'), sec.find(W+'pgMar')
            print('节{} 类型={} 纸宽×高={}×{} 上下页边距={}/{}（单位 1/20 磅）'.format(i,
                  attr(sec.find(W+'type')) or '默认',attr(sz,'w'),attr(sz,'h'),attr(mar,'top'),attr(mar,'bottom')))
        print('正文含强制分页的段落序号：'+(','.join(str(i) for i,p in enumerate(paras,1) if flag(p,'pageBreakBefore') or page_br(p)) or '无'))
        for i, table in enumerate(tables,1):
            rows = children(table,'w:tr')
            totals = collections.Counter()
            detail = []
            for j, row in enumerate(rows,1):
                ps = [p for cell in children(row,'w:tc') for p in children(cell,'w:p')]
                forced = sum(int(flag(p,'pageBreakBefore'))+page_br(p) for p in ps)
                if forced:
                    detail.append('{}({})'.format(j,forced))
                counts['表内强制分页'] += forced
                props = row.find(W+'trPr')
                totals['禁止跨页断行'] += int(props is not None and on(props.find(W+'cantSplit')))
                for h in children(props,'w:trHeight'):
                    totals['固定高度行'] += attr(h,'hRule')=='exact'
                    totals['最小高度行'] += attr(h,'hRule','atLeast')=='atLeast'
                totals['与下段同页段落'] += sum(flag(p,'keepNext') for p in ps)
                totals['段中不分页'] += sum(flag(p,'keepLines') for p in ps)
            print('表{}：{}行；{}；强制分页行号(标记数)={}'.format(i,len(rows),
                  '，'.join('{}={}'.format(k,v) for k,v in sorted(totals.items())),','.join(detail) or '无'))
        print('汇总：'+'，'.join('{}={}'.format(k,v) for k,v in sorted(counts.items())))
        for r in root.iter(W+'rFonts'):
            fonts.update(attr(r,k) for k in ('ascii','hAnsi','eastAsia') if attr(r,k))
        return counts
    except (OSError, ValueError, KeyError, RuntimeError, ET.ParseError, zipfile.BadZipFile) as err:
        print('未能检查此文件（{}）。请确认是可读取且未加密的 DOCX。'.format(type(err).__name__))
        return None

problem = inspect(doc, '设备上出现问题的 Word')
baseline = inspect(reference, '对照 Word')
if problem is not None and baseline is not None:
    print('\n[差异：问题文档减对照文档]')
    for key in sorted(problem):
        print('{}：{:+d}'.format(key,problem[key]-baseline[key]))
print('\n[字体：fontconfig 匹配结果，WPS 还可能使用内嵌字体或自己的替代规则]')
if shutil.which('fc-match'):
    for name in sorted(fonts):
        match = run('fc-match','-f','%{family} | %{style} | v%{fontversion}', '--', name)
        print('{} → {}'.format(clean(name),clean(match) or '未知'))
else:
    print('缺少 fc-match，未检查字体替代。')
if not doc:
    print('\n没有指定 DOCX，本次只检查了设备。')
sys.exit(1 if (doc and problem is None) or (reference and baseline is None) else 0)
PY
        result=$?
    else
        echo '缺少 python3，仅完成设备基础检查。'
        result=1
    fi
} > "$report"
printf '已生成本地报告：%s\n' "$report"
exit "$result"
