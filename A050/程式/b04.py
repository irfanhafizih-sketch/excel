"""04_综合查询对账单模板.xlsx : contents and layout stay as they are. Works on the XML so that nothing else is touched:
both sources now come from 02_业务查询表.xlsx (relative link), the hidden list sheet reads its own row directly, file names in the notes are updated"""
import re, sys, zipfile, html
sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from xl import F02, F04, OUT
SRC = __import__('os').environ.get('A050_TMP','/tmp/a050')+'/base/04_综合查询对账单模板.xlsx'
TXT = [('01_水果进销存台账模板.xlsx', F02), ('02_物料与周转物台账模板.xlsx', F02),
       ('《01 水果进销存台账》的【对账明细接口】', '《02 业务查询表》的【水果对账明细接口】'), ('《02 物料与周转物台账》的【对账明细接口】', '《02 业务查询表》的【物料对账明细接口】'),
       ('《02 物料与周转物台账模板.xlsx》', '《' + F02 + '》'), ('《02 物料与周转物台账》', '《02 业务查询表》'),
       ('三个文件必须放在同一个文件夹', '几个文件必须放在同一个文件夹')]
SHARED = {'所有对账单集中在这一本；数据全部来自《01》《02》，三个文件必须放同一个文件夹　｜　点蓝色表名可跳转　｜　可查 01 业务 6,000 笔、02 业务 3,000 笔':
          '所有对账单集中在这一本；数据全部来自《02》，几个文件必须放同一个文件夹　｜　点蓝色表名可跳转　｜　可查水果业务 7,000 笔、物料业务 4,000 笔',
          '跨文件取《01》对账明细接口（含筐子与采购字段）': '跨文件取《02》水果对账明细接口（含筐子与采购字段）', '跨文件取《02》对账明细接口': '跨文件取《02》物料对账明细接口',
          '本册只用来查询和打印对账单，不录任何数据；数据全部来自《01 水果进销存台账》和《02 物料与周转物台账》': '本册只用来查询和打印对账单，不录任何数据；数据全部来自《02 业务查询表》',
          '　01_水果进销存台账模板.xlsx': '　01_业务录入表.xlsx、05_财务录入表.xlsx（录数据的两本）', '　02_物料与周转物台账模板.xlsx': '　02_业务查询表.xlsx（先打开它更新并保存，再打开本文件）',
          '　04_综合查询对账单.xlsx（本文件）': '　04_综合查询对账单模板.xlsx（本文件）',
          '　修复：菜单【数据】→【编辑链接】→先点【立即更新值】；还取不到就点【更改源】重新指向那两个文件。': '　修复：菜单【数据】→【编辑链接】→先点【立即更新值】；还取不到就点【更改源】重新指向《02_业务查询表.xlsx》。',
          }
PART = [('《02》客户自备加工筐明细', '《01》客户自备加工筐明细'), ('1、容量：能接《01》6,000 笔、《02》3,000 笔业务（原来各 1,200 笔）。', '1、容量：能接水果业务 7,000 笔、物料业务 4,000 笔。')]


def main():
    z = zipfile.ZipFile(SRC); out = OUT + F04
    esc = lambda t: html.escape(t, quote=False)
    done = set()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as o:
        for n in z.namelist():
            if n in ('xl/externalLinks/externalLink2.xml', 'xl/externalLinks/_rels/externalLink2.xml.rels', 'xl/calcChain.xml'): continue
            b = z.read(n)
            if n == '[Content_Types].xml':
                t = re.sub(r'<Override [^>]*externalLink2\.xml"[^>]*/>', '', b.decode()); b = re.sub(r'<Override [^>]*calcChain[^>]*/>', '', t).encode()
            elif n == 'xl/_rels/workbook.xml.rels':
                b = re.sub(r'<Relationship [^>]*(?:externalLink2|calcChain)\.xml"[^>]*/>', '', b.decode()).encode()
            elif n == 'xl/workbook.xml':
                t = b.decode()
                t = t.replace('<externalReference r:id="rId15"/>', '')
                t = re.sub(r'<mc:AlternateContent.*?</mc:AlternateContent>', '', t, flags=re.S)
                t = re.sub(r'<calcPr[^>]*/>', '<calcPr calcId="191029" fullCalcOnLoad="1"/>', t); t = t.replace('activeTab="5"', 'activeTab="0"'); b = t.encode()
            elif n == 'xl/externalLinks/externalLink1.xml':
                b = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"><sheetNames>'
                     + ''.join(f'<sheetName val="{x}"/>' for x in ('主页', '水果对账明细接口', '物料对账明细接口', '筐子库存汇总')) + '</sheetNames></externalBook></externalLink>').encode()
            elif n == 'xl/externalLinks/_rels/externalLink1.xml.rels':
                b = re.sub(r'Target="[^"]*"', f'Target="{F02}"', b.decode()).encode()
            elif n == 'xl/sharedStrings.xml':
                t = b.decode()
                for a, c in SHARED.items():
                    if esc(a) in t: done.add(a)
                    t = t.replace(f'>{esc(a)}<', f'>{esc(c)}<')
                for a, c in PART + TXT: t = t.replace(esc(a), esc(c))
                b = t.encode()
            elif n.startswith('xl/worksheets/sheet'):
                t = b.decode()
                t = t.replace('[1]对账明细接口!', '[1]水果对账明细接口!').replace('[2]对账明细接口!', '[1]物料对账明细接口!').replace('[2]', '[1]')
                for a, c in TXT: t = t.replace(a, c)
                if n.endswith('/sheet13.xml'):
                    def row(m):
                        r = int(m[1])
                        x = re.sub(r'INDEX\(对接源_01水果!\$([A-Z]+)\$4:\$\1\$7003,ROW\(\)-3\)', lambda k: f'对接源_01水果!${k[1]}{r}', m[0])
                        return re.sub(r'INDEX\(对接源_02物料!\$([A-Z]+)\$4:\$\1\$4003,ROW\(\)-7003\)', lambda k: f'对接源_02物料!${k[1]}{r - 7000}', x)
                    shared = re.findall(r'<f t="shared"[^>]*si="\d+"[^>]*>', t); print('shared', len(shared), shared[:2])
                    t = re.sub(r'<row r="(\d+)".*?</row>', row, t, flags=re.S)
                    print('left INDEX+ROW', len(re.findall(r'INDEX\(对接源[^)]*ROW\(\)', t)))
                t = re.sub(r' tabSelected="(?:1|true)"', '', t)
                if n.endswith('/sheet1.xml'): t = re.sub(r'<sheetView ', '<sheetView tabSelected="1" ', t, count=1)
                b = t.encode()
            o.writestr(n, b)
    print('04 saved; texts not found:', [a[:30] for a in SHARED if a not in done])


if __name__ == '__main__':
    main()
