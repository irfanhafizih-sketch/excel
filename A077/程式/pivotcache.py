"""Read pivot-cache source rows (values in field order) straight from the xlsx XML."""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def caches(path):
    z = zipfile.ZipFile(path)
    out = []
    for n in sorted(z.namelist()):
        m = re.match(r'xl/pivotCache/pivotCacheDefinition(\d+)\.xml$', n)
        if not m:
            continue
        d = ET.fromstring(z.read(n))
        ws = d.find('m:cacheSource/m:worksheetSource', NS)
        fields = []
        for cf in d.findall('m:cacheFields/m:cacheField', NS):
            si = cf.find('m:sharedItems', NS)
            items = [] if si is None else [c.get('v') for c in si]
            fields.append((cf.get('name'), items))
        rels = z.read(f'xl/pivotCache/_rels/pivotCacheDefinition{m.group(1)}.xml.rels').decode()
        tgt = next(t for typ, t in re.findall(r'<Relationship[^>]*Type="([^"]+)"[^>]*Target="([^"]+)"', rels)
                   if typ.endswith('pivotCacheRecords'))
        rec = ET.fromstring(z.read('xl/pivotCache/' + tgt.split('/')[-1]))
        rows = []
        for r in rec.findall('m:r', NS):
            vals = []
            for i, c in enumerate(list(r)):
                tag = c.tag.split('}')[1]
                if tag == 'x':
                    items = fields[i][1] if i < len(fields) else []
                    k = int(c.get('v'))
                    vals.append(items[k] if k < len(items) else f'?x{k}')
                elif tag == 'm':
                    vals.append(None)
                else:
                    vals.append(c.get('v'))
            rows.append(vals)
        out.append((ws.get('sheet'), ws.get('ref'), [f[0] for f in fields], rows))
    return out


if __name__ == '__main__':
    for sheet, ref, names, rows in caches(sys.argv[1]):
        if len(sys.argv) > 2 and sheet not in sys.argv[2:]:
            continue
        print('=====', sheet, ref, names, len(rows))
        for r in rows:
            print('  ', r)
