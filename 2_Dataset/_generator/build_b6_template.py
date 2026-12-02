"""Build B6 student layout without round-tripping the B5 Data Model.

Run with Python providing openpyxl (imported by the existing packaging helper):
    python 2_Dataset/_generator/build_b6_template.py
Artifact Tool creates only new blank sheets. B5 model/query/Pivot parts stay
byte-identical; inherited slicer aliases are renamed to avoid B6 collisions,
and tab selection is reset. No B6 answer formula is distributed.
"""
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import zipfile
import xml.etree.ElementTree as ET

from complete_b3_homework import parts, sheets, merge_styles, tag, pack, R, P, CT

ROOT = Path(__file__).resolve().parents[2]
GEN = Path(__file__).resolve().parent
BASE = ROOT / '1_Sessions/B5_Data_Model_DAX/Practice/B5_MCI_Mart_Answer.xlsx'
ANSWER = ROOT / '1_Sessions/B6_Dashboard/Practice/B6_MCI_Mart_Dashboard_Answer.xlsx'
# Template đã bỏ khỏi bộ phát (29/10/2026, lộ đáp án KPI); bản lưu ở 2_Dataset/_luu_tru_b6/. Dựng lại thì ghi ra đó, không ghi vào Practice/.
OUT = ROOT / '2_Dataset/_luu_tru_b6/B6_MCI_Mart_Dashboard_Template.xlsx'


def read_cells(z, path):
    ss = ET.fromstring(z['xl/sharedStrings.xml']) if 'xl/sharedStrings.xml' in z else []
    strings = [''.join(t.text or '' for t in si.iter(tag('t'))) for si in ss]
    result = {}
    for c in ET.fromstring(z[path]).iter(tag('c')):
        v = c.find(tag('v'))
        if v is None or v.text is None:
            continue
        result[c.attrib['r']] = (strings[int(v.text)] if c.attrib.get('t') == 's'
                                 else v.text if c.attrib.get('t') == 'str' else float(v.text))
    return result


def main():
    # New output only: fail rather than overwrite a workbook the user may have edited.
    if OUT.exists() or OUT.with_name('~$' + OUT.name).exists():
        raise FileExistsError(f'Output already exists; preserve it before rebuilding: {OUT}')
    original = parts(BASE)
    az = parts(ANSWER)
    am = sheets(az)
    settings = read_cells(az, am['Cai_dat'])
    dd = read_cells(az, am['Data_Dash'])
    meta = {'settings': settings,
            'stores': [[dd[f'A{r}'], dd[f'B{r}']] for r in range(21, 33)],
            'cities': [[dd[f'A{r}']] for r in range(38, 47)]}
    runtime = Path.home() / '.cache/codex-runtimes/codex-primary-runtime/dependencies/node'
    node = Path(os.environ.get('MCI_ARTIFACT_NODE', str(runtime / 'bin/node')))
    modules = Path(os.environ.get('MCI_ARTIFACT_MODULES', str(runtime / 'node_modules')))
    with tempfile.TemporaryDirectory(prefix='mci-b6-template-') as temp:
        td = Path(temp)
        if os.name == 'nt':
            subprocess.run(['cmd', '/c', 'mklink', '/J', str(td / 'node_modules'), str(modules)], check=True, capture_output=True)
        else:
            (td / 'node_modules').symlink_to(modules, target_is_directory=True)
        shutil.copyfile(GEN / 'build_b6_template.mjs', td / 'build.mjs')
        (td / 'input.json').write_text(json.dumps(meta, ensure_ascii=False), encoding='utf-8')
        subprocess.run([str(node), str(td / 'build.mjs'), str(td)], check=True)
        donor = parts(td / 'layout.xlsx')
        result = dict(original)
        # B5 already owns the two names students need to create during B6.
        # Rename aliases and every reference together; do not alter the caches.
        for name, data in original.items():
            if name.endswith('.xml'):
                data = data.replace(b'Slicer_Thang', b'Slicer_B5_Thang').replace(b'Slicer_Region', b'Slicer_B5_Region')
                if name.startswith('xl/worksheets/'):
                    data = data.replace(b'tabSelected="1"', b'tabSelected="0"')
                result[name] = data
        preserved = dict(result)
        result['xl/styles.xml'], stylemap = merge_styles(original['xl/styles.xml'], donor['xl/styles.xml'])
        wb = ET.fromstring(result['xl/workbook.xml'])
        rels = ET.fromstring(original['xl/_rels/workbook.xml.rels'])
        types = ET.fromstring(original['[Content_Types].xml'])
        sh = wb.find(tag('sheets'))
        nextid = max(int(x.attrib['sheetId']) for x in sh) + 1
        dm = sheets(donor)
        strings_root = ET.fromstring(donor['xl/sharedStrings.xml']) if 'xl/sharedStrings.xml' in donor else []
        strings = [''.join(t.text or '' for t in si.iter(tag('t'))) for si in strings_root]
        names = ['Dashboard', 'Data_Dash', 'Cai_dat', 'Brief', 'PV_Dash', 'Huong_dan_B6']
        assert not set(names) & set(sheets(original))
        for i, name in enumerate(names):
            tree = ET.fromstring(donor[dm[name]])
            assert tree.find('.//' + tag('f')) is None, f'Unexpected formula: {name}'
            assert tree.find(tag('drawing')) is None
            if name == 'Dashboard':
                tree.find(tag('sheetViews')).find(tag('sheetView')).set('tabSelected', '1')
            for c in tree.iter(tag('c')):
                c.set('s', str(stylemap[int(c.attrib.get('s', 0))]))
                if c.attrib.get('t') == 's':
                    value = strings[int(c.find(tag('v')).text)]
                    c[:] = []
                    c.set('t', 'inlineStr')
                    ET.SubElement(ET.SubElement(c, tag('is')), tag('t')).text = value
            for col in tree.iter(tag('col')):
                if 'style' in col.attrib:
                    col.set('style', str(stylemap[int(col.attrib['style'])]))
            for row in tree.iter(tag('row')):
                if 's' in row.attrib:
                    row.set('s', str(stylemap[int(row.attrib['s'])]))
            path = f'xl/worksheets/b6template{i+1}.xml'
            rid = f'rIdB6Template{i+1}'
            sh.insert(i, ET.Element(tag('sheet'), {'name': name, 'sheetId': str(nextid+i), '{'+R+'}id': rid}))
            ET.SubElement(rels, '{'+P+'}Relationship', {'Id': rid, 'Type': R+'/worksheet', 'Target': path[3:]})
            ET.SubElement(types, '{'+CT+'}Override', {'PartName': '/'+path, 'ContentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'})
            result[path] = pack(tree)
        # Sheet-local names refer to tab position, whereas calcChain refers to sheetId.
        for name in wb.iter(tag('definedName')):
            if 'localSheetId' in name.attrib:
                name.set('localSheetId', str(int(name.attrib['localSheetId'])+len(names)))
        for view in wb.iter(tag('workbookView')):
            view.set('activeTab', '0')
            view.set('firstSheet', '0')
        result['xl/workbook.xml'] = pack(wb)
        result['xl/_rels/workbook.xml.rels'] = pack(rels)
        result['[Content_Types].xml'] = pack(types)
        # Preserve namespace prefixes referenced in mc:Ignorable and extension markup.
        for name in ('xl/workbook.xml', 'xl/styles.xml'):
            oldroot = re.search(rb'<[A-Za-z_][^>]*>', original[name]).group(0)
            newroot = re.search(rb'<[A-Za-z_][^>]*>', result[name]).group(0)
            for prefix, uri in re.findall(rb'xmlns:([\w]+)="([^"]+)"', oldroot):
                if b'xmlns:'+prefix+b'=' not in newroot:
                    newroot = newroot[:-1]+b' xmlns:'+prefix+b'="'+uri+b'">'
            result[name] = re.sub(rb'<[A-Za-z_][^>]*>', lambda _: newroot, result[name], count=1)
        changed = {n for n in preserved if preserved[n] != result[n]}
        assert changed == {'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml', 'xl/styles.xml'}, changed
        assert result['xl/model/item.data'] == original['xl/model/item.data']
        for name, path in sheets(original).items():
            assert result[path] == preserved[path], name
        defined_names = {n.attrib['name'] for n in wb.iter(tag('definedName'))}
        assert not {'Slicer_Thang', 'Slicer_Region'} & defined_names
        assert {'Slicer_B5_Thang', 'Slicer_B5_Region'} <= defined_names
        for name in names:
            root = ET.fromstring(result[sheets(result)[name]])
            assert root.find('.//' + tag('f')) is None
            assert root.find(tag('sheetProtection')) is None
        for ref in ('B6', 'B8', 'B9', 'B10', 'E6', 'Q6'):
            assert ref not in read_cells(result, sheets(result)['Dashboard'])
        # Commit only the validated complete archive, leaving both source files untouched.
        tmp = td / OUT.name
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
            for name, value in result.items():
                z.writestr(name, value)
        with zipfile.ZipFile(tmp) as z:
            assert z.testzip() is None
        preview = ROOT / 'outputs/B6_Template_QA'
        preview.mkdir(parents=True, exist_ok=True)
        for p in td.glob('*.png'):
            shutil.copyfile(p, preview / p.name)
        shutil.copyfile(tmp, OUT)
        print(f'Created: {OUT}\nQA: 6 new sheets; no B6 formulas/charts/slicers; B5 model/query/Pivot parts unchanged; inherited slicer aliases renamed.')


if __name__ == '__main__':
    main()
