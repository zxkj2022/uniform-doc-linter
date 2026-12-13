"""Read-only text scan of the public DOCX library. Never print matched numbers."""
from pathlib import Path
import json
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1] / 'public' / 'template-library'
FOCUS = {
    '杭州师范大学_本专科生国家奖学金申请审批表样表.docx',
    '贵阳信息科技学院_贵州省本专科生国家助学金申请表_填写参考.docx',
    '中山大学_高等学校毕业生登记表范本.docx',
}
PHONE = re.compile(r'(?<!\d)1[3-9]\d{9}(?!\d)')
IDENTITY = re.compile(r'(?<!\d)\d{17}[\dXx](?!\d)')


def scan(path):
    phone, identity = set(), set()
    with ZipFile(path) as doc:
        assert 'word/document.xml' in doc.namelist(), path
        for part in doc.namelist():
            if not part.startswith('word/') or not part.endswith('.xml'):
                continue
            root = ET.fromstring(doc.read(part))
            for p in root.findall('.//{*}p'):
                # Recombine fragmented runs within each paragraph, including text boxes.
                raw = ''.join(t.text or '' for t in p.iter() if t.tag.rsplit('}', 1)[-1] in ('t', 'delText', 'instrText'))
                text = unicodedata.normalize('NFKC', raw)
                for value in (text, re.sub(r'[\s\u200b\u00ad\-‐‑–—]', '', text)):
                    phone.update(PHONE.findall(value))
                    identity.update(IDENTITY.findall(value))
    # Keep placeholder hits visible. Only classify highly repetitive invalid IDs separately.
    weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    placeholders = sum(
        max(number.count(digit) for digit in set(number)) >= 17
        and number[-1].upper() != '10X98765432'[sum(int(c)*w for c, w in zip(number, weights)) % 11]
        for number in identity
    )
    return len(phone), len(identity), placeholders


if __name__ == '__main__':
    manifest = json.loads((ROOT / 'uniform_9scenarios_manifest.json').read_text('utf-8'))
    files = sorted(ROOT.rglob('*.docx'))
    assert {p.relative_to(ROOT).as_posix() for p in files} == {t['arcname'] for t in manifest['templates']}
    assert FOCUS <= {p.name for p in files}
    phones = ids = placeholders = 0
    for file in files:
        phone, identity, repeated = scan(file)
        phones += phone
        ids += identity
        placeholders += repeated
        if phone or identity or file.name in FOCUS:
            print(f'{file.name}  手机号 {phone}  身份证格式 {identity}  其中高重复且校验失败 {repeated}')
    print(f'共扫描 {len(files)} 份，疑似手机号 {phones}，身份证格式 {ids}，其中疑似占位 {placeholders}（每份内去重）')
    if phones or ids > placeholders:
        raise SystemExit('请人工复核命中文件，原件未修改。')
