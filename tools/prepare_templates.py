"""Prepare reusable, learner-free templates from the school's approved file layout."""
from difflib import SequenceMatcher
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import re
import sys
from lxml import etree as E

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
WP = 'word/document.xml'
XP = 'xl/worksheets/sheet1.xml'
OUT = Path(__file__).resolve().parents[1] / 'Templates'

def value(element):
    return ''.join(t.text or '' for t in element.iter(W+'t')).strip()

def text_groups(p):
    nodes = []
    for node in p.iter(W+'t', W+'br', W+'cr', W+'tab'):
        if node.tag == W+'t':
            nodes.append(node)
        elif nodes:
            yield nodes
            nodes = []
    if nodes:
        yield nodes

def edit(nodes, text):
    original = ''.join(node.text or '' for node in nodes)
    # Keep placeholders indivisible so the runtime can fill one text node.
    replacement = re.findall(r'\{\{[^{}]+\}\}|[\s\S]', text)
    offsets = [0]
    for node in nodes:
        offsets.append(offsets[-1] + len(node.text or ''))
    changes = SequenceMatcher(None, list(original), replacement, autojunk=False).get_opcodes()
    for operation, start, end, a, b in reversed(changes):
        if operation == 'equal':
            continue
        first = next((i for i in range(len(nodes)) if offsets[i+1] > start), len(nodes)-1)
        last = next((i for i in range(first, len(nodes)) if offsets[i+1] >= end), len(nodes)-1)
        prefix = (nodes[first].text or '')[:start - offsets[first]]
        suffix = (nodes[last].text or '')[end - offsets[last]:]
        nodes[first].text = prefix + ''.join(replacement[a:b])
        if last == first:
            nodes[first].text += suffix
        else:
            for node in nodes[first+1:last]:
                node.text = ''
            nodes[last].text = suffix
    for node in nodes:
        if node.text and node.text != node.text.strip():
            node.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

def put(element, text):
    p = element if element.tag == W+'p' else element.find(W+'p')
    groups = list(text_groups(p))
    populated = [g for g in groups if ''.join(n.text or '' for n in g).strip()]
    if len(populated) > 1:
        raise ValueError('Replace each formatted segment separately')
    nodes = next(iter(populated or groups), [])
    if not nodes:
        nodes = [E.SubElement(E.SubElement(p, W+'r'), W+'t')]
    edit(nodes, text)

def row_tokens(table, tokens, size):
    rows = table.findall(W+'tr')
    assert len(rows) == size + 1
    for row in rows[1:]:
        cells = row.findall(W+'tc')
        assert len(cells) == len(tokens)
        for cell, token in zip(cells, tokens):
            put(cell, '{{'+token+'}}' if token else '')
            for paragraph in cell.findall(W+'p')[1:]:
                for node in paragraph.iter(W+'t'):
                    node.text = ''

def word(root, key):
    body = root.find(W+'body')
    if key == 'notice':
        children = list(body)
        for node in children[19:]:
            if node.tag != W+'sectPr':
                body.remove(node)
        for i, fields in {
            4: [('Anh (chị):', 'LearnerName'), ('Giới tính:', 'Gender')],
            5: [('Ngày sinh:', 'Birth'), ('Nơi sinh:', 'Birthplace'), ('Dân tộc:', 'Ethnicity')],
            6: [('Đơn vị công tác:', 'Unit')], 7: [('Điện thoại:', 'Phone')],
            9: [('Trình độ đào tạo:', 'CourseFormat')],
        }.items():
            for nodes in text_groups(children[i]):
                line = ''.join(node.text or '' for node in nodes)
                for label, token in fields:
                    if line.lstrip().startswith(label):
                        edit(nodes, line[:line.index(label)] + f'{label} {{{{{token}}}}}')

    for table in list(root.iter(W+'tbl')):
        rows = table.findall(W+'tr')
        if len(rows) == 25:
            keys = {
                'admission-minutes': ['Row','Last','First','Gender','Birth','Ethnicity','Birthplace'],
                'admission-result': ['Row','Last','First','Gender','Birth','Ethnicity','Birthplace','Major','Degree'],
                'opening': ['Row','Last','First','Gender','Birth','Ethnicity','Birthplace','Note'],
                'exam-plan': ['Row','LearnerName','Birth','Unit','Note'],
                'completion': ['Row','LearnerName','Birth','Unit','Certificate','FinalScore','Result'],
            }[key]
            row_tokens(table,keys,24)
        if key in ('exam-council','exam-minutes'):
            candidates = [row for row in rows if any(n in value(row) for n in ('Chủ tịch Hội đồng', 'Ngô Lê Thúy Liễu EM', 'Lê Thị Nhã Trân'))]
            for row in candidates:
                cells = row.findall(W+'tc')
                assert len(cells)==2
                put(cells[0],'{{MemberName}}')
                put(cells[1],'{{MemberDescription}}')
                for p in cells[0].findall(W+'p')[1:]:
                    numbering = p.find(f"{W}pPr/{W}numPr")
                    if numbering is not None and not value(p):
                        numbering.getparent().remove(numbering)

    if key in ('admission-council','admission-minutes'):
        candidates = [p for p in body.findall(W+'p') if re.match(r'^([1-5]\. |-\s)(Bà |Ông )',value(p))]
        assert len(candidates)==5
        for p in candidates:
            put(p,'{{AdmissionMember}}')

    topic = 'Cập nhật chẩn đoán và điều trị tăng huyết áp'
    for p in list(root.iter(W+'p')):
        if any(q is not p for q in p.iter(W+'p')):
            continue
        groups = list(text_groups(p))
        if not groups:
            continue
        # Header lines and signed names in the official files often share a single
        # paragraph separated by Word breaks or tab stops.
        is_exam_signature = key == 'exam-minutes' and 'Đỗ Thị Hoài Thu' in value(p)
        for nodes in groups:
            line = ''.join(node.text or '' for node in nodes)
            changed = re.sub(r'(?i)(Số:)\s*(?:\.*)/((?:QĐ|BB|KH)-[A-ZĐ]+)', rf'\1 {{{{Number:{key}}}}}', line)
            if key == 'exam-plan' and line.strip() == 'Số:':
                changed = f'Số: {{{{Number:{key}}}}}'
            changed = re.sub(r'(Cần Thơ, )ngày.*', rf'\1{{{{Date:{key}}}}}', changed)
            if is_exam_signature:
                changed = changed.replace('Đỗ Thị Hoài Thu', '{{ExamSecretary}}').replace('Nguyễn Thị Anh Thư', '{{ExamChair}}')
            changed = changed.replace('HIỆU TRƯỜNG','HIỆU TRƯỞNG').replace('Nguyễn Thị Anh Thư','{{Principal}}')
            if changed != line:
                edit(nodes, changed)
        if sum(bool(''.join(n.text or '' for n in nodes).strip()) for nodes in groups) > 1:
            if key in ('admission-result', 'opening') and value(p) == 'HIỆU TRƯỞNG{{Principal}}':
                # Leave signing space above the name and room for the appendix break.
                lines = 2 if key == 'opening' else 3
                for line_break in list(p.iter(W+'br'))[lines:]:
                    line_break.getparent().remove(line_break)
            continue
        original = value(p)
        t = original.replace(topic.upper(),'{{TopicUpper}}').replace(topic,'{{Topic}}')
        low = t.lower()
        if t.startswith(('Căn cứ Luật ', 'Căn cứ Thông tư ', 'Căn cứ Điều 2 Thông tư ', 'Căn cứ quy định về cập nhật kiến thức', 'Căn cứ Quyết định số 466/')):
            put(p, f'{{{{Basis:{key}}}}}' + original)
            continue
        if key == 'admission-minutes':
            t=t.replace('đợt 5 năm 2026', 'năm {{Year}}').replace('tuyển sinh năm 2026','tuyển sinh năm {{Year}}').replace('tuyển sinh 2026','tuyển sinh năm {{Year}}')
            t=t.replace('Tăng huyết áp','{{Topic}}')
        if t == '2026':
            t='{{Year}}'
        if 'xoa bóp bấm huyệt' in low:
            t = '{{AdmissionMeeting}}. Hội đồng tuyển sinh họp xét tuyển khóa CME “{{Topic}}”.'
        if t.startswith('Cuộc họp kết thúc lúc'):
            t = '{{AdmissionClosing}}' if key=='admission-minutes' else '{{ExamClosing}}'
        if t.startswith('Thời gian họp:'):
            t = 'Thời gian họp: {{ExamMeeting}}.'
        if t.startswith('Số thành viên có mặt:'):
            t = '{{ExamAttendance}}'
        if 'Nguyễn Nhật Tiến' in t and key=='opening':
            t=t.replace('Thầy Nguyễn Nhật Tiến','{{Coordinator}}').replace('Ông Nguyễn Nhật Tiến','{{Coordinator}}')
        if 'CCCMEK1' in t:
            if t.startswith('Điều 1.'):
                t='Điều 1. Thành lập lớp CME “{{Topic}}” gồm {{Count}} học viên theo danh sách kèm theo Quyết định này.'
            elif t.startswith('Điều 3.'):
                t='Điều 3. Quyết định này có hiệu lực kể từ ngày ký. Các đơn vị liên quan, {{Coordinator}} và học viên có tên trong danh sách kèm theo chịu trách nhiệm thi hành./.'
            else:
                t='Năm {{Year}}'
        if key=='completion' and t.startswith('Điều 1. Công nhận'):
            t=re.sub(r'\b24\b', '{{Passed}}', t)
        if key=='exam-plan' and t.startswith(('Thi trắc nghiệm','Bài thi gồm')):
            t='Hình thức thi: {{ExamFormat}}.'
        if key=='exam-plan' and t.startswith('Căn cứ Kế hoạch và tiến độ'):
            t='Căn cứ kế hoạch đào tạo của lớp CME “{{Topic}}”;'
        if t.startswith('Thời gian thi:'):
            t='Thời gian thi: ngày {{ExamDate}}.'
        if t.startswith('Thời gian nhập học:'):
            t=re.sub(r'ngày \d{2}/\d{2}/\d{4}', 'ngày {{AdmissionDate}}', t, count=1)
        if t.startswith('Đạt:'):
            t='Đạt: {{Passed}} học viên.'
        if t.startswith('Không đạt:'):
            t='Không đạt: {{Failed}} học viên.'
        if t.startswith('Căn cứ Quyết định số') and ('Hội đồng tuyển sinh' in t or 'trúng tuyển' in t):
            kind='admission-council' if 'Hội đồng tuyển sinh' in t else 'admission-result'
            t=re.sub(r'số\s+/QĐ-TCMT ngày\s+',f'số {{{{Number:{kind}}}}} ngày {{{{Date:{kind}}}}} ',t)
        if t.startswith('Căn cứ Biên bản số'):
            t=re.sub(r'số\s+/BB-HĐTS ngày\s+',r'số {{Number:admission-minutes}} ngày {{Date:admission-minutes}} ',t)
        if t.startswith(('(Ban hành kèm','(Đính kèm')):
            t = re.sub(r'ngày\s+(?:\.{2,}\s+tháng\s+\.{2,}\s+năm\s+\.{2,}|/\s*/2026|\.{2,})',
                       f'{{{{Date:{key}}}}}', t, count=1)
            if key == 'exam-plan':
                t = re.sub(r'Số\s+\.+/KH-TCMT', 'Số {{Number:exam-plan}}', t)
        if re.match(r'^\+? ?(Số|Tổng số)',t) and '24' in t or '24 học viên' in t:
            t=re.sub(r'\b24\b','{{Count}}',t)
        if key=='admission-minutes' and t=='24':
            t='{{Count}}'
        t=t.replace('học sinh trúng tuyển','học viên trúng tuyển').replace('HỌC SINH DỰ TUYỂN','NGƯỜI DỰ TUYỂN')
        t=t.replace('HIỆU TRƯỜNG','HIỆU TRƯỞNG').replace('04/11/2026','{{StudyDate}}')
        t=re.sub(r'(?i)Số:\s*(?:\.*)/((?:QĐ|BB|KH)-[A-ZĐ]+)',f'Số: {{{{Number:{key}}}}}',t)
        t=re.sub(r'(?i)(năm )2026\b', r'\1{{Year}}', t)
        t=t.replace('Nguyễn Thị Anh Thư','{{Principal}}')
        if t!=original:
            put(p,t)
    for t in root.iter(W+'t'):
        if t.text:
            t.text=t.text.replace('ngày {{Date:', '{{Date:')
        if t.text and t.text.strip()=='2026':
            t.text='{{Year}}'

def sheet(root):
    data=root.find(X+'sheetData')
    for row in list(data):
        i=int(row.get('r'))
        if 15<=i<=38:
            for c in row.findall(X+'c'):
                for child in list(c):
                    c.remove(child)
                c.attrib.pop('t',None)
            if i>15:
                data.remove(row)
    for t in root.iter(X+'t'):
        if not t.text:
            continue
        t.text=t.text.replace('Cập nhật chẩn đoán và điều trị tăng huyết áp','{{Topic}}').replace('04/11/2026','{{StudyDate}}')
        t.text=t.text.replace('06 tháng 11 năm 2026','{{Date:exam-minutes}}').replace('ngày {{Date:', '{{Date:')
        t.text=re.sub(r'\.{4,}/BB-TCMT','{{Number:exam-minutes}}',t.text)
        t.text=t.text.replace('Thi: Trắc nghiệm','Thi: {{ExamFormat}}').replace('thi: Trắc nghiệm','thi: {{ExamFormat}}').replace('Điểm (/10)','Điểm (/{{Scale}})').replace('8 tiết (8 giờ tín chỉ)','{{Hours}}').replace('Nguyễn Thị Anh Thư','{{Principal}}')

KEYS=['admission-council','admission-minutes','admission-result','opening','notice','exam-minutes','summary','marks','exam-plan','completion','exam-council']
root=Path(sys.argv[1])
files=sorted((root/'01_Ho_so_dau_vao').glob('*.docx'))+sorted((root/'02_Ho_so_dau_ra').glob('*'))
assert len(files)==len(KEYS)
OUT.mkdir(exist_ok=True)
for f,key in zip(files,KEYS):
    if '--word-only' in sys.argv and f.suffix != '.docx':
        continue
    part=WP if f.suffix=='.docx' else XP
    with ZipFile(f) as src:
        d=E.fromstring(src.read(part))
        (word(d,key) if f.suffix=='.docx' else sheet(d))
        with ZipFile(OUT/(key+f.suffix),'w',ZIP_DEFLATED) as dst:
            for e in src.infolist():
                if e.filename.startswith(('customXml/', 'docProps/')):
                    continue
                payload=E.tostring(d,encoding='UTF-8',xml_declaration=True,standalone=True) if e.filename==part else src.read(e)
                if e.filename.endswith('.rels') or e.filename=='[Content_Types].xml':
                    entry=E.fromstring(payload)
                    for child in list(entry):
                        if any(prefix in (child.get('Target','')+child.get('PartName','')) for prefix in ('customXml/', 'docProps/')):
                            entry.remove(child)
                    payload=E.tostring(entry, encoding='UTF-8', xml_declaration=True)
                dst.writestr(e,payload)
