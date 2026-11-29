"""Prepare reusable, learner-free templates from the school's approved file layout."""
from copy import deepcopy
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

def put(element, text):
    p = element if element.tag == W+'p' else element.find(W+'p')
    nodes = list(p.iter(W+'t'))
    if not nodes:
        nodes = [E.SubElement(E.SubElement(p, W+'r'), W+'t')]
    nodes[0].text = text
    for node in nodes[1:]:
        node.text = ''

def para(text):
    p = E.Element(W+'p')
    put(p, text)
    return p

def row_tokens(table, tokens, size):
    rows = table.findall(W+'tr')
    assert len(rows) == size + 1
    cells = rows[1].findall(W+'tc')
    assert len(cells) == len(tokens)
    for cell, token in zip(cells, tokens):
        put(cell, '{{'+token+'}}' if token else '')
    for row in rows[2:]:
        table.remove(row)

def word(root, key):
    body = root.find(W+'body')
    if key == 'notice':
        children = list(body)
        for node in children[19:]:
            if node.tag != W+'sectPr':
                body.remove(node)
        for i, t in {4:'Anh (chị): {{LearnerName}}    Giới tính: {{Gender}}',5:'Ngày sinh: {{Birth}}    Nơi sinh: {{Birthplace}}',6:'Đơn vị công tác: {{Unit}}',7:'Điện thoại: {{Phone}}',9:'Hình thức: {{CourseFormat}}'}.items():
            put(children[i],t)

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
            if candidates:
                cells = candidates[0].findall(W+'tc')
                assert len(cells)==2
                put(cells[0],'{{MemberName}}')
                put(cells[1],'{{MemberDescription}}')
                for row in candidates[1:]:
                    table.remove(row)

    if key in ('admission-council','admission-minutes'):
        candidates = [p for p in body.findall(W+'p') if re.match(r'^([1-5]\. |-\s)(Bà |Ông )',value(p))]
        assert len(candidates)==5
        put(candidates[0],'{{AdmissionMember}}')
        for p in candidates[1:]:
            body.remove(p)

    topic = 'Cập nhật chẩn đoán và điều trị tăng huyết áp'
    basis_added = False
    for p in list(root.iter(W+'p')):
        if any(q is not p for q in p.iter(W+'p')):
            continue
        original = value(p)
        t = original.replace(topic.upper(),'{{TopicUpper}}').replace(topic,'{{Topic}}')
        low = t.lower()
        if t.startswith(('Căn cứ Luật ', 'Căn cứ Thông tư ', 'Căn cứ Điều 2 Thông tư ', 'Căn cứ quy định về cập nhật kiến thức', 'Căn cứ Quyết định số 466/')):
            if not basis_added:
                put(p, f'{{{{Basis:{key}}}}}')
                basis_added = True
            else:
                p.getparent().remove(p)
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
        if 'Đỗ Thị Hoài Thu' in t:
            t = '{{ExamSecretary}}                 {{ExamChair}}'
        if t == 'Nguyễn Thị Anh Thư':
            t = '{{Principal}}'
        if key in ('opening','admission-council','admission-result','notice') and 'HIỆU TRƯỞNG' in t and 'Nguyễn Thị Anh Thư' in t:
            for n in p.iter(W+'t'):
                if n.text:
                    n.text=n.text.replace('Nguyễn Thị Anh Thư','{{Principal}}').replace('HIỆU TRƯỜNG','HIỆU TRƯỞNG')
            continue
        if 'Nguyễn Nhật Tiến' in t and key=='opening':
            t=t.replace('Thầy Nguyễn Nhật Tiến','{{Coordinator}}').replace('Ông Nguyễn Nhật Tiến','{{Coordinator}}')
        if 'CCCMEK1' in t:
            if t.startswith('Điều 1.'):
                t='Điều 1. Thành lập lớp CME “{{Topic}}” gồm {{Count}} học viên theo danh sách kèm theo Quyết định này.'
            elif t.startswith('Điều 3.'):
                t='Điều 3. Quyết định này có hiệu lực kể từ ngày ký. Các đơn vị liên quan, {{Coordinator}} và học viên có tên trong danh sách kèm theo chịu trách nhiệm thi hành./.'
            else:
                t='Năm {{Year}}'
        if key=='admission-result' and t.startswith('Điều 1. Công nhận'):
            t='Điều 1. Công nhận {{Count}} học viên trúng tuyển khóa CME “{{Topic}}” theo danh sách kèm theo Quyết định này.'
        if key=='admission-result' and t.startswith('- CME'):
            p.getparent().remove(p)
            continue
        if key=='completion' and t.startswith('Điều 1. Công nhận'):
            t='Điều 1. Công nhận {{Passed}} học viên có tên trong danh sách kèm theo Quyết định này đã hoàn thành khóa CME “{{Topic}}”, tổ chức ngày {{StudyDate}}.'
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
        if t.startswith(('(Ban hành kèm','(Đính kèm')) and re.search(r'/(QĐ|BB|KH)-',t):
            label='Quyết định' if key in ('completion','opening','admission-result') else ('Kế hoạch' if key=='exam-plan' else 'Biên bản')
            t=f'(Kèm theo {label} số {{{{Number:{key}}}}} ngày {{{{Date:{key}}}}})'
        if re.match(r'^\+? ?(Số|Tổng số)',t) and '24' in t or '24 học viên' in t:
            t=re.sub(r'\b24\b','{{Count}}',t)
        if key=='admission-minutes' and t=='24':
            t='{{Count}}'
        t=t.replace('học sinh trúng tuyển','học viên trúng tuyển').replace('HỌC SINH DỰ TUYỂN','NGƯỜI DỰ TUYỂN')
        t=t.replace('HIỆU TRƯỜNG','HIỆU TRƯỞNG').replace('04/11/2026','{{StudyDate}}')
        t=re.sub(r'(?i)Số:\s*(?:\.*)/((?:QĐ|BB|KH)-[A-ZĐ]+)',f'Số: {{{{Number:{key}}}}}',t)
        if 'Cần Thơ, ngày' in original:
            ns=list(p.iter(W+'t'))
            for n in ns:
                if n.text and 'Cần Thơ, ngày' in n.text:
                    n.text=f'Cần Thơ, {{{{Date:{key}}}}}'
                elif n.text and re.match(r'Số:\s*',n.text):
                    n.text=f'Số: {{{{Number:{key}}}}}'
            continue
        t=t.replace('Nguyễn Thị Anh Thư','{{Principal}}')
        if t!=original:
            put(p,t)
    for t in root.iter(W+'t'):
        if t.text:
            t.text=t.text.replace('ngày {{Date:', '{{Date:')
        if t.text and t.text.strip()=='2026':
            t.text='{{Year}}'
    if key=='exam-plan' and not any('{{Number:exam-plan}}' in value(p) for p in body.findall(W+'p')[:10]):
        title=next(p for p in body.findall(W+'p') if value(p)=='KẾ HOẠCH')
        title.addprevious(para('Số: {{Number:exam-plan}}'))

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
