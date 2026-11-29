"""Build a synthetic input workbook with the same columns as registration sheets."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import sys
from lxml import etree as E
x = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
output = Path(sys.argv[1])
source = Path(sys.argv[2])
output.parent.mkdir(exist_ok=True,parents=True)
def add_form(root, rows):
    data=root.find(x+'sheetData')
    data.clear()
    for i, values in enumerate(rows,1):
        row=E.SubElement(data,x+'row',r=str(i))
        for j,v in enumerate(values):
            c=E.SubElement(row,x+'c',r=f'{chr(65+j)}{i}',t='inlineStr')
            E.SubElement(E.SubElement(c,x+'is'),x+'t').text=v
with ZipFile(source) as z, ZipFile(output,'w',ZIP_DEFLATED) as saved:
    for e in z.infolist():
        data=z.read(e)
        if e.filename=='xl/worksheets/sheet1.xml':
            root=E.fromstring(data)
            root.find(x+'dimension').set('ref','A1:F25')
            add_form(root,[['Họ và Tên','Ngày sinh','SĐT','Văn bằng chuyên môn','Điểm /10','Kết quả']]
                     +[[f'Học viên mẫu {i:02d}','01/01/1990','0900000000','Điều dưỡng','9','Đạt'] for i in range(1,25)])
            data=E.tostring(root)
        saved.writestr(e,data)
