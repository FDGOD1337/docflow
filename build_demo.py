from pathlib import Path
import csv
from docx import Document
from docx.shared import Pt,RGBColor,Cm
from app import generate
base=Path(__file__).parent
p=base/'demo';p.mkdir();d=Document();section=d.sections[0];section.top_margin=Cm(2.2);section.bottom_margin=Cm(2.2);section.left_margin=Cm(2.5);section.right_margin=Cm(2.5)
style=d.styles['Normal'];style.font.name='Arial';style.font.size=Pt(11);style.paragraph_format.space_after=Pt(8)
d.add_paragraph('ДЕМО • СЕРВИСНОЕ ОБСЛУЖИВАНИЕ').runs[0].font.color.rgb=RGBColor.from_string('307A76');d.add_heading('Акт выполненных работ № {{id}}',0);d.add_paragraph('Дата: {{date}}');d.add_paragraph('Заказчик: {{client}}');d.add_paragraph('Исполнитель: ООО «Демо Сервис» (вымышленная организация).');d.add_heading('Состав работ',1);table=d.add_table(rows=2,cols=2);table.style='Light Shading Accent 1';table.cell(0,0).text='Описание';table.cell(0,1).text='Стоимость, руб.';table.cell(1,0).text='{{service}}';table.cell(1,1).text='{{amount}}';d.add_paragraph('Итого к оплате: {{amount}} руб.').runs[0].bold=True;d.add_paragraph('Заказчик ____________________     Исполнитель ____________________');d.add_paragraph('Образец для демонстрации автоматизации; не является действительным документом.').runs[0].italic=True;d.save(p/'template.docx')
with (p/'data.csv').open('w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow(['id','date','client','service','amount']);w.writerows((f'DEMO-{i:03d}','14.12.2026',f'Демонстрационный клиент {i:03d}','Диагностика и настройка оборудования',str(2500+i*100)) for i in range(1,101))
paths=generate(p/'template.docx',p/'data.csv',p/'output');assert len(paths)==100;assert all('{{' not in '\n'.join(x.text for x in Document(q).paragraphs) for q in paths)
print(f"Generated {len(paths)} documents")
