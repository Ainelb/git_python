import json
from textwrap import indent

import docx
from docx import Document

# user = {
#     "name": "Nikita",
#     "age": 30,
#     "skills": ["Python", "Java"],
#     "languages": {
#         "name": "Russia",
#         "python": "Python",
#         "java": "Java"
#     }
# }
#
#
# with open('user.json', 'w') as outfile:
#     json.dump(user, outfile, indent=4, ensure_ascii=False)
#
# load_json_str = json.dumps(user)
# print(load_json_str)
#
# text = '{"name" : "Nikita"}'
# load_text = json.loads(text)
# print(load_text)
#
# # load_json_str = json.dumps(user, indent=4, ensure_ascii=False)
# # print(load_json_str)
#
# text = '{"name" : "Nikita"}'
# load_text = json.loads(text)
# print((load_text))
#
# with open('user.json', 'r') as f:
#     data = json.load(f)
#     print(data)

# user_ainel = {
#     "name": "Ainel",
#     "age": "29",
#     "country": "Kazakhstan",
#     "skills": ["Facebook Ads", "Google Ads", "TikTok Ads", "Yandex Ads"],
#     "languages": ["Russian", "English", "Kazakh"]
# }
#
# with open ("user_ainel.json", "w") as outfile:
#     json.dump(user_ainel, outfile, indent=4, ensure_ascii=False)
#
# load_json_str = json.dumps(user_ainel)
# print(load_json_str)
#
# with open("user_ainel.json", "r") as f:
#     data = json.load(f)
#     print(data)

doc = Document()
doc.add_heading("Отчет по проекту", level=1)
para = doc.add_paragraph("Новый отчет по проекту за 17.11.2025")
run = para.add_run().add_break()
para.add_run("Текст рядом")
doc.save("report.docx")

# doc = Document("report.docx")
# for paragraph in doc.paragraphs:
#     print(paragraph.text)


doc = Document()
doc.add_heading("Отчет по проекту", level=1)
doc.add_paragraph("Новый отчет по проекту за 17.11.2025")
para = doc.add_paragraph()
run = para.add_run("Текст рядом")
run.bold = True

table = doc.add_table(rows=2, cols=2)
table.rows[0].cells[0].text = "Имя"
table.rows[0].cells[1].text = "Возраст"
table.rows[1].cells[0].text = "Никита"
table.rows[1].cells[1].text = "23"
doc.add_picture("photo.jpg")

doc.save("report.docx")
for paragraph in doc.paragraphs:
print(paragraph.text)