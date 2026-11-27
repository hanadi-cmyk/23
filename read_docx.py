import zipfile
import xml.etree.ElementTree as ET
import os

docx_path = r"c:\Users\LTC\Desktop\Pro\ملف التحليل اخر شي.docx"
output_path = r"c:\Users\LTC\Desktop\Pro\محتوى_التحليل.txt"

if not os.path.exists(docx_path):
    print("File not found")
    exit(1)

with zipfile.ZipFile(docx_path) as z:
    xml_content = z.read("word/document.xml")
    tree = ET.fromstring(xml_content)
    
    paragraphs = []
    for p in tree.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"):
        texts = [node.text for node in p.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t") if node.text]
        if texts:
            paragraphs.append("".join(texts))

with open(output_path, "w", encoding="utf-8") as f:
    f.write("\n".join(paragraphs))

print(f"Extracted {len(paragraphs)} paragraphs to محتوى_التحليل.txt successfully.")
