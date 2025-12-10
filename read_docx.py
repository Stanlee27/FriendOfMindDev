import sys
try:
    from docx import Document
    doc = Document('TESTTEST.docx')
    for para in doc.paragraphs:
        print(para.text)
except ImportError:
    print("python-docx not installed. Trying alternative method...")
    import zipfile
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile('TESTTEST.docx', 'r') as zip_ref:
        xml_content = zip_ref.read('word/document.xml')
        root = ET.fromstring(xml_content)
        for text_elem in root.iter():
            if text_elem.text:
                print(text_elem.text)



