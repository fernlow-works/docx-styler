"""Checks Word captions in an exported .docx and in its LibreOffice PDF.
Usage: verify_captions.py file.docx file.pdf '<json>'. JSON: seq (list of "Figure"/"Table" labels in order),
texts (caption paragraph texts in order), pdf (strings that must appear in the PDF text, in order).
Prints JSON, exits 1 on failure."""
import json, re, subprocess, sys, zipfile
import docx

path, pdf, want = sys.argv[1], sys.argv[2], json.loads(sys.argv[3])
d = docx.Document(path)
with zipfile.ZipFile(path) as z:
    doc_xml = z.read("word/document.xml").decode()
seq = re.findall(r'w:instr="\s*SEQ (\w+) \\\* ARABIC', doc_xml)
# python-docx leaves out the text inside simple fields, so read the Caption paragraphs from the XML (cached numbers included).
texts = []
for para in re.findall(r"<w:p>(.*?)</w:p>", doc_xml, re.S):
    if '<w:pStyle w:val="Caption"/>' in para:
        texts.append("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", para)))
styled = [p.text for p in d.paragraphs if p.style.style_id == "Caption"]
pdf_text = subprocess.run(["pdftotext", "-layout", pdf, "-"], capture_output=True, text=True).stdout
flat = re.sub(r"\s+", " ", pdf_text)
pos, in_order = 0, True
for s in want["pdf"]:
    i = flat.find(s, pos)
    if i < 0:
        in_order = False
        break
    pos = i + len(s)
checks = {
    "seq_fields_in_order": seq == want["seq"],
    "caption_style_paragraphs": texts == want["texts"] and len(styled) == len(texts),
    "pdf_shows_numbered_captions_in_order": in_order,
    "plain_sentence_kept": "plain" not in want or want["plain"] in flat,
}
print(json.dumps({"file": path, "seq": seq, "texts": texts, "checks": checks}))
sys.exit(0 if all(checks.values()) else 1)
