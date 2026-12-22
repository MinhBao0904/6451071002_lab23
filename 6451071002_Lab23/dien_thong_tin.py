import glob, sys
from docx import Document
from docx.oxml.ns import qn
if len(sys.argv) != 3:
    sys.exit('Cách dùng: python dien_thong_tin.py "Họ Tên" "Lớp"')
ten, lop = sys.argv[1], sys.argv[2]
for f in glob.glob("*.ipynb") + ["README.md"]:
    s = open(f, encoding="utf-8").read().replace("<Họ tên>", ten)
    open(f, "w", encoding="utf-8").write(s)
for f in glob.glob("*.docx"):
    d = Document(f)
    for t in d.element.body.iter(qn("w:p")):
        runs = list(t.iter(qn("w:t")))
        s = "".join(x.text or "" for x in runs)
        moi = s.replace("<Họ tên sinh viên>", ten).replace("<Họ tên>", ten).replace("<MSSV>", "6451071002").replace("<Lớp>", lop)
        if moi != s and ("Họ tên" in s or "<Lớp>" in s):
            runs[0].text = moi
            for x in runs[1:]: x.text = ""
    d.save(f)
print("Đã điền:", ten, "-", lop)
