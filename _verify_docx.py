from pathlib import Path
from docx import Document
out = Path(r"\\researchfiles.coe.drexel.edu\data\BIOMED IRC\Research\Arjun, Sharma\AYE I stuff\rip up the text\testpaper\Catchemall")
for p in sorted(out.glob("*_start_to_conclusion.docx")):
    d = Document(str(p))
    paras = [x.text.strip() for x in d.paragraphs if x.text.strip()]
    print("=" * 70)
    print(p.name)
    print("FIRST 8:")
    for t in paras[:8]:
        print(" -", t[:220])
    print("LAST 5:")
    for t in paras[-5:]:
        print(" -", t[:220])
