"""One-time: builds template/shorter_notice.docx (ONE consent letter with {{tokens}}) from
template/originals/shorter_notice.docx (the CA's sample with two letters).   Run: python build_shorter.py"""
import docx
from docx_core import set_paragraph_text, para_text

d = docx.Document("template/originals/shorter_notice.docx")
P = d.paragraphs
body = d.element.body
# the second letter (paragraphs 23-38) is the pattern; tokens replace the sample words
set_paragraph_text(P[25], "{{company}}")
set_paragraph_text(P[26], "{{address}}")
set_paragraph_text(P[28], "I, {{sh_name}}, holding {{sh_shares}} ({{sh_words}}) {{share_class}} Shares of Rs. {{face_value}} each in the company, "
                          "hereby give consent, pursuant to section 101(1) of the Companies Act, 2013 to hold the Annual General Meeting of the Company on {{agm_long}} at shorter notice.")
set_paragraph_text(P[34], "{{sh_name}}")
set_paragraph_text(P[35], "{{address}}")
set_paragraph_text(P[37], "Date: {{sign_date}}")
set_paragraph_text(P[38], "Place: {{sign_place}}")
from docx.shared import Pt
P[23].paragraph_format.space_before = Pt(22)     # clear gap under the page-header heading
for p in P[:23]:                      # drop the first sample letter (its heading lives in the page header)
    body.remove(p._p)
# The heading was a floating text box in the page header (renders badly in browser previews and overlaps the letter).
# Make it ordinary centred paragraphs at the top of the letter and drop the headers.
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
sect = body.sectPr
for hr in sect.findall(qn("w:headerReference")):
    d.part.drop_rel(hr.get(qn("r:id")))
    sect.remove(hr)
first = body[0]
for k, txt in enumerate(("The Companies Act, 2013", "Consent by Shareholder for shorter notice", "[Pursuant to Section 101(1)]")):
    p = d.add_paragraph(txt, style="Body Text")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    if k == 1:
        p.runs[0].bold = True
    first.addprevious(p._p)
d.save("template/shorter_notice.docx")
print([para_text(p)[:60] for p in docx.Document("template/shorter_notice.docx").paragraphs])
