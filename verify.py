"""Check the Windows output bytes, retained pages, text objects and rasterized Korean title."""
import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import pypdfium2 as pdfium
from PIL import Image, ImageChops, ImageStat
from pypdf import PdfReader

root=Path(__file__).resolve().parent
out=root/"results"
before="워크숍 운영안"
after="워크숍 결과표"
ns={"p":"http://schemas.openxmlformats.org/presentationml/2006/main","a":"http://schemas.openxmlformats.org/drawingml/2006/main"}


def render(path,page=0):
    pdf=pdfium.PdfDocument(path)
    sheet=pdf[page]
    bitmap=sheet.render(scale=2)
    image=bitmap.to_pil().convert("RGB").copy()
    bitmap.close()
    sheet.close()
    pdf.close()
    return image


def texts(path):
    with ZipFile(path) as deck:
        assert deck.testzip() is None
        presentation=ET.fromstring(deck.read("ppt/presentation.xml"))
        assert len(presentation.findall(".//p:sldId",ns))==2
        slides=[]
        for index in range(1,3):
            doc=ET.fromstring(deck.read(f"ppt/slides/slide{index}.xml"))
            assert doc.findall(".//p:pic",ns)
            slides.append(["".join(shape.itertext()).strip() for shape in doc.findall(".//a:t",ns)])
    return slides


def region(im):
    w,h=im.size
    return im.crop((int(.048*w),int(.113*h),int(.51*w),int(.222*h))).resize((600,105))


def white_pixels(image):
    return sum(min(pixel)>180 for pixel in image.convert("RGB").getdata())


def main():
    original=root/"fixtures/workshop.pdf"
    saved=out/"saved.pdf"
    assert len(PdfReader(original).pages)==4 and len(PdfReader(saved).pages)==2
    for old,new in ((0,0),(2,1)):
        source=render(original,old)
        edit=render(saved,new)
        assert source.size==edit.size
        delta=ImageStat.Stat(ImageChops.difference(source,edit)).mean
        assert max(delta)<1.5, (old,new,delta)
        edit.save(out/f"saved-page-{new+1}.png")
    pre=texts(out/"editable.pptx")
    post=texts(out/"edited-in-office.pptx")
    assert before in pre[0] and after not in pre[0]
    assert after in post[0] and before not in post[0]
    assert "오전 프로그램" in pre[0] and "오전 프로그램" in post[0]
    assert not "".join(pre[1]).strip() and not "".join(post[1]).strip()
    office=json.loads((out/"office.json").read_text(encoding="utf-8"))
    if office["application"]=="LibreOffice Impress":
        for label in ("before","after"):
            pdf=out/f"office-{label}.pdf"
            text=PdfReader(pdf).pages[0].extract_text()
            assert (before if label=="before" else after) in text, text[:180]
            render(pdf).save(out/f"office-{label}.png")
        render(out/"office-after.pdf",1).save(out/"office-scan.png")
    with Image.open(out/"office-before.png") as old, Image.open(out/"office-after.png") as new:
        rows=[region(old),region(new)]
        count=[white_pixels(row) for row in rows]
        changed=sum(d>40 for d in ImageChops.difference(*rows).convert("L").getdata())
        assert min(count)>300 and changed>110,(count,changed)
        panel=Image.new("RGB",(600,210),"white")
        for i,row in enumerate(rows):panel.paste(row,(0,i*105))
        panel.save(out/"korean-title-before-after.png")
    report={"original_pages":4,"deleted":[2,4],"saved_pages":2,"converted_slides":2,
            "office":office,"native_text_before":before,"native_text_after":after,
            "title_ink_pixels":count,"changed_title_pixels":changed}
    (out/"verification.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps(report,ensure_ascii=False,indent=2))


if __name__=="__main__":
    main()
