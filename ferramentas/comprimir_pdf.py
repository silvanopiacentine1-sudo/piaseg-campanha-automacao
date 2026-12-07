import sys, io, zlib
from pypdf import PdfWriter
from pypdf.generic import NameObject, NumberObject, StreamObject
from PIL import Image
src, dst, maxlado, qual = sys.argv[1], sys.argv[2], int(sys.argv[3]), int(sys.argv[4])
w = PdfWriter(clone_from=src)
feitos = set()

def jpeg(im):
    b = io.BytesIO(); im.save(b, 'JPEG', quality=qual, optimize=True); return b.getvalue()

fila = []
for page in w.pages:
    for img in page.images:
        ref = img.indirect_reference
        if ref.idnum in feitos:
            continue
        feitos.add(ref.idnum)
        fila.append((ref, img.image))
for ref, im in fila:
    if True:
        if max(im.size) > maxlado:
            im = im.copy(); im.thumbnail((maxlado, maxlado), Image.LANCZOS)
        rgba = im.convert('RGBA')
        alpha = rgba.getchannel('A')
        obj = ref.get_object()
        for k in ('/DecodeParms', '/SMask', '/Mask', '/Decode', '/SMaskInData'):
            if k in obj: del obj[k]
        obj._data = jpeg(rgba.convert('RGB'))
        obj[NameObject('/Filter')] = NameObject('/DCTDecode')
        obj[NameObject('/ColorSpace')] = NameObject('/DeviceRGB')
        obj[NameObject('/BitsPerComponent')] = NumberObject(8)
        obj[NameObject('/Width')] = NumberObject(rgba.width)
        obj[NameObject('/Height')] = NumberObject(rgba.height)
        if alpha.getextrema() != (255, 255):   # tem transparência: máscara separada (Flate, sem perda)
            m = StreamObject()
            m._data = zlib.compress(alpha.tobytes(), 9)
            m.update({NameObject('/Type'): NameObject('/XObject'), NameObject('/Subtype'): NameObject('/Image'),
                      NameObject('/Width'): NumberObject(rgba.width), NameObject('/Height'): NumberObject(rgba.height),
                      NameObject('/ColorSpace'): NameObject('/DeviceGray'), NameObject('/BitsPerComponent'): NumberObject(8),
                      NameObject('/Filter'): NameObject('/FlateDecode')})
            obj[NameObject('/SMask')] = w._add_object(m)
w.compress_identical_objects(remove_identicals=True, remove_orphans=True)
for p in w.pages:
    p.compress_content_streams()
w.write(dst)
