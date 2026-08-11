"""Convert each image in invoices/ to its own PDF, then merge all into invoices_image.pdf."""
import glob
import os
from PIL import Image
from pypdf import PdfWriter, PdfReader

IMG_DIR = "invoices"
SINGLES_DIR = os.path.join(IMG_DIR, "pdf_singles")
MERGED = "invoices_image.pdf"

exts = (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff")
images = sorted(
    f for f in glob.glob(os.path.join(IMG_DIR, "*"))
    if os.path.splitext(f)[1].lower() in exts
)
print(f"Found {len(images)} images")

os.makedirs(SINGLES_DIR, exist_ok=True)

singles = []
for i, img_path in enumerate(images, 1):
    with Image.open(img_path) as im:
        im.load()
        # RGB, keep original resolution (pixels -> points at 72 dpi)
        page = im.convert("RGB")
        # EXIF orientation handling
        try:
            from PIL import ImageOps
            page = ImageOps.exif_transpose(page)
        except Exception:
            pass
        pdf_path = os.path.join(SINGLES_DIR, f"{i:03d}.pdf")
        page.save(pdf_path, "PDF", resolution=72.0)
        singles.append(pdf_path)
        print(f"  [{i}/{len(images)}] {os.path.basename(img_path)} -> {pdf_path} "
              f"({page.size[0]}x{page.size[1]})")

# Merge in order
writer = PdfWriter()
for pdf_path in singles:
    reader = PdfReader(pdf_path)
    for p in reader.pages:
        writer.add_page(p)
    print(f"  merged {os.path.basename(pdf_path)} ({len(reader.pages)} page(s))")

with open(MERGED, "wb") as out:
    writer.write(out)

print(f"\nDone: {len(images)} images -> {MERGED} with {len(writer.pages)} pages")
print(f"Size: {os.path.getsize(MERGED):,} bytes")
