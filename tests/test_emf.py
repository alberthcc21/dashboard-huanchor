"""emf_a_png: recupera el mapa de bits de un EMF mínimo de 2x1 px. Uso: python tests/test_emf.py"""
import io, struct, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'scripts'))
from PIL import Image
from build import emf_a_png

pix = bytes([0, 0, 255, 0, 255, 0, 0, 0])  # rojo y azul en BGRX
cab = struct.pack('<IiiHHIIiiII', 40, 2, 1, 1, 32, 0, len(pix), 0, 0, 0, 0)
reg = struct.pack('<II', 81, 80 + len(cab) + len(pix)) + bytes(40) + struct.pack('<4I', 80, 40, 120, len(pix)) + bytes(16) + cab + pix
im = Image.open(io.BytesIO(emf_a_png(struct.pack('<II', 1, 8) + reg)))
assert (im.size, im.getpixel((0, 0)), im.getpixel((1, 0))) == ((2, 1), (255, 0, 0), (0, 0, 255))
assert emf_a_png(struct.pack('<II', 14, 20) + bytes(12)) is None
print('ok')
