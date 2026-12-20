"""Build the GitHub Pages folder (docs/) from this project.
Run:  python make_pages.py
- copies only the files the app needs
- INCLUDES the map-library pictures (user approved publishing them publicly) and the real map-library.js
- keeps firebase-config.js empty (each device pastes its own config in Settings)
"""
import os, re, shutil

SRC = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(SRC, 'docs')
FILES = ['index.html', 'classic.css', 'modern.css', 'app.js', 'db.js', 'sync.js', 'xlsx-builder.js', 'xlsx-builder-original.js', 'template.js', 'template-original.js',
         'seed-places.js', 'map-library.js', 'firebase-config.js', 'manifest.json', 'sw.js', 'icon-180.png', 'icon-192.png', 'icon-512.png']

# thumbnails for the library picker (small, fast on slow internet) - generated for any picture that has none
try:
    from PIL import Image
    TH = os.path.join(SRC, 'map-library', 'thumbs'); os.makedirs(TH, exist_ok=True)
    for f in os.listdir(os.path.join(SRC, 'map-library')):
        s = os.path.join(SRC, 'map-library', f)
        if os.path.isfile(s) and f.lower().endswith(('.jpg', '.jpeg', '.png', '.webp')) and not os.path.exists(os.path.join(TH, f)):
            im = Image.open(s).convert('RGB'); im.thumbnail((260, 560)); im.save(os.path.join(TH, f), 'JPEG', quality=70)
except ImportError:
    print('Pillow missing - thumbnails skipped')
os.makedirs(OUT, exist_ok=True)
for name in os.listdir(OUT):                                  # clear the contents (not the folder itself - it may be open in a terminal/editor)
    p = os.path.join(OUT, name)
    shutil.rmtree(p) if os.path.isdir(p) else os.remove(p)
for f in FILES:
    shutil.copy2(os.path.join(SRC, f), os.path.join(OUT, f))

shutil.copytree(os.path.join(SRC, 'map-library'), os.path.join(OUT, 'map-library'))
open(os.path.join(OUT, '.nojekyll'), 'w').close()

v = re.search(r"const V = '([^']+)'", open(os.path.join(OUT, 'sw.js'), encoding='utf8').read())
size = sum(os.path.getsize(os.path.join(dp, f)) for dp, _, fs in os.walk(OUT) for f in fs)
print(f'docs/ ready: {sum(len(fs) for _, _, fs in os.walk(OUT))} files, {size/1024/1024:.2f} MB, cache {v.group(1) if v else "?"}')
