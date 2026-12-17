"""Render component previews to PNG with headless Edge.

Usage: python tools/fd_preview.py [ComponentName ...]   -> %TEMP%/fd_shots/shots/<Name>.png
M maps the artifact's /_blob/ ids to local files in field-deck/images/themes (add new theme ids here).
"""
import json, os, re, sys, glob, subprocess
M={'4d626ac4215e03b68980260fb004a6f4': 'general-cover', 'c543e79f90514aac3bb85b98dc19f477': 'general-agenda', 'f53e899ad7222ca94fa0b2c75cb0e354': 'general-divider', '58e910b89ede3da8ec596c5c4dfaf03a': 'road-cover', '76fa310d034ef18dc1ea8a0c2e05f9cd': 'road-agenda', '20055b7fa1f627e4b67dd3840229240a': 'road-divider', '7f347822cf4f721b3a4e2cf051469c75': 'estate-cover', '56888163ac03056535c6e941c33f9c09': 'estate-agenda', '28deca67d100cb6098a5d3e3a2f7188f': 'estate-divider', '8b32d6e070ae7a145328656fe7614a32': 'urban-cover', '59a962e921f583f80e0b3a609df1755f': 'urban-agenda', 'd9d2f86258f849c0b94e0d51a314502e': 'urban-divider', 'b3553e6ce8e903d4f8a8cae491033ecc': 'energy-cover', 'f3db92cd705ec3d47b4396dcb297cebd': 'energy-agenda', 'a4655759641c4f07cad0204e8d533bf1': 'energy-divider', '53f066e030d9408f5c67b51096ff2a0a': 'port-cover', '05c03fa8cc61ba3133477ce0cade2fb8': 'port-agenda', '34fe8d4a1bd594108b42134cfb0ceed3': 'port-divider', '83ac890bb8a3715abc947208388e2a08': 'water-cover', 'c5ffe792b64fc86732858b2f96b93989': 'water-agenda', 'ef35b311dd12af41d66775c5a5a3b152': 'water-divider', 'a72411a18e5c206107c120f5b72d9b57': 'rail-cover', 'b323f9e78ebe9b75fc024dc49167e5ec': 'rail-agenda', '672483dc3f8c4e4e1eee920a5cf7ebc5': 'rail-divider', '721a322bdac3f65d4faeb71c9f2d2313': 'airport-cover', '04ff2b7bfc09926ad39663a2f18ac2bb': 'airport-agenda', '5bae337a34e7eeeebd7682e22ba49395': 'airport-divider', '1ea54fcb5f685822c600262d24ba5bc1': 'river-cover', '8fbfd046befa6dc9dcd539553e5cb391': 'river-agenda', '43a9ba433c5af3421bc62a024b0cb5fe': 'river-divider', 'ed4614a0443411f7358c91d23d543f54': 'reclaim-cover', 'b60fc70a457d658cee342a89e043b0bb': 'reclaim-agenda', '178fcba90d87d18dd6d01af9bf69127f': 'reclaim-divider', 'f6ebf6a3d01370bd600a9af5ac678b51': 'tourism-cover', '4ef432ae309652306be27a921b184b27': 'tourism-agenda', '21fe20904604b2de856441f701f2777f': 'tourism-divider', 'beac22cffed68b11f601127abaf7d175': 'mountain-cover', '475152816a72b819791022c07f037168': 'mountain-agenda', 'f591fd3d163e0b9a468591263dcad81d': 'mountain-divider', 'ece3b5d60f4d9b367c61ce45bd8a3a9b': 'sports-cover', 'e260d7035e16eaba25be2e987b06db3f': 'sports-agenda', '863cb5d7bfad2f1422facd34886ebb38': 'sports-divider', 'f87dc9bba5a54d470ca6467ea340d411': 'waste-cover', '24004b61603d5c67729caac7fd0852bf': 'waste-agenda', '2b087da16d3e00371b114cd52abd9209': 'waste-divider', 'dfe44abfa6e805c062d8547657860152': 'defense-cover', '5dcee0fa6c105893ebd57b2a23742f9b': 'defense-agenda', '82da31a1cc12a42da495a7df82739057': 'defense-divider', 'f631763485e22fe39e77d226e59be32e': 'quarry-cover', 'a90fa8fc5b659c24600fec183dfbfcb2': 'quarry-agenda', '8e48432a079c7bf4c9d877718be54b4c': 'quarry-divider'}
from pathlib import Path
P = str(Path(__file__).resolve().parent.parent).replace("\\", "/")
import tempfile
SHOTS = Path(tempfile.gettempdir()) / "fd_shots"; (SHOTS / "shots").mkdir(parents=True, exist_ok=True); os.chdir(SHOTS)   # no spaces in file:// urls
TH = Path(__file__).resolve().parents[2] / "images" / "themes"
import shutil
for f in TH.glob("*.jpg"): shutil.copy(f, SHOTS / "shots" / f.name)   # blob urls -> local theme jpgs
T=json.load(open(P+"/tokens.json",encoding="utf-8"))
def val(v): return re.sub(r"\{([^}]+)\}", r"var(--\1)", v)
th=[t["id"] for t in T["color"]["themes"]]
blocks={i:[] for i in th}
for t in T["color"]["tokens"]+T["shadow"]["tokens"]:
    v=t["value"]
    if isinstance(v,str): blocks[th[0]].append(f"--{t['name']}:{val(v)};")
    else:
        for i in th:
            if i in v: blocks[i].append(f"--{t['name']}:{val(v[i])};")
            elif i!=th[0] and "{" in str(v.get(th[0],"")): pass
css=f":root,[data-theme=\"light\"]{{{''.join(blocks['light'])}}}\n[data-theme=\"dark\"]{{{''.join(blocks['dark'])}}}\n:root{{"
for fam in ["spacing","radius","slide"]:
    for t in T[fam]["tokens"]: css+=f"--{t['name']}:{t['value']};"
for k,v in T["type"]["families"].items(): css+=f"--font-{k}:{v};"
css+="}\n"
for f in T["type"]["fonts"]:
    css+=f"@font-face{{font-family:'{f['family']}';src:url('file:///{P}/{f['file']}');font-weight:{f['weight']};}}\n"
open("tokens.css","w",encoding="utf-8").write(css)
bcss=open(P+"/components/bundle.css",encoding="utf-8").read()
edge=r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"
os.makedirs("shots",exist_ok=True)
names=sys.argv[1:] or [os.path.basename(os.path.dirname(p)) for p in glob.glob(P+"/components/*/preview.html")]
for n in names:
    h=open(f"{P}/components/{n}/preview.html",encoding="utf-8").read()
    h=h.replace("<head>","<head><style>"+css+bcss+"</style>",1).replace("<html lang=\"ko\">","<html lang=\"ko\" data-theme=\"light\">")
    for k,v in M.items(): h=h.replace("/_blob/"+k, v+".jpg")
    fn=os.path.abspath(f"shots/{n}.html"); open(fn,"w",encoding="utf-8").write(h)
    m=re.search(r"height=(\d+)",h); hh=int(m.group(1)) if m else 720
    subprocess.run([edge,"--headless","--disable-gpu","--hide-scrollbars","--allow-file-access-from-files",f"--screenshot={os.path.abspath('shots/'+n+'.png')}",f"--window-size=1280,{hh}","file:///"+fn.replace("\\","/")],capture_output=True,timeout=60)
    print(n)
