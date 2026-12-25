"""python3 pack.py <file>: the search data in one compressed file."""
import gzip, json, sys
from pathlib import Path
out = Path(sys.argv[1]); out.parent.mkdir(parents=True, exist_ok=True)
files = {n: json.loads((Path("site/data") / n).read_text("utf8")) for n in ("index.json", "items.json")}
if len(files["items.json"]) < 50000: sys.exit("too few products")
out.write_bytes(gzip.compress(json.dumps(files, ensure_ascii=False, separators=(",", ":")).encode(), 9, mtime=0))
