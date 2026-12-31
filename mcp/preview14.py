import sys,json,hashlib
from pathlib import Path
from edits import edit
raw=Path(sys.argv[1]).read_bytes()
updated,audit=edit(raw,json.load(sys.stdin))
print(json.dumps(dict(preview=audit,source=hashlib.sha256(raw).hexdigest(),proposed=hashlib.sha256(updated).hexdigest(),committed=False)))
