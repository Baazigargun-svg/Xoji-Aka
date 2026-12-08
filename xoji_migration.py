"""Non-destructive, fail-closed migration of the existing factory SQLite DB."""
import os
import sqlite3
from pathlib import Path
import tempfile

REQUIRED = {
    "shops": {"id", "name", "debt"},
    "orders": {"id", "shop_name", "total_sum", "status", "date"},
    "products": {"id", "name", "stock"},
    "users": {"tg_id", "role"},
}

def open_readonly(path):
    return sqlite3.connect(Path(path).resolve().as_uri()+"?mode=ro", uri=True, timeout=30)

def verify_snapshot(path):
    if not Path(path).is_file() or not Path(path).stat().st_size:
        raise RuntimeError("DB mavjud emas yoki bo‘sh: "+str(path))
    with open_readonly(path) as c:
        if c.execute("PRAGMA integrity_check").fetchone()[0]!="ok":
            raise RuntimeError("SQLite integrity_check xatosi")
        for table, required in REQUIRED.items():
            cols={r[1] for r in c.execute('PRAGMA table_info("'+table+'")')}
            if not required.issubset(cols):
                raise RuntimeError("Mos kelmaydigan DB: "+table+" / "+",".join(sorted(required-cols)))
        result={}
        for (table,) in c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"):
            result[table]=c.execute('SELECT COUNT(*) FROM "'+table.replace('"','""')+'"').fetchone()[0]
        return result

def copy_legacy_snapshot(source, target):
    source, target=Path(source).resolve(),Path(target).resolve()
    if source==target or target.exists():
        raise FileExistsError("Manba va nishon alohida bo‘lishi shart. Mavjud DB ustidan yozilmaydi.")
    verify_snapshot(source)
    target.parent.mkdir(parents=True,exist_ok=True)
    fd,tmp=tempfile.mkstemp(prefix=".migration-",suffix=".db",dir=target.parent)
    os.close(fd)
    try:
        with open_readonly(source) as src, sqlite3.connect(tmp) as out:
            src.backup(out)
        verify_snapshot(tmp)
        # Atomically install only if target still does not exist.
        os.link(tmp,target)
    finally:
        os.unlink(tmp)
    return verify_snapshot(target)

if __name__=="__main__":
    import argparse,json
    parser=argparse.ArgumentParser(description="Xoji Aka SQLite tekshiruvi (faqat o‘qish).")
    parser.add_argument("db")
    args=parser.parse_args()
    print(json.dumps(verify_snapshot(args.db),ensure_ascii=False,indent=2))
