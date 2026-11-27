"""One-off upgrade from the single-list dashboard to campaigns (FoodEscape,
Myrtos, STAKD, Teetherpop). dashboard.py runs this by itself the first time
it starts with old-style settings; afterwards it does nothing and this file
can be deleted. Backs up settings / db / target_lists to backups/ first.
"""
import json
import shutil
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

def migrate(proj, log=print):
    proj = Path(proj).resolve()
    settings_path, db_path, lists_dir = proj / "dashboard_settings.json", proj / "dashboard.db", proj / "target_lists"
    old = json.loads(settings_path.read_text(encoding="utf-8"))
    if "campaigns" in old:
        return False

    backup = proj / "backups" / f"before_campaigns_{datetime.now():%Y%m%d_%H%M%S}"
    backup.mkdir(parents=True)
    shutil.copy2(settings_path, backup)
    shutil.copytree(lists_dir, backup / "target_lists")
    src = sqlite3.connect(db_path)
    dst = sqlite3.connect(backup / "dashboard.db")
    src.backup(dst)
    dst.close()
    src.close()
    log("Backed up to", backup)

    # id, name, keyword in a message, keyword in a list-file name (lowercase)
    CAMPAIGNS = [
        ("foodescape", "FoodEscape", "food escape", "(food)"),
        ("myrtos", "Myrtos", "myrto", "myrtos"),
        ("stakd", "STAKD", "stakd", "stakd"),
        ("teetherpop", "Teetherpop", "teetherpop", "teetherpop"),
    ]
    # Teetherpop's messages had been deleted from the settings; these are the ones it used.
    TEETHERPOP = [
        "Hey there! 👋 Sophie from Bulba here. We’re teaming up with Teetherpop on a commission collab for US parents of 6–12 month olds: a free teether for your little one + 20% on every sale your video drives. Want me to send the details?",
        "Hey! Sophie from Bulba 😊 Teetherpop (the freezable, mess-free teether) is gifting a few parent creators a teether + paying 20% commission, running your video as a Meta partnership ad. Can I share more?",
        "Hi! Loved your mom content 👶 Teetherpop is looking for US parents with a 6–12 month old to try their teether (gifted) and earn 20% commission on sales. Their top affiliates earn up to $10k/month. Interested?",
    ]

    msgs = old.get("messages", [])
    via = old.get("message_accounts", [])
    files = sorted(p for p in lists_dir.glob("*.xlsx") if not p.name.startswith("~$"))
    campaigns, moved = [], {}
    for cid, name, msg_kw, file_kw in CAMPAIGNS:
        idx = [i for i, m in enumerate(msgs) if msg_kw in m.lower()]
        c_msgs = [msgs[i] for i in idx] or (TEETHERPOP if cid == "teetherpop" else [])
        c_via = [via[i] if i < len(via) else [] for i in idx] or [[] for _ in c_msgs]
        folder = lists_dir / cid
        folder.mkdir(exist_ok=True)
        lists = []
        for p in [f for f in files if file_kw in f.name.lower()]:
            shutil.move(str(p), str(folder / p.name))
            rel_old, rel_new = f"target_lists/{p.name}", f"target_lists/{cid}/{p.name}"
            moved[rel_old] = rel_new
            lists.append(rel_new)
        campaigns.append({"id": cid, "name": name, "messages": c_msgs, "message_accounts": c_via,
                          "message_enabled": [True] * len(c_msgs),  # on/off was standing in for "which campaign"
                          "per_variant": old.get("per_variant", 5), "lists": lists,
                          "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
        log(f"{name}: {len(c_msgs)} messages, lists {lists}")

    leftover = [p.name for p in lists_dir.glob("*.xlsx")]
    if leftover:
        log("Not sorted into a campaign (left in target_lists):", leftover)

    conn = sqlite3.connect(db_path)
    for table, column in (("runs", "campaign"), ("dms", "campaign"), ("runs", "plan")):
        if column not in [r[1] for r in conn.execute(f"PRAGMA table_info({table})")]:
            conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} TEXT")
    for cid, name, _, file_kw in CAMPAIGNS:
        for table in ("dms", "runs"):
            n = conn.execute(f"UPDATE {table} SET campaign=? WHERE lower(list_file) LIKE ?",
                             (cid, f"%{file_kw}%")).rowcount
            log(f"  {table}: {n} rows tagged {name}")
    # Old DMs are numbered by their place in the one shared message list (STAKD was 7-9);
    # renumber them by their text within their campaign's own list (1-3).
    for c in campaigns:
        texts = {m.strip(): i + 1 for i, m in enumerate(c["messages"])}
        for dm_id, message in conn.execute("SELECT id, message FROM dms WHERE campaign=? AND message IS NOT NULL",
                                           (c["id"],)).fetchall():
            conn.execute("UPDATE dms SET variant=? WHERE id=?", (texts.get(message.strip()), dm_id))
    for rel_old, rel_new in moved.items():
        for table in ("dms", "runs"):
            conn.execute(f"UPDATE {table} SET list_file=? WHERE list_file=?", (rel_new, rel_old))
    conn.commit()
    conn.close()

    new = {"delay": old.get("delay", 10), "headless": old.get("headless", False), "campaigns": campaigns}
    settings_path.write_text(json.dumps(new, indent=2, ensure_ascii=False), encoding="utf-8")
    log("Settings written.")
    return True


if __name__ == "__main__":
    migrate(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).parent)
