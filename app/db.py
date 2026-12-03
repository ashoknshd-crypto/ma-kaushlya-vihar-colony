import datetime
import json
import os
import sqlite3
import threading
from typing import Any, Dict, List, Optional

from . import github_sync
from .excel_sync import (
    BLOCK_ORDER,
    MASTER_EXCEL_FILENAME,
    export_flats_to_excel,
    load_workspace_excels,
    parse_excel_workbook,
    write_excel_atomic,
)

DB_LOCK = threading.Lock()
_SYNC_LOCK = threading.Lock()
_SYNC_COND = threading.Condition(_SYNC_LOCK)
_SYNC_DIRS: Dict[str, str] = {}
_SYNC_PENDING: Dict[str, Optional[str]] = {}
_SYNC_STATUS: Dict[str, Dict[str, Any]] = {}
_SYNC_WORKER_STARTED = False

EDITABLE_FIELDS = {
    "block",
    "floor",
    "sl",
    "flat_no",
    "flat_owner",
    "owner_mobile",
    "renter_family",
    "no_of_family",
    "family_mobile",
    "renter_bachelor",
    "bachelor_mobile",
    "no_of_bachelor",
    "main_by_owner",
    "main_by_renter",
    "pets",
    "car",
    "bike",
    "occupancy_type",
    "maintenance_amount",
    "maintenance_status",
    "pending_months",
    "billing_month",
    "paid_date",
    "payment_mode",
    "remarks",
}

DEFAULT_SETTINGS = {
    "society_name": "Ma Kaushlya Vihar Kamal Vihar Sec-1 Raipur",
    "colony_name": "Colony Flat & Maintenance Sheet",
    "admin_pin": "Admin@12345",
    "default_maintenance": "500",
    "current_month": datetime.date.today().strftime("%Y-%m"),
    "upi_id": "",
    "whatsapp_template": (
        "Namaste {name} ji,\n"
        "Flat *{flat_no}* (Block {block}) ka *{month}* ka maintenance *{status}* hai.\n"
        "Amount: ₹{amount} ({pending_months} month due)\n"
        "{upi_line}"
    ),
}


def get_conn(db_path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path, timeout=20, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn


def init_db(
    db_path: str,
    workspace_dir: str,
    prefer_master: bool = False,
    master_dir: Optional[str] = None,
) -> int:
    """Create tables if needed and auto-import workspace Excel files on first start."""
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS flats (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    block TEXT NOT NULL,
                    floor INTEGER NOT NULL DEFAULT 1,
                    sl INTEGER NOT NULL DEFAULT 0,
                    flat_no TEXT NOT NULL UNIQUE,
                    flat_owner TEXT NOT NULL DEFAULT '',
                    owner_mobile TEXT NOT NULL DEFAULT '',
                    renter_family TEXT NOT NULL DEFAULT '',
                    no_of_family INTEGER NOT NULL DEFAULT 0,
                    family_mobile TEXT NOT NULL DEFAULT '',
                    renter_bachelor TEXT NOT NULL DEFAULT '',
                    bachelor_mobile TEXT NOT NULL DEFAULT '',
                    no_of_bachelor INTEGER NOT NULL DEFAULT 0,
                    main_by_owner TEXT NOT NULL DEFAULT '',
                    main_by_renter TEXT NOT NULL DEFAULT '',
                    pets TEXT NOT NULL DEFAULT '',
                    car TEXT NOT NULL DEFAULT '',
                    bike TEXT NOT NULL DEFAULT '',
                    occupancy_type TEXT NOT NULL DEFAULT 'OWNER',
                    maintenance_amount INTEGER NOT NULL DEFAULT 500,
                    maintenance_status TEXT NOT NULL DEFAULT 'PENDING',
                    pending_months INTEGER NOT NULL DEFAULT 0,
                    billing_month TEXT NOT NULL DEFAULT '',
                    paid_date TEXT NOT NULL DEFAULT '',
                    payment_mode TEXT NOT NULL DEFAULT '',
                    remarks TEXT NOT NULL DEFAULT '',
                    updated_at TEXT NOT NULL DEFAULT ''
                );

                CREATE INDEX IF NOT EXISTS idx_flats_block ON flats(block);
                CREATE INDEX IF NOT EXISTS idx_flats_status ON flats(maintenance_status);

                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS audit_log (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    flat_no TEXT NOT NULL,
                    field_name TEXT NOT NULL,
                    old_value TEXT NOT NULL DEFAULT '',
                    new_value TEXT NOT NULL DEFAULT '',
                    changed_at TEXT NOT NULL
                );
                """
            )

            for k, v in DEFAULT_SETTINGS.items():
                conn.execute(
                    "INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)",
                    (k, v),
                )

            # Migrate old default WhatsApp template that included Live Colony Sheet link
            old_tpl_row = conn.execute(
                "SELECT value FROM settings WHERE key='whatsapp_template'"
            ).fetchone()
            if old_tpl_row and "Live Colony Sheet: {link}" in old_tpl_row["value"]:
                conn.execute(
                    "UPDATE settings SET value = ? WHERE key='whatsapp_template'",
                    (DEFAULT_SETTINGS["whatsapp_template"],),
                )

            # Migrate old default numeric PIN (1234) to new default admin password
            old_pin_row = conn.execute(
                "SELECT value FROM settings WHERE key='admin_pin'"
            ).fetchone()
            if old_pin_row and old_pin_row["value"] == "1234":
                conn.execute(
                    "UPDATE settings SET value = ? WHERE key='admin_pin'",
                    (DEFAULT_SETTINGS["admin_pin"],),
                )

            # Restore synced cloud settings snapshot if present (e.g. Render restart)
            if prefer_master:
                s_dir = master_dir or workspace_dir
                s_path = os.path.join(s_dir, github_sync.SETTINGS_FILENAME)
                if os.path.isfile(s_path):
                    try:
                        with open(s_path, "r", encoding="utf-8") as sf:
                            saved_settings = json.load(sf)
                        for k, v in saved_settings.items():
                            if k in DEFAULT_SETTINGS and v is not None:
                                conn.execute(
                                    "INSERT INTO settings (key, value) VALUES (?, ?) "
                                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                                    (k, str(v)),
                                )
                    except Exception:
                        pass
            conn.commit()

            count = conn.execute("SELECT COUNT(*) FROM flats").fetchone()[0]
            if count == 0:
                default_amt = int(
                    conn.execute(
                        "SELECT value FROM settings WHERE key='default_maintenance'"
                    ).fetchone()[0]
                )
                cur_month = conn.execute(
                    "SELECT value FROM settings WHERE key='current_month'"
                ).fetchone()[0]
                search_dirs = [master_dir, workspace_dir] if master_dir else [workspace_dir]
                master_path = ""
                for d in search_dirs:
                    cand = os.path.join(d, MASTER_EXCEL_FILENAME)
                    if os.path.isfile(cand):
                        master_path = cand
                        break
                if prefer_master and master_path:
                    records = parse_excel_workbook(
                        master_path, default_amount=default_amt, billing_month=cur_month
                    )
                else:
                    records = load_workspace_excels(
                        workspace_dir, default_amount=default_amt, billing_month=cur_month
                    )
                if records:
                    _upsert_records_locked(conn, records, preserve_maintenance=False)
                    conn.commit()
                    count = len(records)
            return count
        finally:
            conn.close()


def _now_iso() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _upsert_records_locked(
    conn: sqlite3.Connection,
    records: List[Dict[str, Any]],
    preserve_maintenance: bool = True,
) -> Dict[str, int]:
    inserted = 0
    updated = 0
    now = _now_iso()

    for rec in records:
        flat_no = str(rec["flat_no"]).strip().upper()
        existing = conn.execute("SELECT * FROM flats WHERE flat_no = ?", (flat_no,)).fetchone()
        if existing is None:
            conn.execute(
                """
                INSERT INTO flats (
                    block, floor, sl, flat_no, flat_owner, owner_mobile,
                    renter_family, no_of_family, family_mobile,
                    renter_bachelor, bachelor_mobile, no_of_bachelor,
                    main_by_owner, main_by_renter, pets, car, bike,
                    occupancy_type, maintenance_amount, maintenance_status,
                    pending_months, billing_month, paid_date, payment_mode,
                    remarks, updated_at
                ) VALUES (
                    :block, :floor, :sl, :flat_no, :flat_owner, :owner_mobile,
                    :renter_family, :no_of_family, :family_mobile,
                    :renter_bachelor, :bachelor_mobile, :no_of_bachelor,
                    :main_by_owner, :main_by_renter, :pets, :car, :bike,
                    :occupancy_type, :maintenance_amount, :maintenance_status,
                    :pending_months, :billing_month, :paid_date, :payment_mode,
                    :remarks, :updated_at
                )
                """,
                {**rec, "flat_no": flat_no, "updated_at": now},
            )
            inserted += 1
        else:
            update_data = dict(rec)
            update_data["flat_no"] = flat_no
            update_data["updated_at"] = now
            if preserve_maintenance:
                for mkey in (
                    "maintenance_amount",
                    "maintenance_status",
                    "pending_months",
                    "billing_month",
                    "paid_date",
                    "payment_mode",
                ):
                    update_data[mkey] = existing[mkey]
                if existing["remarks"] and not rec.get("remarks"):
                    update_data["remarks"] = existing["remarks"]

            conn.execute(
                """
                UPDATE flats SET
                    block = :block,
                    floor = :floor,
                    sl = :sl,
                    flat_owner = :flat_owner,
                    owner_mobile = :owner_mobile,
                    renter_family = :renter_family,
                    no_of_family = :no_of_family,
                    family_mobile = :family_mobile,
                    renter_bachelor = :renter_bachelor,
                    bachelor_mobile = :bachelor_mobile,
                    no_of_bachelor = :no_of_bachelor,
                    main_by_owner = :main_by_owner,
                    main_by_renter = :main_by_renter,
                    pets = :pets,
                    car = :car,
                    bike = :bike,
                    occupancy_type = :occupancy_type,
                    maintenance_amount = :maintenance_amount,
                    maintenance_status = :maintenance_status,
                    pending_months = :pending_months,
                    billing_month = :billing_month,
                    paid_date = :paid_date,
                    payment_mode = :payment_mode,
                    remarks = :remarks,
                    updated_at = :updated_at
                WHERE flat_no = :flat_no
                """,
                update_data,
            )
            updated += 1
    return {"inserted": inserted, "updated": updated}


def upsert_flats(
    db_path: str, records: List[Dict[str, Any]], preserve_maintenance: bool = True
) -> Dict[str, int]:
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            res = _upsert_records_locked(conn, records, preserve_maintenance=preserve_maintenance)
            conn.commit()
        finally:
            conn.close()
    _schedule_excel_sync(db_path, None)
    return res


def get_settings(db_path: str, include_pin: bool = False) -> Dict[str, str]:
    conn = get_conn(db_path)
    try:
        rows = conn.execute("SELECT key, value FROM settings").fetchall()
        data = {r["key"]: r["value"] for r in rows}
        if not include_pin:
            data.pop("admin_pin", None)
        return data
    finally:
        conn.close()


def verify_pin(db_path: str, pin: str) -> bool:
    conn = get_conn(db_path)
    try:
        row = conn.execute("SELECT value FROM settings WHERE key='admin_pin'").fetchone()
        expected = row["value"] if row else DEFAULT_SETTINGS["admin_pin"]
        return str(pin).strip() == str(expected).strip()
    finally:
        conn.close()


def update_settings(db_path: str, updates: Dict[str, Any]) -> Dict[str, str]:
    allowed = set(DEFAULT_SETTINGS.keys())
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            for k, v in updates.items():
                if k in allowed and v is not None:
                    val = str(v).strip()
                    if k == "admin_pin" and len(val) < 4:
                        raise ValueError("Admin password must be at least 4 characters.")
                    conn.execute(
                        "INSERT INTO settings (key, value) VALUES (?, ?) "
                        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                        (k, val),
                    )
            conn.commit()
            rows = conn.execute("SELECT key, value FROM settings").fetchall()
            res = {r["key"]: r["value"] for r in rows}
            res.pop("admin_pin", None)
        finally:
            conn.close()
    _schedule_excel_sync(db_path, None)
    return res


def list_flats(db_path: str, block: str = "ALL") -> List[Dict[str, Any]]:
    conn = get_conn(db_path)
    try:
        if block and block.upper() != "ALL":
            rows = conn.execute(
                "SELECT * FROM flats WHERE block = ? ORDER BY floor ASC, sl ASC, flat_no ASC",
                (block.upper(),),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM flats ORDER BY block ASC, floor ASC, sl ASC, flat_no ASC"
            ).fetchall()
        order_idx = {b: i for i, b in enumerate(BLOCK_ORDER)}
        items = [dict(r) for r in rows]
        items.sort(key=lambda x: (order_idx.get(x["block"], 99), x["floor"], x["sl"], x["flat_no"]))
        return items
    finally:
        conn.close()


def get_block_summaries(db_path: str) -> Dict[str, Any]:
    flats = list_flats(db_path, "ALL")
    blocks: Dict[str, Dict[str, Any]] = {}

    def empty_stat() -> Dict[str, Any]:
        return {
            "total": 0,
            "occupied": 0,
            "vacant": 0,
            "owner": 0,
            "renter_family": 0,
            "bachelor": 0,
            "pending_info": 0,
            "maint_paid_count": 0,
            "maint_pending_count": 0,
            "maint_exempt_count": 0,
            "collected_amount": 0,
            "pending_amount": 0,
        }

    overall = empty_stat()

    for f in flats:
        blk = f["block"]
        if blk not in blocks:
            blocks[blk] = empty_stat()
        for target in (overall, blocks[blk]):
            target["total"] += 1
            occ = f["occupancy_type"]
            if occ == "VACANT":
                target["vacant"] += 1
            else:
                target["occupied"] += 1
                if occ == "OWNER":
                    target["owner"] += 1
                elif occ == "RENTER_FAMILY":
                    target["renter_family"] += 1
                elif occ == "BACHELOR":
                    target["bachelor"] += 1
                else:
                    target["pending_info"] += 1

            st = f["maintenance_status"]
            amt = int(f["maintenance_amount"] or 0)
            pm = max(1, int(f["pending_months"] or 1))
            if st == "PAID":
                target["maint_paid_count"] += 1
                target["collected_amount"] += amt
            elif st == "PENDING":
                target["maint_pending_count"] += 1
                target["pending_amount"] += amt * pm
            else:
                target["maint_exempt_count"] += 1

    ordered = [{"block": b, **blocks[b]} for b in BLOCK_ORDER if b in blocks]
    for b in sorted(blocks.keys()):
        if b not in BLOCK_ORDER:
            ordered.append({"block": b, **blocks[b]})
    return {"overall": overall, "blocks": ordered}


def update_flat(db_path: str, flat_id: int, updates: Dict[str, Any]) -> Dict[str, Any]:
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            existing = conn.execute("SELECT * FROM flats WHERE id = ?", (flat_id,)).fetchone()
            if existing is None:
                raise KeyError(f"Flat id {flat_id} not found")

            clean_updates: Dict[str, Any] = {}
            now = _now_iso()
            int_fields = {"floor", "sl", "no_of_family", "no_of_bachelor", "maintenance_amount", "pending_months"}

            for k, v in updates.items():
                if k not in EDITABLE_FIELDS:
                    continue
                if k in int_fields:
                    try:
                        val = int(v) if v not in ("", None) else 0
                    except (TypeError, ValueError):
                        val = 0
                else:
                    val = "" if v is None else str(v).strip()
                    if k in ("block", "flat_no", "occupancy_type", "maintenance_status"):
                        val = val.upper()
                if str(existing[k]) != str(val):
                    clean_updates[k] = val
                    conn.execute(
                        "INSERT INTO audit_log (flat_no, field_name, old_value, new_value, changed_at) "
                        "VALUES (?, ?, ?, ?, ?)",
                        (existing["flat_no"], k, str(existing[k]), str(val), now),
                    )

            # Auto-fill paid_date & pending_months when status changes via UI
            if clean_updates.get("maintenance_status") == "PAID":
                if "paid_date" not in clean_updates and not existing["paid_date"]:
                    clean_updates["paid_date"] = datetime.date.today().strftime("%Y-%m-%d")
                if "pending_months" not in clean_updates:
                    clean_updates["pending_months"] = 0
            elif clean_updates.get("maintenance_status") == "PENDING":
                if "pending_months" not in clean_updates and int(existing["pending_months"] or 0) == 0:
                    clean_updates["pending_months"] = 1
                if "paid_date" not in clean_updates:
                    clean_updates["paid_date"] = ""
            elif clean_updates.get("maintenance_status") == "EXEMPT":
                if "pending_months" not in clean_updates:
                    clean_updates["pending_months"] = 0

            if clean_updates:
                clean_updates["updated_at"] = now
                set_clause = ", ".join(f"{k} = :{k}" for k in clean_updates.keys())
                clean_updates["id"] = flat_id
                conn.execute(f"UPDATE flats SET {set_clause} WHERE id = :id", clean_updates)
                conn.commit()

            row = conn.execute("SELECT * FROM flats WHERE id = ?", (flat_id,)).fetchone()
            out = dict(row)
        finally:
            conn.close()
    if clean_updates:
        _schedule_excel_sync(db_path, out.get("block"))
    return out


def create_flat(db_path: str, data: Dict[str, Any]) -> Dict[str, Any]:
    flat_no = str(data.get("flat_no", "")).strip().upper()
    if not flat_no:
        raise ValueError("Flat No. is required.")
    block = str(data.get("block", "")).strip().upper()
    if not block:
        block = "EWS" if flat_no.startswith("EWS") else flat_no.split("-", 1)[0]

    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            exists = conn.execute("SELECT id FROM flats WHERE flat_no = ?", (flat_no,)).fetchone()
            if exists:
                raise ValueError(f"Flat {flat_no} already exists.")
            max_sl = conn.execute(
                "SELECT COALESCE(MAX(sl), 0) FROM flats WHERE block = ?", (block,)
            ).fetchone()[0]
            default_amt = int(
                conn.execute("SELECT value FROM settings WHERE key='default_maintenance'").fetchone()[0]
            )
            cur_month = conn.execute(
                "SELECT value FROM settings WHERE key='current_month'"
            ).fetchone()[0]
            occ = str(data.get("occupancy_type") or "OWNER").upper()
            status = str(data.get("maintenance_status") or ("EXEMPT" if occ == "VACANT" else "PENDING")).upper()
            amt = int(data.get("maintenance_amount") or (0 if occ == "VACANT" else default_amt))
            rec = {
                "block": block,
                "floor": int(data.get("floor") or 1),
                "sl": int(data.get("sl") or (max_sl + 1)),
                "flat_no": flat_no,
                "flat_owner": str(data.get("flat_owner") or "").strip(),
                "owner_mobile": str(data.get("owner_mobile") or "").strip(),
                "renter_family": str(data.get("renter_family") or "").strip(),
                "no_of_family": int(data.get("no_of_family") or 0),
                "family_mobile": str(data.get("family_mobile") or "").strip(),
                "renter_bachelor": str(data.get("renter_bachelor") or "").strip(),
                "bachelor_mobile": str(data.get("bachelor_mobile") or "").strip(),
                "no_of_bachelor": int(data.get("no_of_bachelor") or 0),
                "main_by_owner": str(data.get("main_by_owner") or "").strip(),
                "main_by_renter": str(data.get("main_by_renter") or "").strip(),
                "pets": str(data.get("pets") or "").strip(),
                "car": str(data.get("car") or "").strip(),
                "bike": str(data.get("bike") or "").strip(),
                "occupancy_type": occ,
                "maintenance_amount": amt,
                "maintenance_status": status,
                "pending_months": int(data.get("pending_months") or (1 if status == "PENDING" else 0)),
                "billing_month": str(data.get("billing_month") or cur_month),
                "paid_date": str(data.get("paid_date") or ""),
                "payment_mode": str(data.get("payment_mode") or ""),
                "remarks": str(data.get("remarks") or "").strip(),
                "updated_at": _now_iso(),
            }
            conn.execute(
                """
                INSERT INTO flats (
                    block, floor, sl, flat_no, flat_owner, owner_mobile,
                    renter_family, no_of_family, family_mobile,
                    renter_bachelor, bachelor_mobile, no_of_bachelor,
                    main_by_owner, main_by_renter, pets, car, bike,
                    occupancy_type, maintenance_amount, maintenance_status,
                    pending_months, billing_month, paid_date, payment_mode,
                    remarks, updated_at
                ) VALUES (
                    :block, :floor, :sl, :flat_no, :flat_owner, :owner_mobile,
                    :renter_family, :no_of_family, :family_mobile,
                    :renter_bachelor, :bachelor_mobile, :no_of_bachelor,
                    :main_by_owner, :main_by_renter, :pets, :car, :bike,
                    :occupancy_type, :maintenance_amount, :maintenance_status,
                    :pending_months, :billing_month, :paid_date, :payment_mode,
                    :remarks, :updated_at
                )
                """,
                rec,
            )
            conn.commit()
            row = conn.execute("SELECT * FROM flats WHERE flat_no = ?", (flat_no,)).fetchone()
            out = dict(row)
        finally:
            conn.close()
    _schedule_excel_sync(db_path, out.get("block"))
    return out


def delete_flat(db_path: str, flat_id: int) -> None:
    deleted_block = None
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            row = conn.execute("SELECT flat_no, block FROM flats WHERE id = ?", (flat_id,)).fetchone()
            if not row:
                raise KeyError(f"Flat id {flat_id} not found")
            deleted_block = row["block"]
            conn.execute("DELETE FROM flats WHERE id = ?", (flat_id,))
            conn.execute(
                "INSERT INTO audit_log (flat_no, field_name, old_value, new_value, changed_at) "
                "VALUES (?, 'DELETE', ?, '', ?)",
                (row["flat_no"], row["flat_no"], _now_iso()),
            )
            conn.commit()
        finally:
            conn.close()
    _schedule_excel_sync(db_path, deleted_block)


def rollover_new_month(db_path: str, new_month: str) -> Dict[str, int]:
    """Advance billing month: occupied flats become PENDING (incrementing pending_months if unpaid)."""
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            now = _now_iso()
            # Unpaid flats accumulate +1 month; previously PAID reset to 1 pending month
            conn.execute(
                """
                UPDATE flats
                SET pending_months = CASE
                        WHEN maintenance_status = 'PENDING' THEN COALESCE(pending_months, 1) + 1
                        WHEN maintenance_status = 'PAID' THEN 1
                        ELSE 0
                    END,
                    maintenance_status = CASE
                        WHEN occupancy_type = 'VACANT' OR maintenance_status = 'EXEMPT' THEN 'EXEMPT'
                        ELSE 'PENDING'
                    END,
                    billing_month = ?,
                    paid_date = CASE WHEN occupancy_type = 'VACANT' THEN paid_date ELSE '' END,
                    payment_mode = CASE WHEN occupancy_type = 'VACANT' THEN payment_mode ELSE '' END,
                    updated_at = ?
                """,
                (new_month, now),
            )
            conn.execute(
                "INSERT INTO settings (key, value) VALUES ('current_month', ?) "
                "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (new_month,),
            )
            conn.execute(
                "INSERT INTO audit_log (flat_no, field_name, old_value, new_value, changed_at) "
                "VALUES ('ALL', 'NEW_MONTH', '', ?, ?)",
                (new_month, now),
            )
            conn.commit()
            updated = conn.execute("SELECT COUNT(*) FROM flats WHERE maintenance_status='PENDING'").fetchone()[0]
        finally:
            conn.close()
    _schedule_excel_sync(db_path, None)
    return {"pending_flats": updated}


def bulk_set_maintenance_rate(db_path: str, amount: int, block: str = "ALL") -> int:
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            now = _now_iso()
            if block and block.upper() != "ALL":
                cur = conn.execute(
                    "UPDATE flats SET maintenance_amount = ?, updated_at = ? "
                    "WHERE block = ? AND occupancy_type != 'VACANT'",
                    (amount, now, block.upper()),
                )
            else:
                cur = conn.execute(
                    "UPDATE flats SET maintenance_amount = ?, updated_at = ? "
                    "WHERE occupancy_type != 'VACANT'",
                    (amount, now),
                )
                conn.execute(
                    "INSERT INTO settings (key, value) VALUES ('default_maintenance', ?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (str(amount),),
                )
            conn.commit()
            changed = cur.rowcount
        finally:
            conn.close()
    _schedule_excel_sync(db_path, None if not block or block.upper() == "ALL" else block.upper())
    return changed


def get_audit_log(db_path: str, limit: int = 80) -> List[Dict[str, Any]]:
    conn = get_conn(db_path)
    try:
        rows = conn.execute(
            "SELECT * FROM audit_log ORDER BY id DESC LIMIT ?", (limit,)
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def _set_internal_setting(db_path: str, key: str, value: str) -> None:
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            conn.execute(
                "INSERT INTO settings (key, value) VALUES (?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (key, value),
            )
            conn.commit()
        finally:
            conn.close()


def _get_internal_setting(db_path: str, key: str, default: str = "") -> str:
    conn = get_conn(db_path)
    try:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        return row["value"] if row else default
    finally:
        conn.close()


def sync_excel_now(
    db_path: str,
    sync_dir: Optional[str] = None,
    changed_block: Optional[str] = None,
    push_to_cloud: bool = False,
) -> Dict[str, Any]:
    """Synchronize SQLite database into Colony_Master_Database.xlsx and Synced_Block_Excels/."""
    abs_db = os.path.abspath(db_path)
    target_dir = sync_dir or _SYNC_DIRS.get(abs_db)
    if not target_dir:
        return {"enabled": False}

    master_path = os.path.join(target_dir, MASTER_EXCEL_FILENAME)
    blocks_dir = os.path.join(target_dir, "Synced_Block_Excels")

    try:
        flats = list_flats(db_path, "ALL")
        settings = get_settings(db_path, include_pin=False)
        soc = settings.get("society_name", "").strip()
        col = settings.get("colony_name", "Colony Sheet").strip()
        title = f"{soc} — {col}" if soc else col

        master_bytes = export_flats_to_excel(flats, block_filter="ALL", colony_name=title)
        write_excel_atomic(master_path, master_bytes)

        blocks_to_write = (
            [changed_block.upper()]
            if changed_block and changed_block.upper() != "ALL"
            else sorted({f["block"] for f in flats})
        )
        for blk in blocks_to_write:
            blk_flats = [f for f in flats if f["block"] == blk]
            blk_bytes = export_flats_to_excel(blk_flats, block_filter=blk, colony_name=title)
            write_excel_atomic(os.path.join(blocks_dir, f"BLOCK-{blk}.xlsx"), blk_bytes)

        mtime = os.path.getmtime(master_path)
        _set_internal_setting(db_path, "last_excel_sync_mtime", f"{mtime:.3f}")

        status = {
            "enabled": True,
            "ok": True,
            "master_file": MASTER_EXCEL_FILENAME,
            "master_path": master_path,
            "blocks_dir": blocks_dir,
            "last_synced": _now_iso(),
            "error": "",
        }
        if push_to_cloud:
            github_sync.schedule_github_push(
                db_path, target_dir, get_settings, MASTER_EXCEL_FILENAME
            )
    except PermissionError:
        status = {
            "enabled": True,
            "ok": False,
            "master_file": MASTER_EXCEL_FILENAME,
            "master_path": master_path,
            "blocks_dir": blocks_dir,
            "last_synced": _SYNC_STATUS.get(abs_db, {}).get("last_synced", ""),
            "error": f"Please close {MASTER_EXCEL_FILENAME} in Excel to allow live sync.",
        }
    except Exception as exc:
        status = {
            "enabled": True,
            "ok": False,
            "master_file": MASTER_EXCEL_FILENAME,
            "master_path": master_path,
            "blocks_dir": blocks_dir,
            "last_synced": _SYNC_STATUS.get(abs_db, {}).get("last_synced", ""),
            "error": str(exc),
        }

    with _SYNC_LOCK:
        _SYNC_STATUS[abs_db] = status
    return status


def reload_master_excel(db_path: str, sync_dir: Optional[str] = None) -> Dict[str, Any]:
    """Reload flats from Colony_Master_Database.xlsx back into SQLite (2-way sync)."""
    abs_db = os.path.abspath(db_path)
    target_dir = sync_dir or _SYNC_DIRS.get(abs_db)
    if not target_dir:
        raise ValueError("Excel sync directory is not configured.")
    master_path = os.path.join(target_dir, MASTER_EXCEL_FILENAME)
    if not os.path.isfile(master_path):
        raise ValueError(f"{MASTER_EXCEL_FILENAME} not found.")

    settings = get_settings(db_path, include_pin=False)
    records = parse_excel_workbook(
        master_path,
        block_hint=None,
        default_amount=int(settings.get("default_maintenance", 500)),
        billing_month=settings.get("current_month"),
    )
    if not records:
        raise ValueError(f"No valid flat rows found in {MASTER_EXCEL_FILENAME}.")
    with DB_LOCK:
        conn = get_conn(db_path)
        try:
            stats = _upsert_records_locked(conn, records, preserve_maintenance=False)
            conn.commit()
        finally:
            conn.close()
    mtime = os.path.getmtime(master_path)
    _set_internal_setting(db_path, "last_excel_sync_mtime", f"{mtime:.3f}")
    return {"stats": stats, "parsed": len(records)}


def _sync_worker_loop() -> None:
    while True:
        with _SYNC_LOCK:
            while not _SYNC_PENDING:
                _SYNC_COND.wait()
            abs_db, blk = _SYNC_PENDING.popitem()
            sync_dir = _SYNC_DIRS.get(abs_db)
        if sync_dir:
            sync_excel_now(abs_db, sync_dir=sync_dir, changed_block=blk, push_to_cloud=True)


def _schedule_excel_sync(db_path: str, changed_block: Optional[str]) -> None:
    global _SYNC_WORKER_STARTED
    abs_db = os.path.abspath(db_path)
    with _SYNC_LOCK:
        if abs_db not in _SYNC_DIRS:
            return
        if not _SYNC_WORKER_STARTED:
            t = threading.Thread(target=_sync_worker_loop, daemon=True)
            t.start()
            _SYNC_WORKER_STARTED = True
        prev = _SYNC_PENDING.get(abs_db)
        if abs_db in _SYNC_PENDING:
            # If multiple blocks changed before flush, sync all blocks (None)
            _SYNC_PENDING[abs_db] = None if prev != changed_block else changed_block
        else:
            _SYNC_PENDING[abs_db] = changed_block
        _SYNC_COND.notify_all()


def configure_excel_sync(db_path: str, sync_dir: str) -> Dict[str, Any]:
    """Enable live Excel database synchronization for db_path inside sync_dir."""
    abs_db = os.path.abspath(db_path)
    with _SYNC_LOCK:
        _SYNC_DIRS[abs_db] = sync_dir

    master_path = os.path.join(sync_dir, MASTER_EXCEL_FILENAME)
    if os.path.isfile(master_path):
        last_mtime = float(_get_internal_setting(db_path, "last_excel_sync_mtime", "0") or "0")
        file_mtime = os.path.getmtime(master_path)
        if file_mtime > last_mtime + 2.0:
            reload_master_excel(db_path, sync_dir)
        return sync_excel_now(db_path, sync_dir)
    return sync_excel_now(db_path, sync_dir)


def get_excel_sync_status(db_path: str) -> Dict[str, Any]:
    abs_db = os.path.abspath(db_path)
    with _SYNC_LOCK:
        if abs_db in _SYNC_STATUS:
            return dict(_SYNC_STATUS[abs_db])
        if abs_db in _SYNC_DIRS:
            return {
                "enabled": True,
                "ok": True,
                "master_file": MASTER_EXCEL_FILENAME,
                "last_synced": "",
                "error": "",
            }
    return {"enabled": False}


def disable_excel_sync(db_path: str) -> None:
    abs_db = os.path.abspath(db_path)
    with _SYNC_LOCK:
        _SYNC_DIRS.pop(abs_db, None)
        _SYNC_PENDING.pop(abs_db, None)
        _SYNC_STATUS.pop(abs_db, None)
