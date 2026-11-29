"""
vt_connector.py - MCP server that lets Claude read (and, if you allow it,
change) a VT Transaction company file through VT's own VTA library.

Requirements: 32-bit Python 3.13 + pywin32 (no other packages).
Run by Claude Desktop (see setup notes), or test with:
    py -3.13-32 vt_connector.py --selftest "C:\\path\\to\\COPY.vtr"

SAFETY
- Files open READ-ONLY unless open_company(writable=true) is called.
- Opening writable first makes a timestamped backup copy next to the file.
- Every write tool defaults to dry_run=true (shows what it WOULD do).
- Real writes run inside BeginTrans/CommitTrans and roll back on any error.
- Every real write is logged to vt_connector_log.txt next to this script.
- Debit = positive amount, credit = negative amount (as VT stores them).
- WRITE TOOLS ARE UNTESTED against a real file. Use a COPY first.
"""
import sys, os, json, datetime, shutil, struct, traceback, atexit

HERE = os.path.dirname(os.path.abspath(__file__))
LOGFILE = os.path.join(HERE, "vt_connector_log.txt")

CO = None          # open company object
PATH = None
WRITABLE = False
_G = None          # VTA.GlobalMethods


def err(*a):
    sys.stderr.write(" ".join(str(x) for x in a) + "\n")
    sys.stderr.flush()


# ---------------------------------------------------------------- helpers
def num(x):
    try:
        return round(float(x), 2)
    except Exception:
        return x


def dstr(x):
    try:
        return x.strftime("%Y-%m-%d")
    except Exception:
        return str(x)


def pdate(s):
    return datetime.datetime.strptime(s.strip(), "%Y-%m-%d")


def audit(tool, args, result):
    try:
        with open(LOGFILE, "a", encoding="utf-8") as fh:
            fh.write("%s | %s | %s | %s\n" % (
                datetime.datetime.now().isoformat(timespec="seconds"), tool,
                json.dumps(args, default=str), json.dumps(result, default=str)[:500]))
    except Exception:
        pass


def get_vta():
    global _G
    if _G is None:
        if struct.calcsize("P") * 8 != 32:
            raise RuntimeError("VT's library is 32-bit: run this with 32-bit Python (py -3.13-32).")
        import pythoncom
        pythoncom.CoInitialize()
        import win32com.client
        try:
            _G = win32com.client.gencache.EnsureDispatch("VTA.GlobalMethods")
        except Exception:
            _G = win32com.client.Dispatch("VTA.GlobalMethods")
    return _G


def need_open():
    global CO
    if CO is None:
        p = os.environ.get("VT_FILE")
        if not p:
            raise RuntimeError("No company file is open. Call open_company(path) first.")
        t_open(p, False)
    return CO


def editing_state(co):
    """Return (allowed, has_editing_password) without exposing the password."""
    try:
        allowed = bool(co.EditingIsAllowed)
    except Exception:
        allowed = None
    try:
        has_pw = bool(co.EditingPassword)
    except Exception:
        has_pw = None
    return allowed, has_pw


def need_writable():
    co = need_open()
    if not WRITABLE:
        raise RuntimeError("File is open read-only. Call open_company(path, writable=true) first "
                           "(a backup copy is made automatically).")
    allowed, has_pw = editing_state(co)
    if allowed is False:
        try:
            co.EditingIsAllowed = True          # works when no editing password is set
        except Exception:
            pass
        allowed, has_pw = editing_state(co)
        if allowed is False:
            raise RuntimeError(
                "VT reports editing is locked for this session%s. Call unlock_editing "
                "(with the editing password if the company has one), then retry."
                % (" and the company has an editing password" if has_pw else ""))
    return co


_ACC = None


def accounts():
    global _ACC
    if _ACC is not None:
        return _ACC
    co = need_open()
    out = []
    for a in co.AllAccounts:
        try:
            out.append((a, a.FullName, a.Parent.Name, a.Name))
        except Exception:
            continue
    _ACC = out
    return out


def find_account(name):
    name_l = name.strip().lower()
    accs = accounts()
    exact = [x for x in accs if x[1].lower() == name_l]
    if len(exact) == 1:
        return exact[0][0], exact[0][1]
    short = [x for x in accs if x[3].lower() == name_l]
    if len(short) == 1:
        return short[0][0], short[0][1]
    cands = [x[1] for x in accs if name_l in x[1].lower()][:8]
    raise RuntimeError("Account '%s' not found or ambiguous. Use the full name like "
                       "'Expenses: Accountancy fees'. Close matches: %s" % (name, cands))


def txn_count():
    return int(need_open().AllTransactions.Count)


def iter_txns():
    co = need_open()
    for i in range(1, txn_count() + 1):
        try:
            yield co.AllTransactions.Item(i)
        except Exception:
            continue


def txn_by_id(identifier):
    co = need_open()
    try:
        t = co.AllTransactions.ID(int(identifier))
        if t is not None:
            return t
    except Exception:
        pass
    for t in iter_txns():
        if int(t.Identifier) == int(identifier):
            return t
    raise RuntimeError("Transaction with identifier %s not found." % identifier)


def txn_dict(t, with_entries=False):
    d = {"id": int(t.Identifier), "ref": t.RefNumber, "date": dstr(t.DateNumber),
         "type": t.Parent.Name, "text": t.Text}
    if with_entries:
        ents = []
        for k, e in enumerate(t.Entries):
            ents.append({"index": k, "account": e.Account.FullName, "amount": num(e.VarValue),
                         "base_amount": num(e.BaseValue), "text": e.Text})
        d["entries"] = ents
    return d


def write_op(tool, args, fn):
    """Run fn inside a VT transaction; rollback on error; log on success."""
    co = need_writable()
    co.BeginTrans()
    try:
        res = fn(co)
        co.CommitTrans()
        try:
            co.FlushBuffers()
        except Exception:
            pass
        audit(tool, args, res)
        return res
    except Exception as e:
        try:
            co.RollbackTrans()
        except Exception:
            pass
        raise RuntimeError("Change NOT saved (rolled back): %s" % e)


# ------------------------------------------------------------------ tools
def t_open(path=None, writable=False, password=None, _backup=True):
    global CO, PATH, WRITABLE, _ACC
    _ACC = None
    path = path or os.environ.get("VT_FILE")
    if not path:
        raise RuntimeError("Give the full path of the .vtr file.")
    path = path.strip().strip('"')
    if not os.path.isfile(path):
        raise RuntimeError("File not found: %s" % path)
    t_close()
    backup = None
    if writable and _backup:
        stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        base, ext = os.path.splitext(path)
        backup = "%s.backup-%s%s" % (base, stamp, ext)
        shutil.copy2(path, backup)
    g = get_vta()
    if password:
        CO = g.OpenCompany(path, not writable, password)
    else:
        CO = g.OpenCompany(path, not writable)
    PATH, WRITABLE = path, bool(writable)
    r = {"opened": path, "writable": WRITABLE, "company": CO.Name}
    if backup:
        r["backup_made"] = backup
    return r


def t_close():
    global CO, PATH, WRITABLE, _ACC
    _ACC = None
    if CO is not None:
        try:
            CO.CloseFile()
        except Exception:
            pass
    CO, PATH, WRITABLE = None, None, False
    return {"closed": True}


def t_company_info():
    co = need_open()
    r = {"file": PATH, "writable": WRITABLE, "name": co.Name}
    for label, fn in [("vat_registered", lambda: co.VATRegistered),
                      ("transactions", lambda: int(co.AllTransactions.Count)),
                      ("entries", lambda: int(co.AllEntries.Count)),
                      ("accounts", lambda: int(co.AllAccounts.Count)),
                      ("ledgers", lambda: sum(1 for _ in co.Ledgers)),
                      ("lock_date", lambda: dstr(co.LockDate)),
                      ("editing_allowed", lambda: co.EditingIsAllowed)]:
        try:
            r[label] = fn()
        except Exception as e:
            r[label] = "(unavailable)"
    return r


def t_list_ledgers():
    co = need_open()
    out = []
    for lg in co.Ledgers:
        out.append({"name": lg.Name, "id": lg.Identifier, "is_profit_and_loss": lg.IsPL,
                    "accounts": int(lg.Accounts.Count)})
    return out


def t_list_accounts(ledger=None, search=None, limit=100):
    out = []
    for a, full, led, name in accounts():
        if ledger and ledger.lower() not in led.lower():
            continue
        if search and search.lower() not in full.lower():
            continue
        code = ""
        try:
            code = a.Code
        except Exception:
            pass
        out.append({"account": full, "ledger": led, "name": name, "code": code})
        if len(out) >= int(limit):
            break
    return out


def t_list_transaction_types():
    co = need_open()
    return [{"name": tt.Name, "description": tt.LongName, "transactions": int(tt.Transactions.Count)}
            for tt in co.TranTypes]


def t_list_transactions(date_from=None, date_to=None, type=None, text=None, limit=50):
    df = pdate(date_from) if date_from else None
    dt = pdate(date_to) if date_to else None
    out = []
    for t in iter_txns():
        try:
            d = t.DateNumber
            if df and d.replace(tzinfo=None) < df:
                continue
            if dt and d.replace(tzinfo=None) > dt:
                continue
            if type and t.Parent.Name.lower() != type.lower():
                continue
            if text and text.lower() not in (t.Text or "").lower():
                continue
            out.append(txn_dict(t))
        except Exception:
            continue
        if len(out) >= int(limit):
            break
    return out


def t_get_transaction(identifier):
    return txn_dict(txn_by_id(identifier), with_entries=True)


def t_account_entries(account, date_from=None, date_to=None, limit=200):
    a, full = find_account(account)
    df = pdate(date_from) if date_from else None
    dt = pdate(date_to) if date_to else None
    rows, running = [], 0.0
    for e in a.Entries:
        try:
            d = e.DateNumber
            dd = d.replace(tzinfo=None)
            amt = float(e.BaseValue)
            running += amt
            if df and dd < df:
                continue
            if dt and dd > dt:
                continue
            tx = e.Parent
            rows.append({"date": dstr(d), "transaction_id": int(tx.Identifier), "type": tx.Parent.Name,
                         "ref": tx.RefNumber, "text": e.Text, "amount": round(amt, 2),
                         "running_balance": round(running, 2)})
        except Exception:
            continue
    return {"account": full, "closing_balance": round(running, 2),
            "entries": rows[-int(limit):], "note": "debit +, credit -"}


def t_trial_balance(as_of=None, exclude_year_end=False, include_zero=False):
    cutoff = pdate(as_of) if as_of else None
    bal = {}
    for t in iter_txns():
        try:
            if exclude_year_end and t.Parent.Name == "YET":
                continue
            for e in t.Entries:
                d = e.DateNumber.replace(tzinfo=None)
                if cutoff and d > cutoff:
                    continue
                name = e.Account.FullName
                bal[name] = bal.get(name, 0.0) + float(e.BaseValue)
        except Exception:
            continue
    rows, td, tc = [], 0.0, 0.0
    for name in sorted(bal):
        b = round(bal[name], 2)
        if b == 0 and not include_zero:
            continue
        rows.append({"account": name, "debit": b if b > 0 else 0, "credit": -b if b < 0 else 0})
        td += b if b > 0 else 0
        tc += -b if b < 0 else 0
    return {"as_of": as_of, "rows": rows, "total_debit": round(td, 2), "total_credit": round(tc, 2),
            "in_balance": abs(td - tc) < 0.005}


def t_unlock_editing(password=None):
    """Allow editing for this session. Never changes or reveals the stored password."""
    co = need_open()
    if not WRITABLE:
        raise RuntimeError("Open the file writable first: open_company(writable=true).")
    before, has_pw = editing_state(co)
    note = None
    if before is False:
        if has_pw:
            stored = None
            try:
                stored = co.EditingPassword
            except Exception:
                pass
            if password is None:
                note = "This company has an editing password. Call unlock_editing again with password=..."
            elif stored is not None and str(stored) == str(password):
                co.EditingIsAllowed = True
            else:
                note = "That editing password does not match."
        else:
            try:
                co.EditingIsAllowed = True
            except Exception as e:
                note = "Could not enable editing: %s" % e
    after, _ = editing_state(co)
    r = {"editing_allowed_before": before, "editing_allowed_after": after,
         "company_has_editing_password": has_pw,
         "file_os_writable": os.access(PATH, os.W_OK), "opened_writable": WRITABLE}
    if note:
        r["note"] = note
    audit("unlock_editing", {"password_given": password is not None}, r)
    return r


def t_create_company_from_template(template_path, new_path, company_name=None):
    """Copy a blank .vtr template to a new file and open it for changes."""
    import stat
    template_path = template_path.strip().strip('"')
    new_path = new_path.strip().strip('"')
    if not new_path.lower().endswith(".vtr"):
        new_path += ".vtr"
    if not os.path.isfile(template_path):
        raise RuntimeError("Template not found: %s" % template_path)
    if os.path.exists(new_path):
        raise RuntimeError("That file already exists (won't overwrite): %s" % new_path)
    if os.path.abspath(template_path).lower() == os.path.abspath(new_path).lower():
        raise RuntimeError("New file must differ from the template.")
    shutil.copy2(template_path, new_path)
    try:
        os.chmod(new_path, stat.S_IREAD | stat.S_IWRITE)
    except Exception:
        pass
    r = {"created": new_path, "from_template": template_path}
    r.update(t_open(new_path, True, None, False))
    r["created"] = new_path
    if company_name:
        try:
            need_writable()
            def go(co):
                co.Name = company_name
                return {"name": co.Name}
            r["rename"] = write_op("rename_company", {"name": company_name}, go)
        except Exception as e:
            r["rename"] = "could not rename: %s (rename it in VT instead)" % e
    audit("create_company_from_template", {"template": template_path, "new": new_path}, r)
    return r


def t_post_many(transactions, dry_run=True):
    """Validate and post many transactions in ONE VT transaction (all or nothing)."""
    if not transactions:
        raise RuntimeError("No transactions given.")
    prepared, problems = [], []
    for i, tx in enumerate(transactions):
        try:
            dt = pdate(tx["date"])
            lines, total = [], 0.0
            for ln in tx["lines"]:
                a, full = find_account(ln["account"])
                amt = round(float(ln["amount"]), 2)
                total += amt
                lines.append((a, full, amt))
            if len(lines) < 2:
                raise RuntimeError("needs at least two lines")
            if abs(total) > 0.004:
                raise RuntimeError("does not balance (sum %.2f)" % total)
            prepared.append({"i": i, "dt": dt, "date": tx["date"], "text": tx.get("text", ""),
                             "type": tx.get("type", "JRN"), "ref": tx.get("ref"), "lines": lines})
        except Exception as e:
            problems.append({"index": i, "error": str(e), "item": tx})
    if problems:
        return {"dry_run": dry_run, "ok": False, "nothing_posted": True,
                "problems": problems[:20], "problem_count": len(problems)}
    preview = [{"index": p["i"], "date": p["date"], "type": p["type"], "text": p["text"],
                "lines": [{"account": f, "amount": m} for _, f, m in p["lines"]]} for p in prepared]
    if dry_run:
        return {"dry_run": True, "ok": True, "count": len(preview), "preview": preview[:50],
                "note": "Showing up to 50. Call again with dry_run=false to post all."}
    co = need_writable()
    types = {}
    for x in co.TranTypes:
        types[x.Name.lower()] = x

    def go(co):
        ids = []
        for p in prepared:
            tt = types.get(p["type"].lower())
            if tt is None:
                raise RuntimeError("Transaction type '%s' not found (item %d)." % (p["type"], p["i"]))
            t = tt.NewTransaction(p["dt"], p["text"], p["ref"]) if p["ref"] is not None \
                else tt.NewTransaction(p["dt"], p["text"])
            for a, full, amt in p["lines"]:
                e = t.Entries.Add(a, None, p["dt"])
                e.VarValue = amt
            t.CheckEntriesBalance()
            t.Post()
            ids.append(int(t.Identifier))
        return {"posted": True, "count": len(ids), "transaction_ids": ids}
    return write_op("post_many", {"count": len(prepared)}, go)


def t_verify_file():
    co = need_open()
    return {"verify_result": repr(co.Verify())}


# --- write tools (untested - use a copy) ---
def t_post_journal(date, text, lines, type="JRN", ref=None, dry_run=True):
    dt = pdate(date)
    if not lines or len(lines) < 2:
        raise RuntimeError("A journal needs at least two lines.")
    resolved, total = [], 0.0
    for ln in lines:
        a, full = find_account(ln["account"])
        amt = round(float(ln["amount"]), 2)
        total += amt
        resolved.append((a, full, amt))
    if abs(total) > 0.004:
        raise RuntimeError("Journal does not balance: lines sum to %.2f (debits + , credits -)." % total)
    preview = {"date": date, "type": type, "text": text,
               "lines": [{"account": f, "amount": m} for _, f, m in resolved]}
    if dry_run:
        return {"dry_run": True, "would_post": preview}
    co = need_writable()
    tt = None
    for x in co.TranTypes:
        if x.Name.lower() == type.lower():
            tt = x
            break
    if tt is None:
        raise RuntimeError("Transaction type '%s' not found." % type)

    def go(co):
        t = tt.NewTransaction(dt, text, ref) if ref is not None else tt.NewTransaction(dt, text)
        for a, full, amt in resolved:
            e = t.Entries.Add(a, None, dt)
            e.VarValue = amt
        t.CheckEntriesBalance()
        t.Post()
        return {"posted": True, "transaction_id": int(t.Identifier), **preview}
    return write_op("post_journal", {"date": date, "text": text, "lines": lines, "type": type}, go)


def t_update_transaction_text(identifier, text, dry_run=True):
    t = txn_by_id(identifier)
    before = t.Text
    if dry_run:
        return {"dry_run": True, "transaction_id": int(identifier), "old_text": before, "new_text": text}

    def go(co):
        txn_by_id(identifier).Text = text
        return {"updated": True, "transaction_id": int(identifier), "old_text": before, "new_text": text}
    return write_op("update_transaction_text", {"id": identifier, "text": text}, go)


def t_recode_entry(identifier, entry_index, new_account, dry_run=True):
    t = txn_by_id(identifier)
    ents = list(t.Entries)
    if not (0 <= int(entry_index) < len(ents)):
        raise RuntimeError("entry_index must be 0..%d" % (len(ents) - 1))
    a, full = find_account(new_account)
    old = ents[int(entry_index)].Account.FullName
    info = {"transaction_id": int(identifier), "entry_index": int(entry_index),
            "old_account": old, "new_account": full}
    if dry_run:
        return {"dry_run": True, **info}

    def go(co):
        e = list(txn_by_id(identifier).Entries)[int(entry_index)]
        e.SetAccountAndListItem(a, None)
        return {"recoded": True, **info}
    return write_op("recode_entry", info, go)


def t_delete_transaction(identifier, confirm=False, dry_run=True):
    d = txn_dict(txn_by_id(identifier), with_entries=True)
    if dry_run or not confirm:
        return {"dry_run": True, "would_delete": d,
                "note": "To really delete: dry_run=false AND confirm=true."}

    def go(co):
        txn_by_id(identifier).Delete()
        return {"deleted": True, "was": d}
    return write_op("delete_transaction", {"id": identifier}, go)


# ---------------------------------------------------------------- registry
S = lambda t, d="": {"type": t, "description": d}
TOOLS = {
    "open_company": (t_open, "Open a VT company file. Read-only by default. writable=true makes a backup first.",
                     {"path": S("string", "Full path of .vtr file (optional if VT_FILE is set)"),
                      "writable": S("boolean"), "password": S("string")}, []),
    "close_company": (t_close, "Close the open company file.", {}, []),
    "company_info": (t_company_info, "Company name, counts, lock date, whether editing is allowed.", {}, []),
    "list_ledgers": (t_list_ledgers, "List ledgers (account groups).", {}, []),
    "list_accounts": (t_list_accounts, "List accounts, optionally filtered by ledger or search text.",
                      {"ledger": S("string"), "search": S("string"), "limit": S("integer")}, []),
    "list_transaction_types": (t_list_transaction_types, "List transaction types (REC, PAY, JRN...) with counts.", {}, []),
    "list_transactions": (t_list_transactions, "Search transactions by date range (YYYY-MM-DD), type code, or text.",
                          {"date_from": S("string"), "date_to": S("string"), "type": S("string"),
                           "text": S("string"), "limit": S("integer")}, []),
    "get_transaction": (t_get_transaction, "Full detail and entries of one transaction by identifier.",
                        {"identifier": S("integer")}, ["identifier"]),
    "account_entries": (t_account_entries, "Entries and running balance for one account (full name 'Ledger: Account').",
                        {"account": S("string"), "date_from": S("string"), "date_to": S("string"),
                         "limit": S("integer")}, ["account"]),
    "trial_balance": (t_trial_balance, "Trial balance computed from entries. debit +, credit -.",
                      {"as_of": S("string", "YYYY-MM-DD"), "exclude_year_end": S("boolean"),
                       "include_zero": S("boolean")}, []),
    "create_company_from_template": (t_create_company_from_template,
        "Make a NEW company file by copying a blank .vtr template (never overwrites), then open it for changes.",
        {"template_path": S("string"), "new_path": S("string"), "company_name": S("string")},
        ["template_path", "new_path"]),
    "post_many": (t_post_many, "WRITE (dry_run default true). Post many balanced transactions all-or-nothing. "
        "transactions=[{date, text, type (JRN/PAY/REC...), lines:[{account, amount}]}] debit +, credit -.",
        {"transactions": {"type": "array", "items": {"type": "object", "properties": {
            "date": S("string", "YYYY-MM-DD"), "text": S("string"), "type": S("string"), "ref": S("integer"),
            "lines": {"type": "array", "items": {"type": "object", "properties": {
                "account": S("string"), "amount": S("number")}, "required": ["account", "amount"]}}},
            "required": ["date", "lines"]}},
         "dry_run": S("boolean")}, ["transactions"]),
    "unlock_editing": (t_unlock_editing, "Allow editing for this session (needed if VT says editing is locked). Give the editing password only if the company has one.",
                       {"password": S("string")}, []),
    "verify_file": (t_verify_file, "Ask VT to verify the file's internal integrity.", {}, []),
    "post_journal": (t_post_journal, "WRITE (dry_run default true). Post a balanced journal. lines=[{account, amount}] debit +, credit -.",
                     {"date": S("string", "YYYY-MM-DD"), "text": S("string"),
                      "lines": {"type": "array", "items": {"type": "object", "properties": {
                          "account": S("string"), "amount": S("number")}, "required": ["account", "amount"]}},
                      "type": S("string", "default JRN"), "ref": S("integer"), "dry_run": S("boolean")},
                     ["date", "text", "lines"]),
    "update_transaction_text": (t_update_transaction_text, "WRITE (dry_run default true). Change a transaction's description.",
                                {"identifier": S("integer"), "text": S("string"), "dry_run": S("boolean")},
                                ["identifier", "text"]),
    "recode_entry": (t_recode_entry, "WRITE (dry_run default true). Move one entry of a transaction to a different account.",
                     {"identifier": S("integer"), "entry_index": S("integer", "0-based, see get_transaction"),
                      "new_account": S("string"), "dry_run": S("boolean")},
                     ["identifier", "entry_index", "new_account"]),
    "delete_transaction": (t_delete_transaction, "WRITE (dry_run default true; needs confirm=true). Delete a transaction.",
                           {"identifier": S("integer"), "confirm": S("boolean"), "dry_run": S("boolean")},
                           ["identifier"]),
}


def call_tool(name, args):
    if name not in TOOLS:
        raise RuntimeError("Unknown tool: " + name)
    return TOOLS[name][0](**(args or {}))


# ------------------------------------------------------------- MCP (stdio)
def send(obj):
    sys.stdout.write(json.dumps(obj) + "\n")
    sys.stdout.flush()


def serve():
    atexit.register(t_close)
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except Exception:
            continue
        mid, method = msg.get("id"), msg.get("method")
        try:
            if method == "initialize":
                pv = (msg.get("params") or {}).get("protocolVersion", "2024-11-05")
                send({"jsonrpc": "2.0", "id": mid, "result": {
                    "protocolVersion": pv, "capabilities": {"tools": {}},
                    "serverInfo": {"name": "vt-transaction", "version": "0.1"}}})
            elif method == "ping":
                send({"jsonrpc": "2.0", "id": mid, "result": {}})
            elif method == "tools/list":
                tl = [{"name": n, "description": v[1],
                       "inputSchema": {"type": "object", "properties": v[2], "required": v[3]}}
                      for n, v in TOOLS.items()]
                send({"jsonrpc": "2.0", "id": mid, "result": {"tools": tl}})
            elif method == "tools/call":
                p = msg.get("params") or {}
                try:
                    res = call_tool(p.get("name"), p.get("arguments"))
                    text, is_err = json.dumps(res, indent=1, default=str), False
                except Exception as e:
                    err(traceback.format_exc())
                    text, is_err = "Error: %s" % e, True
                send({"jsonrpc": "2.0", "id": mid, "result": {
                    "content": [{"type": "text", "text": text}], "isError": is_err}})
            elif mid is not None:
                send({"jsonrpc": "2.0", "id": mid,
                      "error": {"code": -32601, "message": "Method not found: %s" % method}})
        except Exception as e:
            if mid is not None:
                send({"jsonrpc": "2.0", "id": mid, "error": {"code": -32603, "message": str(e)}})


def selftest(path):
    out = open(os.path.join(HERE, "connector_test_result.txt"), "w", encoding="utf-8")

    def log(s):
        print(s)
        out.write(s + "\n")
        out.flush()

    def run(name, **kw):
        log("\n### %s %s" % (name, kw))
        try:
            log(json.dumps(call_tool(name, kw), indent=1, default=str)[:3000])
        except Exception as e:
            log("ERROR: %s" % e)
    run("open_company", path=path)
    run("company_info")
    run("list_ledgers")
    run("list_transaction_types")
    run("list_transactions", limit=3)
    run("get_transaction", identifier=7)
    run("account_entries", account="Bank: Current account", limit=5)
    run("trial_balance", exclude_year_end=False)
    run("post_journal", date="2024-08-22", text="TEST DRY RUN ONLY",
        lines=[{"account": "Bank: Current account", "amount": 1.0},
               {"account": "Turnover: Sales", "amount": -1.0}], dry_run=True)
    run("close_company")
    log("\nSelf-test finished. Nothing was changed.")
    out.close()


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--selftest":
        selftest(sys.argv[2])
    else:
        serve()
