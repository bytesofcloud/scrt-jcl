# $language = "Python3"
# $interface = "1.0"
"""
SecureCRT host import: update each session's Hostname/IP and SSH port from a CSV.

CSV columns (header row required):
    Alias,Name,Service,PrivAddr,PrivPort,PubAddr,PubPort,Url,Username,Password

Run it from SecureCRT (Script > Run...), or unattended from a command line:
    SecureCRT.exe /SCRIPT "C:\\path\\import_hosts.py" /ARG "C:\\path\\JCL-Sandbox-Resources.csv"
Optional extra /ARG values (in any order after the CSV path):
    private      use PrivAddr/PrivPort instead of PubAddr/PubPort
    dryrun       report what would change, write nothing
    nocreate     skip rows that have no matching session instead of creating one
    quiet        no message boxes (for scheduled / unattended runs)
    exit         close SecureCRT when done, unless a tab is still connected
    folder=X     session folder for new sessions and first lookup (default below)
    hostvm       also import HostVM-SSH rows (root SSH to the VM hosting a device)
                 as separate sessions named <Alias>-HostVM. Skipped by default so
                 they never overwrite the device's own SSH session.

Passwords from the CSV are never written to sessions. Usernames are only
filled in on sessions that are being created, or whose username is blank. The
username is taken from the Url column (e.g. "sshclient root@host port") when it
has one, since that is the login the lab portal actually uses, else from Username.
A log is written next to the CSV as <csvname>-import.log.
"""

import csv
import io
import os
import sys
from datetime import datetime

# ---------------- settings (command-line /ARGs override these) ----------------
SESSION_FOLDER = "JCL-Sandbox"   # "" to use the top-level Sessions folder
USE_PRIVATE = False              # False = PubAddr/PubPort, True = PrivAddr/PrivPort
CREATE_MISSING = True            # create a session when no match exists
DRY_RUN = False
SSH_SERVICES = ("ssh", "ssh2")   # Service values (case-insensitive) that get imported
HOSTVM_SERVICE = "hostvm-ssh"    # imported only with the hostvm option
HOSTVM_SUFFIX = "-HostVM"        # session name suffix for HostVM rows
IMPORT_HOSTVM = False
# ------------------------------------------------------------------------------

BAD_NAME_CHARS = '\\:*?"<>|'


def log_open(csv_path):
    base = os.path.splitext(csv_path)[0]
    return io.open(base + "-import.log", "a", encoding="utf-8")


def clean(value):
    return (value or "").strip()


def safe_session_name(name):
    return "".join("_" if c in BAD_NAME_CHARS else c for c in name).strip()


def sessions_dir():
    """Best-effort location of the SecureCRT Sessions folder (used for searching subfolders)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\VanDyke\SecureCRT") as k:
            cfg = winreg.QueryValueEx(k, "Config Path")[0]
            path = os.path.join(os.path.expandvars(cfg), "Sessions")
            if os.path.isdir(path):
                return path
    except Exception:
        pass
    for cand in (os.path.expandvars(r"%APPDATA%\VanDyke\Config\Sessions"),
                 os.path.expanduser("~/Library/Application Support/VanDyke/SecureCRT/Config/Sessions"),
                 os.path.expanduser("~/.vandyke/SecureCRT/Config/Sessions")):
        if os.path.isdir(cand):
            return cand
    return None


def index_sessions():
    """Map lower-case session name -> list of session paths relative to Sessions folder."""
    root = sessions_dir()
    found = {}
    if not root:
        return found
    for dirpath, _dirs, files in os.walk(root):
        for f in files:
            if not f.lower().endswith(".ini") or f.startswith("__"):
                continue
            rel = os.path.relpath(os.path.join(dirpath, f[:-4]), root).replace("\\", "/")
            found.setdefault(f[:-4].lower(), []).append(rel)
    return found


def try_open(crt, path):
    try:
        return crt.OpenSessionConfiguration(path)
    except Exception:
        return None


def find_session(crt, keys, folder, index):
    """Return (config, path) for the first existing session matching any key."""
    for key in keys:
        if not key:
            continue
        for path in ([folder + "/" + key] if folder else []) + [key]:
            cfg = try_open(crt, path)
            if cfg is not None:
                return cfg, path
        hits = index.get(key.lower(), [])
        if len(hits) == 1:
            cfg = try_open(crt, hits[0])
            if cfg is not None:
                return cfg, hits[0]
        elif len(hits) > 1:
            raise LookupError("'%s' matches several sessions: %s" % (key, ", ".join(hits)))
    return None, None


def parse_args(crt):
    opts = {"csv": None, "private": USE_PRIVATE, "dryrun": DRY_RUN,
            "create": CREATE_MISSING, "quiet": False, "folder": SESSION_FOLDER,
            "hostvm": IMPORT_HOSTVM, "exit": False}
    try:
        args = [crt.Arguments.GetArg(i) for i in range(crt.Arguments.Count)]
    except Exception:
        args = []
    for a in args:
        low = a.strip().lower()
        if low == "private":
            opts["private"] = True
        elif low == "public":
            opts["private"] = False
        elif low == "dryrun":
            opts["dryrun"] = True
        elif low == "nocreate":
            opts["create"] = False
        elif low == "hostvm":
            opts["hostvm"] = True
        elif low == "quiet":
            opts["quiet"] = True
        elif low == "exit":
            opts["exit"] = True
        elif low.startswith("folder="):
            opts["folder"] = a.split("=", 1)[1].strip().strip("/\\")
        elif opts["csv"] is None:
            opts["csv"] = a.strip().strip('"')
    return opts


def read_rows(csv_path):
    with io.open(csv_path, "r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        required = {"Alias", "Name", "Service", "PrivAddr", "PrivPort", "PubAddr", "PubPort"}
        missing = required - set(h.strip() for h in (reader.fieldnames or []))
        if missing:
            raise ValueError("CSV is missing column(s): " + ", ".join(sorted(missing)))
        rows = []
        for r in reader:
            rows.append({(k or "").strip(): clean(v) for k, v in r.items()})
        return rows


def row_username(row):
    """Login user: from 'sshclient user@host port ...' in Url if present, else Username."""
    url = row.get("Url", "")
    parts = url.split()
    if len(parts) >= 2 and parts[0].lower() == "sshclient" and "@" in parts[1]:
        return parts[1].split("@", 1)[0]
    return row.get("Username", "")


def import_rows(crt, rows, opts, log):
    addr_col, port_col = ("PrivAddr", "PrivPort") if opts["private"] else ("PubAddr", "PubPort")
    folder = opts["folder"]
    index = index_sessions()
    stats = {"updated": 0, "created": 0, "unchanged": 0, "skipped": 0, "errors": 0}
    done = {}  # session path -> CSV line that already set it

    for n, row in enumerate(rows, start=2):  # line 1 is the header
        label = row.get("Alias") or row.get("Name") or "(row %d)" % n
        try:
            if not any(row.values()):
                continue
            service = row.get("Service", "").lower()
            suffix = ""
            if service == HOSTVM_SERVICE and opts["hostvm"]:
                suffix = HOSTVM_SUFFIX
                label += suffix
            elif service not in SSH_SERVICES:
                stats["skipped"] += 1
                log("line %d %s: skipped, Service is '%s'" % (n, label, row.get("Service", "")))
                continue
            host = row.get(addr_col, "")
            port_txt = row.get(port_col, "") or "22"
            if not host:
                stats["skipped"] += 1
                log("line %d %s: skipped, %s is empty" % (n, label, addr_col))
                continue
            port = int(port_txt)
            if not 1 <= port <= 65535:
                raise ValueError("port %d out of range" % port)

            keys = [safe_session_name(row.get(c, "")) for c in ("Alias", "Name")]
            keys = [k + suffix if k else "" for k in keys]
            user = row_username(row)
            cfg, path = find_session(crt, keys, folder, index)
            if cfg is None and not opts["create"]:
                stats["skipped"] += 1
                log("line %d %s: no matching session, skipped (nocreate)" % (n, label))
                continue
            target = path or ((folder + "/" + next((k for k in keys if k), "")) if folder
                              else next((k for k in keys if k), ""))
            if target.lower() in done:
                stats["skipped"] += 1
                log("line %d %s: skipped, %s was already set by line %d"
                    % (n, label, target, done[target.lower()]))
                continue
            done[target.lower()] = n

            if cfg is None:
                name = next((k for k in keys if k), None)
                if not name:
                    raise ValueError("no Alias or Name to name the new session")
                path = (folder + "/" + name) if folder else name
                log("line %d %s: CREATE %s -> %s:%d" % (n, label, path, host, port))
                if not opts["dryrun"]:
                    cfg = crt.OpenSessionConfiguration("Default")
                    cfg.SetOption("Protocol Name", "SSH2")
                    cfg.SetOption("Hostname", host)
                    cfg.SetOption("[SSH2] Port", port)
                    if user:
                        cfg.SetOption("Username", user)
                    cfg.Save(path)
                stats["created"] += 1
                continue

            old_host = cfg.GetOption("Hostname")
            old_port = int(cfg.GetOption("[SSH2] Port"))
            if old_host == host and old_port == port:
                stats["unchanged"] += 1
                log("line %d %s: %s unchanged (%s:%d)" % (n, label, path, host, port))
                continue
            log("line %d %s: UPDATE %s %s:%d -> %s:%d"
                % (n, label, path, old_host, old_port, host, port))
            if not opts["dryrun"]:
                cfg.SetOption("Hostname", host)
                cfg.SetOption("[SSH2] Port", port)
                if user and not cfg.GetOption("Username"):
                    cfg.SetOption("Username", user)
                cfg.Save()
            stats["updated"] += 1
        except Exception as e:
            stats["errors"] += 1
            log("line %d %s: ERROR %s" % (n, label, e))
    return stats


def main(crt):
    opts = parse_args(crt)
    if not opts["csv"]:
        if opts["quiet"]:
            return
        opts["csv"] = crt.Dialog.FileOpenDialog(
            "Select the host CSV to import", "Open", "", "CSV Files (*.csv)|*.csv||")
        if not opts["csv"]:
            return

    with log_open(opts["csv"]) as fh:
        def log(msg):
            fh.write(u"%s  %s\n" % (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), msg))

        log("=== import %s (%s addresses%s) ===" % (
            opts["csv"], "private" if opts["private"] else "public",
            ", DRY RUN" if opts["dryrun"] else ""))
        try:
            rows = read_rows(opts["csv"])
        except Exception as e:
            log("ERROR reading CSV: %s" % e)
            if not opts["quiet"]:
                crt.Dialog.MessageBox("Could not read the CSV:\n%s" % e)
            return
        if not rows:
            log("CSV has a header but no data rows; nothing to do.")
            if not opts["quiet"]:
                crt.Dialog.MessageBox("The CSV has no data rows, so nothing was imported.")
            return

        stats = import_rows(crt, rows, opts, log)
        summary = ("%(updated)d updated, %(created)d created, %(unchanged)d unchanged, "
                   "%(skipped)d skipped, %(errors)d errors" % stats)
        log(summary)

    if not opts["quiet"]:
        crt.Dialog.MessageBox("%sImport finished: %s\n\nLog: %s-import.log" % (
            "DRY RUN. " if opts["dryrun"] else "", summary, os.path.splitext(opts["csv"])[0]))


def has_connected_tab(crt):
    """True when any SecureCRT tab is connected, so 'exit' never closes a session in use."""
    return any(crt.GetTab(i).Session.Connected for i in range(1, crt.GetTabCount() + 1))


main(crt)  # noqa: F821  (crt is provided by SecureCRT)
if parse_args(crt)["exit"] and not has_connected_tab(crt):  # noqa: F821
    crt.Quit()  # noqa: F821
