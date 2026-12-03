# SecureCRT host import

**Use `import_hosts.vbs`.** It runs on SecureCRT's built-in VBScript engine, so nothing needs installing. `import_hosts.py` does exactly the same thing but needs a separate Python 3 install (see the end of this file).

The script reads the JCL sandbox CSV and, for every row whose **Service** is `SSH`/`SSH2`,
sets the matching SecureCRT session's **Hostname** and **SSH2 port**.

## Matching and behavior
- Looks for a session named after **Alias**, then **Name**: first in the `JCL-Sandbox` folder, then at the top level, then anywhere under your Sessions folder (by file name).
- Uses **PubAddr/PubPort** by default. Pass `private` to use **PrivAddr/PrivPort**. A blank port means 22.
- Creates the session (SSH2, from your Default session) in `JCL-Sandbox/` when no match exists. Pass `nocreate` to skip instead.
- **HostVM-SSH** rows (root login to the VM hosting each device) are skipped by default so they never overwrite the device's own SSH session. Pass `hostvm` to import them as separate `<Alias>-HostVM` sessions.
- HTTPS, REST, NETCONF, RDP and UserDef rows are skipped.
- If two rows would set the same session, the first wins and the second is logged as skipped.
- Never writes the CSV **Password** into sessions. **Username** is only filled in on new sessions or ones with a blank username. It comes from the `sshclient user@host` text in **Url** when present (the Username column says `jcluser` on HostVM rows, but the real login there is `root`).
- Writes a log next to the CSV: `<csvname>-import.log` (every update shows old -> new values).

## Get it onto your Windows machine
SecureCRT only runs scripts from local disk, so keep a clone of this repo on the machine that runs SecureCRT:
```
git clone https://github.com/bytesofcloud/scrt-jcl.git C:\Scripts\scrt-jcl
```
Put the lab CSV next to the scripts as `C:\Scripts\scrt-jcl\JCL-Sandbox-Resources.csv` (or anywhere else and pass its path).
**Never commit the CSV**: it holds lab passwords. `.gitignore` already excludes `*.csv` and the log files.

## Run it by hand
SecureCRT > **Script > Run...** > pick `import_hosts.vbs` > pick the CSV.
Close any open tabs for those sessions first, or reconnect them after, to pick up the change.

## Options
Pass these after the CSV path, in any order:

| Option | Effect |
|---|---|
| `quiet` | No message boxes (use for scheduled runs) |
| `exit` | Close SecureCRT when done, unless a tab is still connected |
| `dryrun` | Log what would change, write nothing |
| `private` | Use PrivAddr/PrivPort instead of PubAddr/PubPort |
| `nocreate` | Skip rows with no matching session instead of creating one |
| `hostvm` | Also import HostVM-SSH rows as `<Alias>-HostVM` sessions |
| `folder=Name` | Session folder for lookups and new sessions (default `JCL-Sandbox`) |

Defaults can also be changed at the top of the script.

## Run it with the launcher
`run_import.cmd` does a `git pull --ff-only` in the clone (so you always run the latest scripts), finds `SecureCRT.exe`, and starts it with `import_hosts.vbs` and your options:
```
C:\Scripts\scrt-jcl\run_import.cmd C:\Scripts\scrt-jcl\JCL-Sandbox-Resources.csv quiet exit
```
- The CSV argument is optional. Without it the launcher uses `JCL-Sandbox-Resources.csv` next to itself, so `run_import.cmd quiet exit` also works.
- Give the CSV as a full path when running from Task Scheduler (its working folder is `C:\Windows\System32`).
- Quote `"folder=Name"`, because cmd splits arguments at `=`.
- If git is missing or the pull fails, it logs a warning and runs the copy you already have. Set `SCRT_NOPULL=1` to skip the pull.
- If SecureCRT isn't in `C:\Program Files\VanDyke Software\SecureCRT\` (or the x86 folder), set `SCRT_EXE` to the full path of `SecureCRT.exe`.
- The launcher logs to `run_import.log` next to itself. The import itself still logs to `<csvname>-import.log` next to the CSV.

Without the launcher, the equivalent command is:
```
"C:\Program Files\VanDyke Software\SecureCRT\SecureCRT.exe" /SCRIPT "C:\Scripts\scrt-jcl\import_hosts.vbs" /ARG "C:\Scripts\scrt-jcl\JCL-Sandbox-Resources.csv" /ARG quiet /ARG exit
```

## Schedule it
1. Open **Task Scheduler** > **Create Task...** (not "Basic Task").
2. **General**: pick **Run only when user is logged on**. SecureCRT is a desktop app and needs your session; it also needs your SecureCRT config folder.
3. **Triggers**: add the schedule you want (for example daily, or at log on).
4. **Actions** > New > *Start a program*:
   - Program/script: `C:\Scripts\scrt-jcl\run_import.cmd`
   - Add arguments: `C:\Scripts\scrt-jcl\JCL-Sandbox-Resources.csv quiet exit`
   - Start in: `C:\Scripts\scrt-jcl`
5. Save, then right-click the task > **Run** once and check `run_import.log` and `JCL-Sandbox-Resources-import.log`.

Notes:
- `quiet` keeps message boxes from blocking an unattended run. `exit` closes SecureCRT afterwards so windows don't pile up.
- If SecureCRT is already open and set to a single instance, the script runs in that window. `exit` then leaves it open as long as any tab is connected.
- The pull needs git to reach GitHub without a prompt. For a private repo, sign in once with Git Credential Manager (it comes with Git for Windows) by running `git pull` in the clone by hand.

## Against the current JCL-Sandbox-Resources.csv (83 rows)
- Default run: 19 SSH sessions (Apstra_AIS, Apstra_ZTP, 16 DC1/DC2 devices, HelperVM), all on 66.129.234.207 with their own ports (49001 to 49078).
- With `hostvm`: 16 more `<Alias>-HostVM` sessions as root.
- Everything else (64 rows) is skipped.

## Fixing "Unable to load the Python scripting engine" (only for the .py version)
SecureCRT doesn't ship Python 3 on Windows; it loads a Python you install yourself.
1. Check SecureCRT's bitness in **Help > About SecureCRT**: "x64" means 64-bit.
2. Install Python 3 from python.org with the **same bitness** (the 64-bit installer has "amd64" in its name). The list of supported Python versions is under **System Requirements** in SecureCRT's own Help; 9.7 added Python 3.14.
3. In the installer, tick **Add python.exe to PATH**. Without it SecureCRT can't find the Python DLL. If you missed it, run the installer again (Modify), or add the Python folder to your user PATH.
4. If Python came from the Python Install Manager (`py install` / pymanager), SecureCRT before 9.7.2 can't find it. Upgrade SecureCRT to 9.7.2 or later, or use the python.org installer.
5. Fully restart SecureCRT.

Source: VanDyke, "How to use Python 3.x with SecureCRT 9.0 for Windows" (vandyke.com/support/tips) and the SecureCRT release history.
