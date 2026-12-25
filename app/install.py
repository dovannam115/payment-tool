# One-click install, run by "Install.bat" from the extracted zip.
# Copies the tool to %LOCALAPPDATA%\Programs\Payment-Tool, then adds "Payment Tool" to the Start menu
# (so Windows search finds it and it can be pinned to the taskbar) and to the Desktop.
# Running it again over an existing install replaces the code only: data\, done\, people.xlsx,
# .edge-profile (portal login) and app\dump stay as they are.
import os, sys, stat, shutil, socket, subprocess

SRC  = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEST = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser(r"~\AppData\Local"),
                    "Programs", "Payment-Tool")
NAME = "Payment Tool - Nam Doo"
PORT = 8711
NO_WINDOW = 0x08000000

KEEP_TOP = {"data", "done", ".edge-profile", "dist", ".git", "__pycache__"}   # never copied over
KEEP_APP = {"dump", "__pycache__"}

def running():
    s = socket.socket(); s.settimeout(0.5)
    try:
        s.connect(("127.0.0.1", PORT)); return True
    except Exception:
        return False
    finally:
        s.close()

def ignore(folder, names):
    rel = os.path.relpath(folder, SRC)
    out = set()
    for n in names:
        if rel == "." and n in KEEP_TOP: out.add(n)
        elif rel == "app" and (n in KEEP_APP or n.startswith("_backup_")): out.add(n)
        elif n == "__pycache__": out.add(n)
    if rel == "." and os.path.exists(os.path.join(DEST, "people.xlsx")): out.add("people.xlsx")
    return out

def writable(path):
    if os.path.isfile(path) and not os.access(path, os.W_OK):
        os.chmod(path, stat.S_IREAD | stat.S_IWRITE)

def put(src, dst):
    """Copy one file over a Read-only old one too, and never leave the copy Read-only (Permission denied)."""
    writable(dst)
    shutil.copy2(src, dst)
    writable(dst)
    return dst

def copy():
    os.makedirs(DEST, exist_ok=True)
    shutil.copytree(SRC, DEST, ignore=ignore, dirs_exist_ok=True, copy_function=put)
    for d in ("data", "done", os.path.join("app", "dump")):
        os.makedirs(os.path.join(DEST, d), exist_ok=True)

def shortcuts(dirs="@([Environment]::GetFolderPath('Programs'), [Environment]::GetFolderPath('Desktop'))"):
    target = os.path.join(DEST, "app", "pyembed", "pythonw.exe")
    args   = '"%s"' % os.path.join(DEST, "app", "server.py")
    icon   = os.path.join(DEST, "app", "ui", "app.ico")
    ps = ("$s = New-Object -ComObject WScript.Shell;"
          "foreach ($d in %s) {"
          " $l = $s.CreateShortcut((Join-Path $d '%s.lnk'));"
          " $l.TargetPath = '%s'; $l.Arguments = '%s'; $l.WorkingDirectory = '%s';"
          " $l.IconLocation = '%s,0'; $l.Description = 'Payment Tool - Nam Doo'; $l.Save() }"
          % (dirs, NAME, target, args, DEST, icon))
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                   check=True, creationflags=NO_WINDOW)

def main():
    same = os.path.normcase(os.path.abspath(SRC)) == os.path.normcase(os.path.abspath(DEST))
    if running():
        print("Payment Tool is open. Close it (Quit button in the app), then run Install.bat again.")
        return 1
    if not same:
        print("Copying to " + DEST + " ...")
        copy()
    print("Adding shortcuts (Start menu + Desktop) ...")
    shortcuts()
    subprocess.Popen([os.path.join(DEST, "app", "pyembed", "pythonw.exe"),
                      os.path.join(DEST, "app", "server.py")], cwd=DEST, creationflags=NO_WINDOW)
    print("Done. Open it any time: press Windows, type 'Payment Tool'.")
    print("To pin: right-click 'Payment Tool' in the Start menu > Pin to taskbar.")
    if not same:
        print("You can delete the extracted folder now: " + SRC)
    return 0

if __name__ == "__main__":
    sys.exit(main())
