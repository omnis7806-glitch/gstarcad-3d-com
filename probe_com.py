import pythoncom
import win32com.client
import winreg


CANDIDATE_PROGIDS = [
    "SldWorks.Application",
    "GstarCAD.Application",
    "GCAD.Application",
    "GstarCAD3D.Application",
    "Gstar3D.Application",
    "GstarSoft.Application",
]


def enum_registered_progids():
    found = []
    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "") as root:
        index = 0
        while True:
            try:
                name = winreg.EnumKey(root, index)
            except OSError:
                break
            index += 1

            lower_name = name.lower()
            if any(key in lower_name for key in ("gstar", "gcad", "solidworks", "sldworks")):
                found.append(name)
    return found


def try_connect(progid):
    try:
        app = win32com.client.GetActiveObject(progid)
        print(f"[OK] connected to running application: {progid}")
        return app
    except Exception:
        pass

    try:
        app = win32com.client.Dispatch(progid)
        print(f"[OK] started application through COM: {progid}")
        return app
    except Exception as exc:
        print(f"[FAIL] {progid}: {exc}")
        return None


def main():
    pythoncom.CoInitialize()

    print("=== Registered CAD-like ProgIDs ===")
    for progid in enum_registered_progids():
        print(progid)

    print("\n=== Candidate connection test ===")
    for progid in CANDIDATE_PROGIDS:
        app = try_connect(progid)
        if app is None:
            continue

        try:
            app.Visible = True
        except Exception:
            pass

        print(f"\nUse this ProgID in build scripts: {progid}")
        for attr in ("Name", "Caption", "Version", "RevisionNumber"):
            try:
                print(f"{attr}: {getattr(app, attr)}")
            except Exception:
                pass
        return

    print("\nNo candidate ProgID connected. Start GstarCAD 3D manually, then run again.")


if __name__ == "__main__":
    main()
