# gstarcad-3d-com

Windows COM automation helpers for GstarCAD 3D / SolidWorks-like CAD workflows.

This project starts with a rotary shaft modeling workflow:

- detect the installed CAD COM ProgID
- connect to the CAD application
- prepare a part document
- build the shaft by revolve + cut features

## Setup

```powershell
pip install -r requirements.txt
```

## Probe COM

Run:

```powershell
python scripts/probe_com.py
```

Copy the successful ProgID into `scripts/build_rotary_shaft.py`.

## Notes

Different GstarCAD 3D versions may expose different COM ProgIDs. If the software
uses a SolidWorks-compatible API, `SldWorks.Application` may also work.
