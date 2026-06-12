import math

import pythoncom
import win32com.client


PROGID = "SldWorks.Application"


SHAFT = {
    "name": "rotary_shaft_group_1",
    "material": "40Cr",
    "heat_treatment": "HRC30-35",
    "default_chamfer": 0.5,
    "segments": [
        # Fill from left to right after checking the imported drawing.
        # length_mm, diameter_mm
        (10.0, 10.0),
        (17.0, 8.0),
        (36.0, 14.0),
        (19.0, 10.0),
        (12.0, 8.0),
    ],
    "threads": [
        {"end": "left", "spec": "M10x1-6h"},
        {"end": "right", "spec": "M10x1-6h"},
    ],
    "cross_holes": [
        # x_from_left_mm, diameter_mm
        (27.0, 8.0),
        (58.0, 8.0),
    ],
}


def connect_app(progid=PROGID):
    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject(progid)
    except Exception:
        app = win32com.client.Dispatch(progid)
    try:
        app.Visible = True
    except Exception:
        pass
    return app


def make_revolve_profile(segments):
    x = 0.0
    points = [(0.0, 0.0)]
    for length, diameter in segments:
        radius = diameter / 2.0
        points.append((x, radius))
        x += length
        points.append((x, radius))
    points.append((x, 0.0))
    points.append((0.0, 0.0))
    return points


def print_manual_feature_plan():
    points = make_revolve_profile(SHAFT["segments"])
    print("Rotary shaft feature plan")
    print(f"Material: {SHAFT['material']}")
    print(f"Heat treatment: {SHAFT['heat_treatment']}")
    print("\nRevolve half profile points, unit mm:")
    for x, y in points:
        print(f"  ({x:.3f}, {y:.3f})")

    print("\nThen add:")
    for thread in SHAFT["threads"]:
        print(f"  thread at {thread['end']}: {thread['spec']}")
    for x, diameter in SHAFT["cross_holes"]:
        print(f"  cross hole: x={x:.3f}, diameter={diameter:.3f}")
    print(f"  default chamfer: {SHAFT['default_chamfer']} x 45deg")


def main():
    app = connect_app()
    print("Connected CAD application:", app)

    # API calls differ by GstarCAD 3D version. Keep the first version conservative:
    # print the exact feature plan after COM connection, then map calls after the
    # detected ProgID/object model is confirmed.
    print_manual_feature_plan()

    # Typical SolidWorks-compatible flow to implement after confirming templates:
    # 1. app.NewDocument(part_template, 0, 0, 0)
    # 2. select Front Plane
    # 3. SketchManager.InsertSketch(True)
    # 4. create centerline and profile lines from make_revolve_profile()
    # 5. FeatureManager.FeatureRevolve2(...)
    # 6. add cut-extrudes for cross holes
    # 7. add chamfers and cosmetic threads


if __name__ == "__main__":
    main()
