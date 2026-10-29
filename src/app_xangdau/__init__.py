def main() -> None:
    import runpy
    import sys
    from pathlib import Path

    folder = Path(__file__).resolve().parents[2] / "XangDau_by_Dustin"
    sys.path.insert(0, str(folder))
    runpy.run_path(str(folder / "app.py"), run_name="__main__")
