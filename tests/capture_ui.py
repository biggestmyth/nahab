from __future__ import annotations

import argparse
from pathlib import Path

from PIL import ImageGrab

from death_proccer.app import DeathOpreatorApp


def main() -> None:
    parser = argparse.ArgumentParser(description="Capture deterministic Windows UI evidence")
    parser.add_argument("output_dir", type=Path)
    parser.add_argument("--width", type=int, default=1080)
    parser.add_argument("--height", type=int, default=760)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)

    app = DeathOpreatorApp()
    app.geometry(f"{args.width}x{args.height}+40+40")
    app.update_idletasks()

    def bounds() -> tuple[int, int, int, int]:
        app.update_idletasks()
        left = app.winfo_rootx()
        top = app.winfo_rooty()
        return (left, top, left + app.winfo_width(), top + app.winfo_height())

    def capture_uif() -> None:
        app.update()
        ImageGrab.grab(bbox=bounds()).save(args.output_dir / "uif-tab.png")
        app.destroy()

    def capture_response() -> None:
        app.update()
        ImageGrab.grab(bbox=bounds()).save(args.output_dir / "response-tab.png")
        app.notebook.select(app.uif_tab)
        app.after(500, capture_uif)

    def capture_request() -> None:
        app.lift()
        app.update()
        ImageGrab.grab(bbox=bounds()).save(args.output_dir / "request-tab.png")
        app.notebook.select(app.response_tab)
        app.after(500, capture_response)

    app.after(1500, capture_request)
    app.mainloop()


if __name__ == "__main__":
    main()
