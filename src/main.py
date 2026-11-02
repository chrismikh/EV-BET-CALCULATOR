from __future__ import annotations

import os
import sys
import argparse
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QApplication

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

try:
    from src.main_window import MainWindow
    from src.paths import APP_NAME, APP_VERSION
except ModuleNotFoundError:
    from main_window import MainWindow
    from paths import APP_NAME, APP_VERSION


def main():
    parser = argparse.ArgumentParser(description=APP_NAME)
    parser.add_argument("--smoke-test", metavar="RESULT_JSON", help="run an offline application self-test and write its result")
    args = parser.parse_args()
    if args.smoke_test:
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    if args.smoke_test:
        try:
            from src.smoke_test import run_smoke_test
        except ModuleNotFoundError:
            from smoke_test import run_smoke_test
        return run_smoke_test(app, args.smoke_test)
    win = MainWindow()
    win.show()
    # Authentication and the initial fetch run after the responsive window appears.
    QTimer.singleShot(0, lambda: win.refresh_data(force=True))
    return app.exec()


if __name__ == '__main__':
    sys.exit(main())
