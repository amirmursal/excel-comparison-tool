"""NH Dental desktop app. The same app as Imagen Batch with the NH carriers.

    NHDental.exe                        the app
    NHDental.exe --self-test out.json   checks this computer, without a window
"""

import multiprocessing
import os
import sys

if not getattr(sys, "frozen", False):
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from desktop.app import main  # noqa: E402
from desktop.editions import NH  # noqa: E402

if __name__ == "__main__":
    multiprocessing.freeze_support()  # must be first: reading processes start here too
    sys.exit(main(NH))
