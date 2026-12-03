# Third-party notices

SlideLib itself is released under the MIT License (see [LICENSE](LICENSE)).

`SlideLib.exe` is built with PyInstaller and bundles the components below. Each remains under its own license. This file is a summary for convenience, not legal advice; the full license texts are available from each project.

| Component | Version in the release build | License | Project |
|---|---|---|---|
| Python | 3.14 | PSF License | https://www.python.org/ |
| PySide6, Shiboken6 (Qt for Python) | 6.12.0 | LGPL-3.0-only (also offered under GPL-2.0 / GPL-3.0 / commercial) | https://doc.qt.io/qtforpython/ |
| Qt | 6.12 | LGPL-3.0-only (also offered under GPL / commercial) | https://www.qt.io/ |
| NumPy | 2.5.5 | BSD-3-Clause (with bundled parts under 0BSD, MIT, Zlib, CC0-1.0) | https://numpy.org/ |
| ONNX Runtime | 1.32.0 | MIT | https://onnxruntime.ai/ |
| tokenizers | 0.23.3 | Apache-2.0 | https://github.com/huggingface/tokenizers |
| lxml | 6.1.3 | BSD-3-Clause | https://lxml.de/ |
| openpyxl, et_xmlfile | 3.1.5, 2.0.0 | MIT | https://openpyxl.readthedocs.io/ |
| pywin32 | 312 | PSF License | https://github.com/mhammond/pywin32 |
| PyInstaller bootloader | 6.22.3 | GPL-2.0-or-later with an exception that allows distributing the built program under any license | https://pyinstaller.org/ |

## Qt and PySide6 (LGPL)

SlideLib uses Qt through PySide6 under the LGPL version 3. The Qt and PySide6 libraries inside the exe are unmodified copies of the official PyPI packages. Their source code is available from https://download.qt.io/ and https://code.qt.io/. The text of the LGPL-3.0 is at https://www.gnu.org/licenses/lgpl-3.0.html.

You can rebuild the program against a different or modified version of Qt/PySide6: the complete source of SlideLib is in this repository, and `SlideLib exe 만들기.bat` builds the exe from it (install the PySide6 you want into the Python environment first).

## Not bundled

- The embedding model [intfloat/multilingual-e5-small](https://huggingface.co/intfloat/multilingual-e5-small) (MIT) is not part of the exe or this repository. It is downloaded from Hugging Face only when the user asks for it.
- Microsoft PowerPoint is required but is not included. PowerPoint is a trademark of Microsoft; SlideLib is not affiliated with or endorsed by Microsoft.
