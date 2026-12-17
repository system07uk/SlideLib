# SlideLib

**English** · [한국어](#한국어)

A personal slide library for PowerPoint. It collects the slides scattered across your decks into one place, tracks which revision of each slide sits in which deck, and replaces outdated copies with the latest one.

It is for people who maintain dozens of decks and keep reusing and editing the same slides. If you only have a few decks, you do not need it.

![Library tab, dark mode](docs/library-dark.png)

## What it does

- **Scan = register.** Point it at your presentation folders. Content slides get an ID and a revision number (covers, tables of contents, section dividers, blank and video/audio slides are skipped). In the folders you mark as updatable, a hidden tag is written into the decks so a slide can still be recognised after it is edited or copied; decks elsewhere are only read.
- **Where is it used.** For each slide: which decks contain it, at which position, and whether that copy is the latest revision, an older one, edited in the deck, or in conflict.
- **Replace with the latest.** Swap outdated slides in your working decks, after a side-by-side comparison. Decks are backed up first and a replacement can be undone.
- **Deck builder.** Pick slides from the library to assemble a new deck. It suggests what to add next, based on how slides were used together in past decks.
- **Similar slides and search by meaning.** Finds slides with similar text, or slides that were used together, even when the wording differs.
- **Works with open PowerPoint.** Insert a library slide into the deck you are editing, find the slide you are looking at, and scan decks without closing them.
- **Light and dark mode.** Follows the Windows setting, or choose one.
- **English and Korean.** The interface follows the Windows display language; switch any time under `⋯` → `Language · 언어`.

| A deck, slide by slide | Before replacing |
|---|---|
| ![Deck view](docs/deck-view.png) | ![Compare](docs/compare.png) |
| **Deck builder with suggestions** | **Everything that is out of date** |
| ![Deck builder](docs/deck-builder.png) | ![Status tab](docs/status.png) |

The screenshots use made-up example decks.

## Download

Get `SlideLib.exe` from the [Releases](https://github.com/system07uk/SlideLib/releases) page. No installation is needed. On first start, a setup wizard asks for a library folder and your presentation folders.

- Requires **Windows** and **desktop PowerPoint** (PowerPoint is used to extract slides, replace them, and render thumbnails).
- The exe is not code-signed, so Windows SmartScreen may warn on first run ("More info" → "Run anyway").
- **The interface is available in English and Korean.** It starts in the Windows display language. To change it, use `⋯` → `Language · 언어` in the main window, or the button at the bottom left of the setup wizard; the program restarts in the new language.
- Slide content never leaves your PC. The only network access is a one-time download of a small embedding model (about 120 MB, from Hugging Face) when you press the "get model" button; the program works without it.
- It is a personal tool. Try it on copies before using it on decks that matter.

To run from source: `pip install -r requirements.txt`, then `python slidelib_app.py` (Python 3.12 or later).

Licensed under MIT. Third-party components bundled in the exe are listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

---

## 한국어

PowerPoint 덱 여러 개에 흩어진 슬라이드를 한 곳에 모아, 어느 덱에 어떤 판(Rev)이 들어 있는지 추적하고 구버전을 최신으로 바꿔 주는 개인용 슬라이드 라이브러리입니다.

덱을 수십 개 관리하면서 같은 슬라이드를 고쳐 가며 다시 쓰는 사람을 위한 도구입니다. 덱이 몇 개뿐이라면 필요하지 않습니다.

위의 화면 그림은 지어낸 예시 덱으로 만든 것입니다.

## 하는 일

- **스캔 = 등록**: 지정한 폴더의 `.pptx` 를 읽어 슬라이드를 라이브러리에 등록하고, 슬라이드마다 ID 와 Rev 를 붙입니다
- **사용처**: 슬라이드마다 어느 덱의 몇 번째 장에 어떤 Rev 로 들어 있는지 보여 줍니다 (최신 / 구버전 / 덱에서 고침 / 충돌)
- **최신으로 교체**: 교체 대상으로 정한 폴더의 덱에서 구버전을 최신 Rev 로 바꿉니다. 덱은 먼저 백업합니다
- **덱 빌더**: 라이브러리의 슬라이드를 골라 새 덱을 만듭니다. 다음에 넣을 만한 슬라이드를 추천합니다
- **비슷한 슬라이드 · 뜻으로 찾기**: 글이 비슷하거나 덱에서 함께 쓰인 슬라이드를 찾습니다
- **열린 덱에 넣기**: PowerPoint 에 열려 있는 덱에 라이브러리의 슬라이드를 바로 넣습니다
- **한눈에 보이는 상태**: 목록의 칸마다 번호 옆에 상태를 적습니다. 폴더·파일을 고르면 그곳에 든 것이 최신인지 구버전인지와 그 Rev 를 쓰는 곳의 수, 그 밖의 보기에서는 Rev 의 수와 아직 쓰이고 있는 옛 Rev (`구버전 R01 3개`)
- **밝은 화면 · 어두운 화면**: Windows 설정을 따르거나 [⋯] → 화면 색 에서 고릅니다
- **한국어 · English**: Windows 의 표시 언어를 따르고, [⋯] → `Language · 언어` 에서 바꿉니다 (첫 실행 마법사에서는 왼쪽 아래 단추). 바꾸면 프로그램이 다시 시작합니다

## 받아서 쓰기

[Releases](https://github.com/system07uk/SlideLib/releases) 에서 `SlideLib.exe` 를 받아 실행합니다. 설치는 필요 없습니다. 처음 켜면 마법사가 라이브러리 폴더, 발표자료 폴더, 분류 규칙을 묻습니다.

- Windows 와 데스크톱 PowerPoint 가 필요합니다 (슬라이드 추출·교체·썸네일에 PowerPoint 를 씁니다)
- 서명하지 않은 exe 라서 처음 실행할 때 Windows 가 경고할 수 있습니다 ("추가 정보" → "실행")
- 설정은 exe 옆의 `slidelib_config.json` 에 적힙니다 (고른 언어는 `slidelib_ui.json`). exe 를 둘 폴더를 하나 정해 두고 쓰세요

## 코드로 실행하기

Python 3.12 이상이 필요합니다.

```
pip install -r requirements.txt
python slidelib_app.py
```

가상 환경을 권합니다. 이 폴더에 `.venv` 를 만들면(`python -m venv .venv` 뒤 `.venv\Scripts\pip install -r requirements.txt`) bat 파일들이 그것을 먼저 씁니다. exe 도 가상 환경에서 만들어야 PC 에 깔린 다른 패키지가 딸려 들어가지 않습니다.

`SlideLib 실행.bat` 을 더블클릭해도 됩니다.

exe 하나로 묶으려면 `SlideLib exe 만들기.bat` 을 실행합니다 (`dist\SlideLib.exe`).

## 자료가 놓이는 곳

| 무엇 | 어디 |
|---|---|
| 설정 | 코드(또는 exe) 옆의 `slidelib_config.json`, 고른 언어는 `slidelib_ui.json` |
| 슬라이드 원본·썸네일·대장 | 마법사에서 고른 라이브러리 폴더 (`slides`, `thumbs`, `_index`) |
| 임베딩 모델 (선택) | `%LOCALAPPDATA%\SlideLib\models` |

슬라이드의 내용은 PC 밖으로 보내지 않습니다. 인터넷에 접속하는 것은 [모델 받기]를 눌렀을 때 임베딩 모델(약 120MB)을 Hugging Face 에서 내려받는 한 번뿐입니다. 모델이 없어도 글자 유사도만으로 동작합니다.

## 알아 둘 것

- 교체 대상으로 정한 폴더의 덱에는 슬라이드 태그(ID, Rev, 내용 해시)를 적습니다. 그 밖의 덱은 읽기만 합니다. 교체·태그 기록 전에 덱을 라이브러리의 `_backup` 에 복사해 두며, 최근 7일의 백업은 용량 한도를 넘어도 지우지 않습니다
- 라이브러리 파일을 옮기다 프로그램이 꺼지면 다음에 켤 때 되돌립니다. 제자리를 알 수 없는 파일은 지우지 않고 라이브러리의 `_recovered` 폴더에 둡니다
- 화면과 메시지는 한국어와 영어 두 가지입니다. 문구는 코드에 한국어로 적혀 있고 영어는 `slidelib_i18n_en.py` 에 있습니다. 대장에 적는 값(상태·작업 이름 등)은 언어와 상관없이 같아서, 언어를 바꿔도 같은 라이브러리를 그대로 씁니다. 다만 개정 메모처럼 그때그때 적히는 글은 적을 때의 언어로 남습니다
- 슬라이드가 많으면 메모리를 꽤 씁니다 (썸네일을 목록에 올려 두기 때문에 2,600장에 약 1.5GB)
- 개인이 쓰려고 만든 도구입니다. 중요한 덱에 쓰기 전에 사본으로 먼저 시험해 보세요

## 라이선스

MIT ([LICENSE](LICENSE)). exe 에 함께 담기는 것들의 라이선스는 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) 에 적었습니다.

## 쓰는 것

- [PySide6](https://doc.qt.io/qtforpython/) (LGPL), pywin32, lxml, openpyxl, numpy, ONNX Runtime, tokenizers
- 임베딩 모델: [intfloat/multilingual-e5-small](https://huggingface.co/intfloat/multilingual-e5-small) (MIT) — 저장소에는 들어 있지 않고, 사용자가 받을 때 내려받습니다
