# SlideLib

PowerPoint 덱 여러 개에 흩어진 슬라이드를 한 곳에 모아, 어느 덱에 어떤 판(Rev)이 들어 있는지 추적하고 구버전을 최신으로 바꿔 주는 개인용 슬라이드 라이브러리입니다.

덱을 수십 개 관리하면서 같은 슬라이드를 고쳐 가며 다시 쓰는 사람을 위한 도구입니다. 덱이 몇 개뿐이라면 필요하지 않습니다.

## 하는 일

- **스캔 = 등록**: 지정한 폴더의 `.pptx` 를 읽어 슬라이드를 라이브러리에 등록하고, 슬라이드마다 ID 와 Rev 를 붙입니다
- **사용처**: 슬라이드마다 어느 덱의 몇 번째 장에 어떤 Rev 로 들어 있는지 보여 줍니다 (최신 / 구버전 / 덱에서 고침 / 충돌)
- **최신으로 교체**: 교체 대상으로 정한 폴더의 덱에서 구버전을 최신 Rev 로 바꿉니다. 덱은 먼저 백업합니다
- **덱 빌더**: 라이브러리의 슬라이드를 골라 새 덱을 만듭니다. 다음에 넣을 만한 슬라이드를 추천합니다
- **비슷한 슬라이드 · 뜻으로 찾기**: 글이 비슷하거나 덱에서 함께 쓰인 슬라이드를 찾습니다
- **열린 덱에 넣기**: PowerPoint 에 열려 있는 덱에 라이브러리의 슬라이드를 바로 넣습니다
- **한눈에 보이는 상태**: 목록의 칸마다 번호 옆에 상태를 적습니다. 폴더·파일을 고르면 그곳에 든 것이 최신인지 구버전인지와 그 Rev 를 쓰는 곳의 수, 그 밖의 보기에서는 Rev 의 수와 아직 쓰이고 있는 옛 Rev (`구버전 R01 3개`)
- **밝은 화면 · 어두운 화면**: Windows 설정을 따르거나 [⋯] → 화면 색 에서 고릅니다

## 필요한 것

- Windows, 데스크톱 PowerPoint (슬라이드 추출·교체·썸네일에 PowerPoint 를 씁니다)
- Python 3.12 이상

## 설치와 실행

```
pip install -r requirements.txt
python slidelib_app.py
```

가상 환경을 권합니다. 이 폴더에 `.venv` 를 만들면(`python -m venv .venv` 뒤 `.venv\Scripts\pip install -r requirements.txt`) bat 파일들이 그것을 먼저 씁니다. exe 도 가상 환경에서 만들어야 PC 에 깔린 다른 패키지가 딸려 들어가지 않습니다.

`SlideLib 실행.bat` 을 더블클릭해도 됩니다. 처음 켜면 마법사가 라이브러리 폴더, 발표자료 폴더, 분류 규칙을 묻습니다.

exe 하나로 묶으려면 `SlideLib exe 만들기.bat` 을 실행합니다 (`dist\SlideLib.exe`).

## 자료가 놓이는 곳

| 무엇 | 어디 |
|---|---|
| 설정 | 코드(또는 exe) 옆의 `slidelib_config.json` |
| 슬라이드 원본·썸네일·대장 | 마법사에서 고른 라이브러리 폴더 (`slides`, `thumbs`, `_index`) |
| 임베딩 모델 (선택) | `%LOCALAPPDATA%\SlideLib\models` |

슬라이드의 내용은 PC 밖으로 보내지 않습니다. 인터넷에 접속하는 것은 [모델 받기]를 눌렀을 때 임베딩 모델(약 120MB)을 Hugging Face 에서 내려받는 한 번뿐입니다. 모델이 없어도 글자 유사도만으로 동작합니다.

## 알아 둘 것

- 덱 파일에 슬라이드 태그(ID, Rev, 내용 해시)를 적습니다. 교체·태그 기록 전에 덱을 라이브러리의 `_backup` 에 복사해 둡니다
- 화면과 메시지는 한국어입니다
- 슬라이드가 많으면 메모리를 꽤 씁니다 (썸네일을 목록에 올려 두기 때문에 2,600장에 약 1.5GB)
- 개인이 쓰려고 만든 도구입니다. 중요한 덱에 쓰기 전에 사본으로 먼저 시험해 보세요

## 라이선스

MIT ([LICENSE](LICENSE)). exe 로 묶어 배포할 때는 함께 담기는 PySide6(Qt, LGPL)의 고지를 같이 넣어야 합니다.

## 쓰는 것

- [PySide6](https://doc.qt.io/qtforpython/) (LGPL), pywin32, lxml, openpyxl, numpy, ONNX Runtime, tokenizers
- 임베딩 모델: [intfloat/multilingual-e5-small](https://huggingface.co/intfloat/multilingual-e5-small) (MIT) — 저장소에는 들어 있지 않고, 사용자가 받을 때 내려받습니다
