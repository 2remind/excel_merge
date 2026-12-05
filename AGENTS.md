# excel_merge

**Generated:** 2026-12-06 · **Updated:** 2026-12-06

## Purpose
여러 엑셀 파일(`.xlsx`·`.xlsm`·`.xls`)을 하나로 합치는 Windows 프로그램(엑셀 취합 도우미)입니다.

## Key Files
| File | 설명 |
|---|---|
| `excel_merge.py` | 얇은 진입점 |
| `build.bat` | PyInstaller로 `dist\excel_merge.exe` 빌드 |
| `version.json` | 새 버전 확인용 정보 |
| `pyproject.toml` | pytest 설정 |
| `requirements.txt / requirements-dev.txt` | 실행 / 개발 의존성 |

## Subdirectories
| Directory | 설명 |
|---|---|
| `xlmerge/` | 프로그램 코드 (`xlmerge/AGENTS.md`) |
| `tests/` | pytest 시험 (`tests/AGENTS.md`) |
| `docs/` | `change.md` 버전 이력, `superpowers/` 설계 문서 |
| `images/` | README 화면 사진 |

## For AI Agents

### Working In This Directory
- 버전 문자열은 `xlmerge/__init__.py`의 `__version__`과 `version.json`에 있습니다.
- 원본 엑셀의 내용과 속성을 바꾸지 않고, 원본 폴더에 복구본을 남기지 않습니다.
- `config.json`은 개인 설정이라 커밋하지 않습니다.

### Testing Requirements
- `pip install -r requirements-dev.txt` 후 `python -m pytest`

## Dependencies

### External
- openpyxl, customtkinter, tkinterdnd2, pywin32
- Microsoft Excel (`.xls`·손상 파일 복구에만 필요)

## Manual Notes

이 제목 아래의 내용은 사람이 적은 것으로, 다시 생성할 때 보존합니다.

- 작업 지침은 상위 작업 폴더의 `CLAUDE.md`(별도 저장소)를 따릅니다.
- 버전을 올려 푸시하기 전에 `version.json`, `README.md`, `docs/change.md`, `images/screenshot.png`를 살펴보고 필요한 것은 함께 커밋합니다.
- GitHub 릴리즈는 초안 릴리즈에 새 파일을 먼저 올리고, 소스와 `version.json`을 푸시한 다음 바로 게시합니다.
- 릴리즈 파일 이름은 `excel_merge_v버전.exe`입니다.
