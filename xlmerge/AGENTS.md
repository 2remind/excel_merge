# xlmerge

**Parent context:** `../AGENTS.md`  
**Generated:** 2026-12-06 · **Updated:** 2026-12-06

## Purpose
프로그램 본체입니다. 화면(`ui`)과 처리 모듈이 나뉘어 있습니다.

## Key Files
| File | 설명 |
|---|---|
| `merge.py` | 취합(결과 저장)과 미리보기 표 |
| `reader.py` | 시트를 한 번만 훑어 제목행·데이터행·병합 정보 읽기 |
| `sources.py` | 취합 대상 파일과 시트 정하기 |
| `options.py` | 취합 설정과 입력값 검사 |
| `recover.py` | openpyxl로 못 여는 파일을 엑셀로 xlsx 변환 |
| `filelist.py` | 파일 목록 순서 바꾸기(화면과 분리) |
| `ui.py` | 화면. 취합·미리보기는 백그라운드 스레드 |
| `updater.py` | 새 버전 확인 |
| `errors.py` | 사용자에게 보여 줄 `AppError` |

## For AI Agents

### Working In This Directory
- 수식은 계산된 값으로 가져옵니다.
- 데이터 중간의 빈 행은 유지합니다.
- 취합 중에도 창이 멈추지 않아야 합니다.
- 새 버전 확인은 인터넷이 안 되거나 응답이 이상하면 조용히 넘어가야 합니다.

### Common Patterns
- 화면에서 떼어 시험할 수 있는 로직은 별도 모듈에 둡니다.

## Dependencies

### Internal
- `ui` → `merge`, `sources`, `options`, `filelist`; `merge` → `reader`, `recover`

### External
- openpyxl, customtkinter, tkinterdnd2, pywin32

## Manual Notes

이 제목 아래의 내용은 사람이 적은 것으로, 다시 생성할 때 보존합니다.
