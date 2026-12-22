# 이 저장소에서 일할 때 (Claude용 안내)

쿠팡 로켓배송 의류 발주 파일을 발주서·바코드 파일로 정리하는 도구와 사이트입니다. 회사 직원들이 씁니다.

## 꼭 지킬 것

- 답은 **한국어**로.
- **모르거나 애매한 건 실행하기 전에 무조건 먼저 물어보기.** 박스 장수·무게·색 같은 숫자를 임의로 정하지 말 것.
- 결과를 부풀리지 말고 확인한 것과 못 한 것을 그대로 말하기.
- 쿠팡 원본 파일과 결과 엑셀은 **커밋하지 않기** (`.gitignore`). 원본에는 매입가와 회송담당자 이름·연락처·주소가 있음. 결과 파일에도 이 정보는 절대 넣지 않기.
- 이 저장소는 **공개**입니다 (사이트 때문에). 발주 내용, 직원·거래처 개인정보, 비밀번호를 코드·문서·커밋 메시지에 쓰지 않기.
- `main`에 바로 올리지 말고 **브랜치 → Pull Request** 로. 대표가 확인 후 합침.
- `vendor/`는 건드리지 않기.

## 구조

- `tool/build.py` 메인: `python3 tool/build.py 결과.xlsx 날짜 입고예정일 원본.xlsx [추가.xlsx …]`
  - 날짜: `auto`(오늘 MMDD) / `등록일`(발주등록일, 섞이면 가장 빠른 날) / `MMDD`
- `tool/order.py` 박스 기준표·박스 나누기·색상·이름 줄이기, `tool/parse.py` 상품명 분리, `tool/weights.py` 옷 무게(kg), `tool/barcode_xls.py` 바코드 .xls
- `tool/verify.py` 발주서 검사: `python3 tool/verify.py 결과.xlsx 바코드.xls 원본.xlsx [원본2 …]`. 수량·섞임·장수/무게·9박스·상품목록=바코드·개인정보를 봄. **build.py의 계산을 가져다 쓰지 말 것** (따로 검사해야 의미가 있음. 기준표·무게표·`parse`만 같이 씀). 사이트가 만들 때마다 돌려 결과 카드와 작업 기록 ✅/❌로 보여 줌. `tool/xls_read.py`는 브라우저에 xlrd가 없어서 바코드 .xls를 직접 읽음
- `tool/version.py` 규칙 버전: 발주서 결과에 영향을 주는 파일(build·order·parse·weights·barcode_xls·items.py·items.json) 내용으로 만든 7자리 번호. 점검 시트 H1과 작업 기록에 남음. `python3 tool/version.py 번호`로 어느 커밋 규칙인지 찾음. 결과에 영향을 주는 파일을 새로 만들면 `RULE_FILES`에 넣을 것
- `tool/golden.py` 정답 파일 비교 (대표 결정 12/22). 정답은 **비공개** 저장소 `coupang-order-history`의 `golden/`에 둠 (원본은 발주서에 쓰는 칸만 남긴 것, 매입가·회송담당자 없음). 이 공개 저장소에는 넣지 않기
- `tool/info.py` 사이트에서 올린 파일을 미리 훑어 요약(발주등록일·센터·장수·입고일·발주번호)만 돌려줌
- `tool/items.py` 사이트에서 등록한 새 품목(`tool/items.json`)을 읽음. 기존 규칙으로 옷 종류를 못 찾은 상품에만 씀. `items.json`은 사이트의 [새 품목 등록]이 담당자 열쇠로 `main`에 바로 저장함 (대표 결정 12/18, 이 파일만 예외)
- 작업 기록: 사이트가 만든 결과 파일을 담당자 열쇠로 **비공개** 저장소 `coupang-order-history`의 `jobs/`·`index.json`에 바로 저장함 (대표 결정 12/21, 결과 파일을 저장하는 유일한 예외. 이 공개 저장소에는 여전히 넣지 않기)
- `sw.js` 사이트가 두 번째부터 빨리 켜지게 `vendor/` 파일만 브라우저에 저장. `vendor/`를 바꾸면 안의 `CACHE` 이름을 올릴 것
- `index.html` 사이트. 브라우저(Pyodide)에서 `tool/` 파일을 그대로 불러 실행함. `tool/`을 고치면 사이트도 바뀜.

## 고친 뒤 확인

1. 쿠팡 원본으로 `build.py`를 돌려 `확인필요 0건`, 합계가 원본 발주수량과 같은지 확인. 그 결과로 `verify.py`도 돌려 전부 통과하는지 확인.
2. **규칙(`version.py`의 `RULE_FILES`)을 바꿨으면 정답 비교를 꼭 돌리기**: 비공개 저장소를 받아서 `python3 tool/golden.py run <coupang-order-history>/golden`. 달라진 곳을 그대로 보고하고, 일부러 바꾼 것인지 대표에게 물어보기. 대표가 맞다고 하면 `golden.py accept`로 정답을 새로 저장해서 비공개 저장소에 올림. 대표 확인 없이 accept 하지 말 것
3. `index.html`이나 `tool/`을 바꿨으면 사이트를 로컬에서 띄워(`python3 -m http.server`) 파일을 올려 보고 결과가 명령어 결과와 같은지 확인.
