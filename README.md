# 명세서 대사 프로그램

https://github.com/user-attachments/assets/0a854257-6a09-4f5f-9f46-f6080cd82ebe

전월 말 **거래처별 미지급금 명세서**와 당월 **더존 전표 Excel**을 맞춰 보고 **당월 말 명세서 초안**을 만드는 Windows용 도구. 확실한 것만 자동으로 맞추고, 사람이 봐야 할 것은 이유와 함께 골라 줌.

**[PayableRecon.exe 다운로드](https://github.com/hooya92/payable-reconciliation/releases/download/download-latest/PayableRecon.exe)** (설치 없이 바로 실행)

## 사용법

1. **파일 추가**: 전월 말 명세서와 당월 더존 원장. 회계월은 자동 인식
2. **대사 시작**: 맞는 건 자동 대사, 나머지는 `검토 필요`. 항목을 누르면 사유 표시
3. **당월 명세서 생성**: 전월 명세서와 같은 양식의 새 파일로 저장

미지급금 계정코드 기본값은 `25301`. 여러 개면 쉼표로 구분.

## 결과 파일

시트는 `YY.MM 당월명세서`, `검토필요`, `대사상세` 3개. 뒤의 두 개는 근거용이라 검토 후 지워도 됨. 거래처 소계는 `전월 합계 + 당월 대변 − 당월 차변`.

행마다 **처리상태** 열에 결과 표시:

| 처리상태 | 뜻 |
|---|---|
| `자동 대사` | 금액·거래처·적요가 유일하게 맞아 상쇄(적요의 월만 다른 쌍 포함). 상대 행 번호 표시 |
| `대차 후보` | 합계가 0인 묶음. 확정 아님 |
| `확인 필요` · `오타 의심` | 부분지급, 거래처명·코드 차이, 금액 자릿수 의심 |
| `원장 단독` · `당월 신규` | 전월에 대응 건이 없는 지급 · 새로 생긴 청구 |
| `✓ 검산 일치` | 거래처 소계 검산 결과 |

## 입력 파일

| | 더존 원장 | 전월 명세서 |
|---|---|---|
| `.xlsx` | O | O |
| `.xlsm` · `.xls` | O | 대사만 가능 |
| `.xlsb` · `.csv` 등 | X | X |

- 읽을 수 없는 행은 원래 모습대로 두고 대사에서만 제외한 뒤 목록으로 알림
- 시트 보호, 엑셀 표, 이미지·차트, 이미 있는 당월 시트, 명세서 여러 개는 사유를 알리고 중단

## 안전 원칙

- 더존 ERP를 직접 조작하지 않음
- 입력 Excel은 읽기 전용. 결과는 항상 별도 파일
- 실제 회사 데이터는 GitHub에 올리지 않음

## 시스템 흐름

![시스템 흐름](docs/payable-reconciliation-architecture.svg)

[확대해서 보기 (HTML)](docs/payable-reconciliation-architecture.html) · 구조와 설계 원칙은 [ARCHITECTURE.md](ARCHITECTURE.md)를 참고하세요.

> 현재는 합성 데이터 기준으로 개발합니다. 첫 실파일 검증에서 더존·명세서 구조와 업무 예외를 확인한 뒤 규칙을 보강합니다.

## 개발

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py                                    # 실행
python -m unittest discover -s tests -v          # 테스트
python -m tests.synthetic_adversarial_factory    # 가상 데이터: 지저분한 입력, 애매한 케이스
python -m tests.synthetic_douzone_raw_factory    # 가상 데이터: 정상 더존 Raw
```
