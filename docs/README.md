# jakal_hwpx docs

이 폴더는 `jakal_hwpx`의 공개 API 문서를 보관합니다. 루트 [HWPX_MODULE.md](../HWPX_MODULE.md)는 전체 인덱스이고, 이 폴더의 문서는 클래스별 세부 설명을 맡습니다.

## 문서 목록

| 문서 | 설명 |
|---|---|
| [architecture.md](./architecture.md) | 공개 façade와 내부 모델·codec·package 계층의 책임 경계를 설명합니다. 유지보수나 기여 작업을 시작할 때 봅니다. |
| [hancom-document.md](./hancom-document.md) | `Document` 공통 문서 모델과 `HancomDocument` 호환 별칭을 설명합니다. |
| [word-document.md](./word-document.md) | `WordDocument(Document)`의 원본 보존, Word 전용 편집, 파이썬 기반 HWP/HWPX 변환을 설명합니다. |
| [docx-fidelity-benchmark.md](./docx-fidelity-benchmark.md) | 직접 생성한 대표 DOCX와 현재 변환 재현 범위를 기록합니다. |
| [docx-word-corpus.md](./docx-word-corpus.md) | 실제 Word 재저장을 거친 복합 문서 코퍼스의 검증 방법과 남은 차이를 기록합니다. |
| [docx-group-story-roundtrip.md](./docx-group-story-roundtrip.md) | 그룹 도형, 캡션, 머리말·꼬리말과 바탕쪽의 반복 왕복 검증을 기록합니다. |
| [hwpx-document.md](./hwpx-document.md) | `HwpxDocument`의 HWPX package, XML part, selector, append API, validation API를 설명합니다. HWPX 내부 구조를 직접 다룰 때 봅니다. |
| [hwp-document.md](./hwp-document.md) | `HwpDocument`의 HWP 전용 객체 API를 설명합니다. 기존 `.hwp`를 직접 편집하거나 HWP native wrapper를 써야 할 때 봅니다. |
| [bridge-and-binary.md](./bridge-and-binary.md) | `HwpHwpxBridge`와 `HwpBinaryDocument`를 설명합니다. 변환 경로를 고정하거나 HWP stream/record를 조사할 때 봅니다. |
| [hwpx2py.md](./hwpx2py.md) | HWPX를 입력으로 받아 같은 문서를 만드는 Python 스크립트를 생성하는 `hwpx2py` 도구를 설명합니다. |
| [hwp2py.md](./hwp2py.md) | HWP를 입력으로 받아 HWP 작성 스크립트를 생성하는 `hwp2py` 도구를 설명합니다. |

## 이미지

| 파일 | 설명 |
|---|---|
| [images/basic-concept.svg](./images/basic-concept.svg) | README에서 쓰는 기본 사용 흐름 그림입니다. |
| [images/module-layers.svg](./images/module-layers.svg) | `HancomDocument`, `HwpxDocument`, `HwpDocument`의 레이어 관계를 보여 주는 그림입니다. |

## 읽는 순서

처음 사용하는 경우에는 [hancom-document.md](./hancom-document.md)를 먼저 보면 됩니다. 포맷별 세부 제어가 필요해지면 [hwpx-document.md](./hwpx-document.md)나 [hwp-document.md](./hwp-document.md)로 내려갑니다. 손상 원인 분석은 [bridge-and-binary.md](./bridge-and-binary.md)에서 시작하고, 샘플 문서를 재현 가능한 Python 코드로 바꿔 비교하려면 HWPX는 [hwpx2py.md](./hwpx2py.md), HWP는 [hwp2py.md](./hwp2py.md)를 보면 됩니다.
