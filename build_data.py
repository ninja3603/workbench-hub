# -*- coding: utf-8 -*-
"""
build_data.py
업무용 AI 시각화·오피스 허브(WORKBENCH v2) 자동 데이터 빌더

[기능]
현재 폴더(또는 --input-dir)의 NotebookLM 분석 DOCX 3종을 무손실 파싱하여
1) data/excel.json    (엑셀 2단계 62개 + 3단계 보강 6개 = 68개)
2) data/hwp.json      (한글 2단계 62개 + 3단계 보강 3개 = 65개)
3) data/windows.json  (윈도우 2단계 45개 + 3단계 보강 5개 = 50개)
4) data/bundle_office.js (file:// 로컬 더블클릭 & 웹서버 겸용 번들)
을 생성하고 누락·오류 0건 검증 리포트를 출력합니다.

[실행 방법]
python build_data.py
"""
import os
import re
import sys
import json
import argparse
import docx


def detect_badges(text_blob: str, is_step3: bool = False):
    badges = []
    if is_step3:
        badges.append('3차 보강')
    t = text_blob
    if any(k in t for k in ['Win 11 전용', 'Windows 11 전용', 'Win11전용', 'Win11기능']):
        badges.append('Win11 전용')
    if any(k in t for k in ['365', '2019 이하', '구버전 엑셀']):
        badges.append('365/최신')
    if any(k in t for k in ['별도 설치', 'Microsoft Store']):
        badges.append('별도 설치')
    if any(k in t for k in ['보안망', '폐쇄망', '관리자 권한', '레지스트리']):
        badges.append('보안망 주의')
    if any(k in t for k in ['최초 1회']):
        badges.append('최초 1회 설정')
    return badges


def infer_excel_diagram(cat: str, title: str, copy_val: str, before: str, after: str) -> str:
    s = f"{cat} {title} {copy_val} {before} {after}"
    if any(k in s for k in ['인쇄', 'Ctrl + P', '한 페이지', '여백', '눈금선', '절사']):
        return '엑셀 인쇄·레이아웃'
    if any(k in s for k in ['스파크라인', '차트', 'Alt + F1', '조건부 서식', '데이터 막대', '경고']):
        return '엑셀 차트·시각화'
    if any(k in s for k in ['피벗', '필터', 'Ctrl + T', '중복', '정렬', '유효성', '나누기', '병합', 'Ctrl + E', '공백', '빈 셀']):
        return '엑셀 데이터·필터'
    if any(k in s for k in ['=', 'LOOKUP', 'SUMIFS', 'COUNTIFS', 'IFERROR', 'VSTACK', 'INDIRECT', '수식', 'F4', 'Alt + =', '연결하여']):
        return '엑셀 수식·조회'
    return '엑셀 셀·단축키'


def parse_excel_docx(path: str):
    doc = docx.Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    items = []
    cur = None

    header_re = re.compile(r'^(EX-\d+)\s*/\s*([^|]+?)\s*\|\s*(.+)$')
    for line in paras:
        m = header_re.match(line)
        if m:
            if cur:
                items.append(cur)
            cur = {
                'id': m.group(1).strip(),
                'tab': 'excel',
                'cat': m.group(2).strip(),
                'title': m.group(3).strip(),
                'copy': '',
                'tags': [],
                'diagramType': '',
                'before': '',
                'action': '',
                'after': '',
                'steps': '',
                'caution': '',
                'source': '2단계 정규'
            }
            continue
        if cur is None:
            continue
        if line.startswith('3단계.'):
            break
        if line.startswith('• 원클릭 복사값:'):
            cur['copy'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 검색 키워드:'):
            cur['tags'] = [t.strip() for t in line.split(':', 1)[1].split(',') if t.strip()]
        elif line.startswith('• 미니 예시 [적용 전(Before)]:'):
            cur['before'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 미니 예시 [적용 동작]:'):
            cur['action'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 미니 예시 [적용 후(After)]:'):
            cur['after'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 3단계 사용법:'):
            cur['steps'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 실무 주의점:'):
            cur['caution'] = line.split(':', 1)[1].strip()

    if cur:
        items.append(cur)

    for it in items:
        it['diagramType'] = infer_excel_diagram(it['cat'], it['title'], it['copy'], it['before'], it['after'])
        it['badges'] = detect_badges(f"{it['copy']} {it['caution']} {it['steps']}", is_step3=False)

    step3_specs = [
        {
            'id': 'EX-63',
            'cat': '데이터 정리·분석',
            'title': '빈 셀 골라 위로 밀기',
            'copy': 'F5 → [옵션 → 빈 셀] → Ctrl + - → [셀을 위로 밀기]',
            'tags': ['빈셀삭제', '빈줄제거', '위로밀기', '데이터압축', '정리'],
            'diagramType': '엑셀 데이터·필터',
            'before': '데이터 행 사이사이에 빈 셀·빈 줄이 불규칙하게 끼어 있음',
            'action': '범위 선택 → F5 → 옵션(빈 셀) → Ctrl + - → 셀을 위로 밀기',
            'after': '빈 셀만 골라 삭제되고 아래 데이터가 위로 당겨져 빈틈없이 정렬',
            'steps': '① 정리할 범위 선택 후 F5(또는 Ctrl+G) → [옵션 → 빈 셀] ② Ctrl + -(삭제) 입력 ③ [셀을 위로 밀기] 선택 후 확인',
            'caution': '행 전체가 아니라 일부 열만 빈 셀이 있을 때 위로 밀면 옆 열과 행 짝이 어긋나므로 주의하세요.'
        },
        {
            'id': 'EX-64',
            'cat': '데이터 정리·분석',
            'title': '셀 내 공백 일괄 제거',
            'copy': 'Ctrl + H → 찾을 내용: (공백 1칸) / 바꿀 내용: (비움) → 모두 바꾸기',
            'tags': ['띄어쓰기제거', '공백삭제', '이름정리', '찾아바꾸기', '데이터정제'],
            'diagramType': '엑셀 데이터·필터',
            'before': '"김 철 수" (이름·코드 사이에 불필요한 띄어쓰기가 혼재)',
            'action': '범위 선택 → Ctrl + H → 찾을 내용 스페이스 1회 → 바꿀 내용 공란 → 모두 바꾸기',
            'after': '"김철수" — 선택 범위 내 불필요한 공백이 1초 만에 일괄 제거됨',
            'steps': '① 공백을 없앨 열/범위만 선택 ② Ctrl + H에서 찾을 내용에 스페이스바 1번 입력 ③ 바꿀 내용은 비우고 [모두 바꾸기]',
            'caution': '영문 문장이나 주소처럼 단어 사이 띄어쓰기가 필요한 열은 빼고 성명·코드 열만 선택해 실행하세요.'
        },
        {
            'id': 'EX-65',
            'cat': '서식·인쇄·보고서',
            'title': '스파크라인 셀 미니추세',
            'copy': '[삽입] → [스파크라인] (꺾은선/열) 또는 Ctrl + Q',
            'tags': ['미니차트', '셀안그래프', '추세선', '다항목비교', '보고서시각화'],
            'diagramType': '엑셀 차트·시각화',
            'before': '항목이 8개를 넘어 일반 꺾은선 차트를 그리면 선이 겹쳐 판독 불가',
            'action': '추세 데이터 범위 선택 → [삽입 → 스파크라인] → 우측 빈 셀 지정',
            'after': '각 행 우측 끝 셀 안에 개별 추세선·막대 및 최고/최저점 자동 표시',
            'steps': '① 합계 열을 제외한 월별 숫자 범위 선택 ② [삽입 → 스파크라인] 또는 Ctrl + Q ③ 표시할 우측 빈 열 선택 후 높은 점/낮은 점 체크',
            'caution': '합계 열까지 포함해 그리면 마지막 점이 지나치게 높아 추세가 납작해지므로 반드시 합계 열은 제외하세요.'
        },
        {
            'id': 'EX-66',
            'cat': '수식·함수',
            'title': '연결하여 붙여넣기 연동',
            'copy': 'Ctrl + C → Ctrl + Alt + V → [연결하여 붙여넣기]',
            'tags': ['셀연동', '요약시트연결', '자동반영', '수식참조', '붙여넣기'],
            'diagramType': '엑셀 수식·조회',
            'before': '요약 시트에 값을 수기로 옮겨 원본 숫자를 고쳐도 요약표에 반영 안 됨',
            'action': '원본 셀 Ctrl + C → 요약 시트 셀에서 Ctrl + Alt + V → [연결하여 붙여넣기]',
            'after': '=원본시트!C88 형태로 자동 수식 연결 — 원본 변경 시 요약표 즉시 갱신',
            'steps': '① 원본 시트 셀(들)을 Ctrl + C 복사 ② 요약 시트 위치에서 Ctrl + Alt + V ③ 하단 [연결하여 붙여넣기] 클릭',
            'caution': '엑셀 통합 문서 내 시트·셀 연동용 기능이며, 한글·PPT 외부 연동용 카메라 기능과는 다릅니다.'
        },
        {
            'id': 'EX-67',
            'cat': '서식·인쇄·보고서',
            'title': '천·백만 단위 표시 절사',
            'copy': 'Ctrl + 1 → [사용자 지정] → #,##0, (천원) / #,##0,, (백만원)',
            'tags': ['단위절사', '천원단위', '백만원표시', '원본값유지', '예산표서식'],
            'diagramType': '엑셀 인쇄·레이아웃',
            'before': '예산액 1,250,000,000원 — 자릿수가 길어 표가 좁고 한눈에 안 들어옴',
            'action': '금액 범위 선택 → Ctrl + 1 → 사용자 지정에 #,##0,, (쉼표 2개) 입력',
            'after': '화면 표시는 1,250 (단위: 백만원), 실제 셀 원본값·합계 오차 0 유지',
            'steps': '① 금액 범위 선택 후 Ctrl + 1 ② [표시 형식 → 사용자 지정] 클릭 ③ 천 단위는 #,##0, / 백만 단위는 #,##0,, 입력',
            'caution': '화면 표시만 절사되고 실제 원본 숫자는 유지되므로, 반올림 합계 일치 여부는 표 하단 주석으로 안내하세요.'
        },
        {
            'id': 'EX-68',
            'cat': '단축키',
            'title': '통합 문서 전체 시트 검색',
            'copy': 'Ctrl + F → [옵션] → 범위: [통합 문서]',
            'tags': ['전체시트검색', '모든시트찾기', '통합문서검색', '다중시트', '키워드찾기'],
            'diagramType': '엑셀 셀·단축키',
            'before': '시트가 15개인 예산 파일에서 특정 품목이 어느 시트에 있는지 하나씩 찾는 상태',
            'action': 'Ctrl + F → [옵션] 클릭 → 범위를 "시트"에서 "통합 문서"로 변경 → 모두 찾기',
            'after': '15개 시트 전체에서 일치하는 셀 주소·시트명 목록이 하단에 한 번에 표시됨',
            'steps': '① Ctrl + F로 찾기 창 열기 ② 우측 [옵션] 클릭 후 범위를 [통합 문서]로 변경 ③ 검색어 입력 후 [모두 찾기] 클릭',
            'caution': '다음 검색 때도 통합 문서 범위가 유지되므로, 현재 시트만 찾을 때는 범위를 다시 [시트]로 돌려놓으세요.'
        }
    ]
    existing_ids = {x['id'] for x in items}
    for sp in step3_specs:
        if sp['id'] not in existing_ids:
            sp['tab'] = 'excel'
            sp['source'] = '3단계 보강'
            sp['badges'] = detect_badges(f"{sp['copy']} {sp['caution']}", is_step3=True)
            items.append(sp)
    return items


def parse_hwp_docx(path: str):
    doc = docx.Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    items = []
    cur = None

    header_re = re.compile(r'^\[(HW-\d+)\]\s*(.+)$')
    for line in paras:
        if line.startswith('Part 3.'):
            break
        m = header_re.match(line)
        if m:
            if cur:
                items.append(cur)
            cur = {
                'id': m.group(1).strip(),
                'tab': 'hwp',
                'cat': '',
                'title': m.group(2).strip(),
                'copy': '',
                'tags': [],
                'diagramType': '문단 텍스트 줄',
                'before': '',
                'action': '',
                'after': '',
                'steps': '',
                'caution': '',
                'source': '2단계 정규'
            }
            continue
        if cur is None:
            continue
        if line.startswith('1. ID 및 카테고리:'):
            val = line.split(':', 1)[1].strip()
            if '/' in val:
                cur['cat'] = val.split('/', 1)[1].strip()
        elif line.startswith('2. 카드 제목:'):
            cur['title'] = line.split(':', 1)[1].strip()
        elif line.startswith('3. 원클릭 복사값:'):
            cur['copy'] = line.split(':', 1)[1].strip()
        elif line.startswith('4. 검색 키워드'):
            cur['tags'] = [t.strip() for t in line.split(':', 1)[1].split(',') if t.strip()]
        elif line.startswith('5. 미니 예시 이미지'):
            body = line.split(':', 1)[1].strip()
            m_dt = re.search(r'\[도식 유형\]\s*([^|]+)', body)
            m_bf = re.search(r'\[적용 전[^\]]*\]\s*([^|]+)', body)
            m_ac = re.search(r'\[적용 동작\]\s*([^|]+)', body)
            m_af = re.search(r'\[적용 후[^\]]*\]\s*(.+)$', body)
            if m_dt:
                cur['diagramType'] = m_dt.group(1).strip()
            if m_bf:
                cur['before'] = m_bf.group(1).strip()
            if m_ac:
                cur['action'] = m_ac.group(1).strip()
            if m_af:
                cur['after'] = m_af.group(1).strip()
        elif line.startswith('6. 3단계 사용법:'):
            cur['steps'] = line.split(':', 1)[1].strip()
        elif line.startswith('7. 실무 주의점:'):
            cur['caution'] = line.split(':', 1)[1].strip()

    if cur:
        items.append(cur)

    for it in items:
        it['badges'] = detect_badges(f"{it['copy']} {it['caution']}", is_step3=False)

    step3_specs = [
        {
            'id': 'HW-63',
            'cat': '표·셀 편집',
            'title': '셀 안 여백 일괄 조정',
            'copy': 'F5 → P → 셀 탭 → [안 여백 지정] 체크',
            'tags': ['셀안여백', '표여백줄이기', '표크기축소', '글자여백', '표압축'],
            'diagramType': '표 격자',
            'before': '표 칸 안의 글자 위·아래·좌우 여백이 넓어 표가 불필요하게 커지고 다음 쪽으로 넘침',
            'action': '대상 셀 블록(F5) → P(표/셀 속성) → 셀 탭 → 안 여백 지정 체크 후 0~1mm 입력',
            'after': '지정한 모든 셀의 상하좌우 안 여백이 일괄 축소되어 표가 깔끔하게 한 페이지에 들어감',
            'steps': '1. 여백을 줄일 셀(또는 표 전체 F5×3) 블록 지정 → 2. P 눌러 [셀] 탭 이동 → 3. [안 여백 지정] 체크 후 왼쪽·오른쪽·위·아래 수치 입력',
            'caution': '여백을 0mm로 너무 바짝 줄이면 글자가 테두리 선에 붙어 보이므로 0.5~1mm 여유를 두는 것이 보기 좋습니다.'
        },
        {
            'id': 'HW-64',
            'cat': '쪽·레이아웃·인쇄',
            'title': '쪽번호 매기기·꼬임 복구',
            'copy': 'Ctrl+N, P (쪽번호) / 편집 > 조판 부호 지우기',
            'tags': ['쪽번호넣기', '페이지번호', '쪽번호사라짐', '새쪽번호삭제', '감추기해제'],
            'diagramType': 'A4 페이지 분할',
            'before': '타인 문서를 합친 뒤 중간에서 쪽번호가 사라지거나 1번으로 다시 초기화되어 엉킴',
            'action': '편집 > 조판 부호 지우기(새쪽 번호·감추기 삭제) → Ctrl+N, P로 쪽번호 재설정',
            'after': '꼬여 있던 숨은 제어 기호가 모두 사라지고 1쪽부터 끝쪽까지 일관된 쪽번호가 깔끔히 부여됨',
            'steps': '1. 편집 > 조판 부호 지우기에서 [쪽번호 위치·새쪽 번호·감추기]만 체크해 삭제 → 2. 1쪽에서 Ctrl+N 후 P 누르기 → 3. 번호 위치·모양 선택 후 넣기',
            'caution': '조판 부호 일괄 삭제 시 [표]나 [그림] 항목을 실수로 체크하면 본문 표와 사진이 모두 삭제되므로 주의하세요.'
        },
        {
            'id': 'HW-65',
            'cat': '자동화·검수·실무꿀팁',
            'title': '한글 문서 PDF 즉시 변환',
            'copy': '파일 > PDF 저장하기 (또는 Ctrl+P → Microsoft Print to PDF)',
            'tags': ['PDF변환', 'PDF저장', '배포용파일', '서식고정', '용량축소'],
            'diagramType': 'A4 페이지 분할',
            'before': '한글 미설치 수신자나 모바일 열람자에게 HWP 파일을 보내면 서식이 깨지거나 안 열림',
            'action': '메뉴 파일 > PDF 저장하기 클릭 (또는 인쇄 창에서 Microsoft Print to PDF 선택)',
            'after': '글꼴·표·여백이 100% 고정되고 용량이 줄어든 배포용 PDF 파일로 즉시 변환 완료',
            'steps': '1. 최종 검수 완료 후 상단 [파일 → PDF 저장하기] 클릭 → 2. 저장 경로와 파일명 지정 → 3. PDF 열어서 표·쪽 넘김 최종 확인',
            'caution': '외부 배포 전 PDF에서 이미지 해상도나 특수 글꼴이 깨지지 않았는지 반드시 첫 페이지부터 훑어보세요.'
        }
    ]
    existing_ids = {x['id'] for x in items}
    for sp in step3_specs:
        if sp['id'] not in existing_ids:
            sp['tab'] = 'hwp'
            sp['source'] = '3단계 보강'
            sp['badges'] = detect_badges(f"{sp['copy']} {sp['caution']}", is_step3=True)
            items.append(sp)
    return items


def parse_windows_docx(path: str):
    doc = docx.Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    items = []
    cur = None

    header_re = re.compile(r'^(WIN-\d+)\s*/\s*([^|]+?)\s*\|\s*(.+)$')
    for line in paras:
        if line.startswith('3. 3차 질문'):
            break
        m = header_re.match(line)
        if m:
            if cur:
                items.append(cur)
            cur = {
                'id': m.group(1).strip(),
                'tab': 'windows',
                'cat': m.group(2).strip(),
                'title': m.group(3).strip(),
                'copy': '',
                'tags': [],
                'diagramType': '모니터 화면 분할',
                'before': '',
                'action': '',
                'after': '',
                'steps': '',
                'caution': '',
                'source': '2단계 정규'
            }
            continue
        if cur is None:
            continue
        if line.startswith('• 원클릭 복사값:'):
            cur['copy'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 검색 키워드:'):
            cur['tags'] = [t.strip() for t in line.split(':', 1)[1].split(',') if t.strip()]
        elif line.startswith('• 미니 예시 도식:'):
            body = line.split(':', 1)[1].strip()
            m_dt = re.match(r'^\[([^\]]+)\]\s*(.+)$', body)
            if m_dt:
                cur['diagramType'] = m_dt.group(1).strip()
                rest = m_dt.group(2).strip()
            else:
                rest = body
            m_bf = re.search(r'Before:\s*(.*?)(?=\s*/\s*동작:)', rest)
            m_ac = re.search(r'동작:\s*(.*?)(?=\s*/\s*After:)', rest)
            m_af = re.search(r'After:\s*(.+)$', rest)
            if m_bf:
                cur['before'] = m_bf.group(1).strip()
            if m_ac:
                cur['action'] = m_ac.group(1).strip()
            if m_af:
                cur['after'] = m_af.group(1).strip()
        elif line.startswith('• 3단계 사용법:'):
            cur['steps'] = line.split(':', 1)[1].strip()
        elif line.startswith('• 실무 주의점:'):
            cur['caution'] = line.split(':', 1)[1].strip()

    if cur:
        items.append(cur)

    for it in items:
        it['badges'] = detect_badges(f"{it['copy']} {it['caution']}", is_step3=False)

    step3_specs = [
        {
            'id': 'WIN-46',
            'cat': '창·화면분할·모니터',
            'title': '스냅 레이아웃 3·4분할',
            'copy': '창 최대화(□) 버튼 마우스 오버 (Win 11)',
            'tags': ['스냅레이아웃', '3분할화면', '와이드모니터', '최대화버튼', '창배치'],
            'diagramType': '모니터 화면 분할',
            'before': '3분할이나 60:40 비대칭 분할을 하려고 창 테두리를 마우스로 일일이 끌며 조절함',
            'action': '창 우측 상단 최대화(□) 버튼에 마우스를 0.5초 올리고 원하는 구역 클릭',
            'after': '2분할·3분할·4분할·60:40 레이아웃 팝업이 뜨며 클릭 한 번으로 완벽하게 창 정렬',
            'steps': '1) 정렬할 창 우측 상단의 최대화(네모) 버튼에 마우스 커서를 올립니다. 2) 팝업된 스냅 레이아웃 중 원하는 구역을 클릭합니다. 3) 남은 구역에 들어갈 다른 창을 클릭해 배치합니다.',
            'caution': 'Windows 11 전용 기본 기능이며, 설정 > 시스템 > 멀티태스킹에서 창 맞추기가 켜져 있어야 합니다.'
        },
        {
            'id': 'WIN-47',
            'cat': '창·화면분할·모니터',
            'title': '듀얼 모니터 창 즉시 이동',
            'copy': 'Win + Shift + ← / →',
            'tags': ['듀얼모니터이동', '옆모니터보내기', '창옮기기', '보조모니터', '드래그없이'],
            'diagramType': '모니터 화면 분할',
            'before': '왼쪽 모니터의 엑셀 창을 오른쪽 모니터로 옮기려고 마우스로 길게 드래그함',
            'action': '옮길 창 선택 후 Win + Shift + → (또는 ←) 입력',
            'after': '창 크기와 최대화 상태를 유지한 채 반대편 모니터로 0.1초 만에 순간 이동',
            'steps': '1) 반대편 모니터로 보낼 창을 클릭해 활성화합니다. 2) Win + Shift + → 또는 ←를 누릅니다. 3) 이동 직후 Win + 방향키로 분할 배치까지 이어갑니다.',
            'caution': 'Win 10/11 기본 지원하며, 듀얼 모니터가 "확장" 모드(Win + P)로 연결된 상태에서 작동합니다.'
        },
        {
            'id': 'WIN-48',
            'cat': '클립보드·캡처·입력',
            'title': '캡처 이미지 글자·표 추출',
            'copy': 'Win + Shift + S → 캡처 도구 [텍스트 작업 / 테이블로 복사]',
            'tags': ['OCR', '이미지글자추출', '표복사', '캡처텍스트', 'PDF글자복사'],
            'diagramType': '클립보드·캡처 팝업',
            'before': '복사가 막힌 PDF나 이미지 속 표의 글자·숫자를 눈으로 보며 엑셀에 손으로 다시 입력함',
            'action': 'Win + Shift + S 캡처 후 캡처 도구에서 [텍스트 작업] → [모든 텍스트 / 테이블로 복사]',
            'after': '이미지 속 텍스트와 표 행·열 구조가 자동 인식(OCR)되어 엑셀·한글에 바로 붙여넣기 가능',
            'steps': '1) Win + Shift + S로 글자·표 이미지를 캡처하고 알림 배너를 클릭합니다. 2) 상단 [텍스트 작업] 아이콘을 누릅니다. 3) [모든 텍스트 복사] 또는 [테이블로 복사] 후 Ctrl + V 합니다.',
            'caution': 'Windows 11 최신 캡처 도구 기본 기능이며, 사내 보안망 구버전 Win 10에서는 미지원될 수 있습니다.'
        },
        {
            'id': 'WIN-49',
            'cat': '파일 탐색기·정리',
            'title': '탐색기 폴더 경로 복사·점프',
            'copy': '탐색기 주소창 클릭 → Ctrl + C → 다른 창 Ctrl + V + Enter',
            'tags': ['경로복사', '폴더점프', '첨부파일경로', '주소창복사', '탐색기이동'],
            'diagramType': '파일 탐색기 목록',
            'before': '메일 첨부나 "다른 이름으로 저장" 창에서 깊은 하위 폴더를 매번 6~7번 클릭해 찾아 들어감',
            'action': '열려 있는 탐색기 주소창 빈 곳 클릭 → Ctrl + C → 파일 열기/저장 창 주소창에 Ctrl + V + Enter',
            'after': '깊은 작업 폴더 위치로 클릭 한 번 없이 즉시 순간 이동해 파일 첨부·저장 완료',
            'steps': '1) 작업 중인 탐색기 상단 주소 표시줄의 빈 공간을 클릭합니다. 2) Ctrl + C로 전체 경로를 복사합니다. 3) 다른 앱의 열기/저장 대화상자 주소창에 Ctrl + V 후 Enter를 누릅니다.',
            'caution': 'Win 10/11 모든 파일 열기·저장 대화상자에서 동일하게 작동하며, Shift+우클릭 > 경로로 복사도 병행 가능합니다.'
        },
        {
            'id': 'WIN-50',
            'cat': '실행명령어·숨은기능',
            'title': '시작프로그램 폴더 열기',
            'copy': 'Win + R → shell:startup',
            'tags': ['자동실행등록', '시작프로그램', '부팅자동실행', '출근자동화', '바로가기'],
            'diagramType': '파일 탐색기 목록',
            'before': '매일 출근해 PC를 켤 때마다 사내 메신저·업무 엑셀·브라우저를 수동으로 하나씩 실행함',
            'action': 'Win + R → shell:startup 입력 후 자주 쓰는 프로그램 바로가기를 폴더에 복사',
            'after': 'PC 부팅과 동시에 등록해 둔 업무 앱·파일이 자동으로 실행되어 바로 업무 시작',
            'steps': '1) Win + R을 누르고 shell:startup을 입력해 Enter를 누릅니다. 2) 열린 시작프로그램 폴더에 매일 쓰는 앱의 바로가기를 복사해 넣습니다. 3) 반대로 자동 실행을 끌 앱은 폴더에서 삭제합니다.',
            'caution': 'Win 10/11 기본 지원하며, 너무 많은 프로그램을 넣으면 부팅이 느려지므로 핵심 업무 앱 2~3개만 등록하세요.'
        }
    ]
    existing_ids = {x['id'] for x in items}
    for sp in step3_specs:
        if sp['id'] not in existing_ids:
            sp['tab'] = 'windows'
            sp['source'] = '3단계 보강'
            sp['badges'] = detect_badges(f"{sp['copy']} {sp['caution']}", is_step3=True)
            items.append(sp)
    return items


def main():
    parser = argparse.ArgumentParser(description='NotebookLM DOCX 3종 → 웹 치트시트 JSON/JS 빌더')
    parser.add_argument('--input-dir', default='.', help='DOCX 원본 파일이 있는 폴더')
    parser.add_argument('--out-dir', default='data', help='JSON/JS 출력 폴더')
    args = parser.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    excel_path = os.path.join(args.input_dir, 'excel-cheatsheet-qa-full.docx')
    hwp_path = os.path.join(args.input_dir, 'hwp-cheatsheet-qa-guide.docx')
    win_path = os.path.join(args.input_dir, 'pc-cheatsheet-qa-archive.docx')

    for p in (excel_path, hwp_path, win_path):
        if not os.path.exists(p):
            print(f"[오류] 파일을 찾을 수 없습니다: {p}", file=sys.stderr)
            sys.exit(1)

    excel_items = parse_excel_docx(excel_path)
    hwp_items = parse_hwp_docx(hwp_path)
    win_items = parse_windows_docx(win_path)

    for fn, data in [('excel.json', excel_items), ('hwp.json', hwp_items), ('windows.json', win_items)]:
        with open(os.path.join(args.out_dir, fn), 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    bundle = {'excel': excel_items, 'hwp': hwp_items, 'windows': win_items}
    with open(os.path.join(args.out_dir, 'bundle_office.js'), 'w', encoding='utf-8') as f:
        f.write('window.OFFICE_DATA = ')
        json.dump(bundle, f, ensure_ascii=False)
        f.write(';\n')

    print('=== WORKBENCH v2 데이터 빌드 및 검증 완료 ===')
    total = 0
    for name, arr in [('엑셀(Excel)', excel_items), ('한글(HWP)', hwp_items), ('윈도우(PC)', win_items)]:
        s3 = sum(1 for x in arr if x['source'] == '3단계 보강')
        miss = sum(1 for x in arr if not (x['copy'] and x['before'] and x['after'] and x['steps']))
        total += len(arr)
        print(f" - {name:12s}: {len(arr):3d}개 (정규 {len(arr)-s3} + 3차보강 {s3}) | 필드 누락: {miss}건")
    print(f" - 오피스·PC 합계: {total}개 → {args.out_dir}/excel.json, hwp.json, windows.json, bundle_office.js 저장 완료")


if __name__ == '__main__':
    main()
