# WRAP 포트폴리오 현황 (미래에셋증권 일산WM)

## 포함 파일 안내
- `app.py`: 미래에셋증권 일산WM 오렌지 테마 PPT 스타일 WRAP 포트폴리오 대시보드 (PDF 인쇄, 메일 발송, PPTX 다운로드 지원)
- `fetch_and_save_0800.py`: 매일 아침 08:00(KST) 시세·환율·S&P 500·옵션/시그널 캐시 생성 스크립트
- `requirements.txt`: 필수 파이썬 패키지 목록
- `.github/workflows/daily_0800.yml`: GitHub Actions 매일 08:00(KST) 자동 업데이트 워크플로우

## 사용 순서
1. 압축 해제 후 모든 파일을 GitHub 새 저장소(Private 권장)에 업로드합니다.
2. GitHub 저장소의 **Settings > Actions > General > Workflow permissions**에서 **Read and write permissions**를 체크하고 Save 합니다.
3. Streamlit Community Cloud에서 해당 저장소의 `app.py`를 연결해 실행합니다.
