# GitHub 기반 운영 배포 안내

이 앱은 Streamlit 웹앱이라 GitHub Pages에서 직접 실행할 수 없습니다. GitHub에는 소스코드를 저장하고, 운영 서버는 Streamlit Community Cloud에 연결하는 방식이 가장 간단합니다.

## 1. GitHub 저장소 만들기

1. GitHub에서 새 저장소를 만듭니다.
2. 이 프로젝트 폴더의 파일을 저장소에 업로드합니다.
   - `app.py`
   - `travel_validator.py`
   - `requirements.txt`
   - `README.md`
   - `.streamlit/config.toml`
   - `.gitignore`

## 2. Streamlit Community Cloud 배포

1. [Streamlit Community Cloud](https://share.streamlit.io/)에 로그인합니다.
2. `New app`을 누릅니다.
3. GitHub 저장소를 선택합니다.
4. Main file path에 `app.py`를 입력합니다.
5. Deploy를 누릅니다.

배포가 끝나면 `https://...streamlit.app` 주소가 생성되고, 사용자는 그 주소로 접속해 파일을 업로드하고 검증할 수 있습니다.

## 3. 업데이트 방법

코드를 수정한 뒤 GitHub 저장소에 다시 올리면 Streamlit Cloud가 자동으로 재배포합니다.

## 참고

- 업로드한 엑셀/PDF는 앱 세션에서 처리되며 저장소에 저장되지 않습니다.
- 기관 내부망 또는 개인정보 보안 정책이 강하면 Streamlit Cloud 대신 사내 서버, Azure App Service, AWS App Runner 같은 별도 호스팅을 권장합니다.
