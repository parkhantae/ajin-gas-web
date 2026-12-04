# 아진가스 스마트 웹앱 V3.8

갤럭시와 PC 브라우저에서 사용하는 정적 웹앱입니다. GitHub Pages를 통해 HTTPS로 서비스합니다.

## 배포
- 코드, 모바일 설치 설정, 비밀번호 복구 페이지 및 **자동 배포 워크플로**는 저장소에 이미 등록되어 있습니다.
- GitHub 관리자는 [Settings → Pages](https://github.com/parkhantae/ajin-gas-web/settings/pages)에서 최초 한 번 **Build and deployment → Source: GitHub Actions**를 선택해야 합니다.
- 자동 배포가 작동하면 https://parkhantae.github.io/ajin-gas-web/ 에서 열립니다.
- Pages 활성화 전에 발생한 워크플로 실패는 [Actions](https://github.com/parkhantae/ajin-gas-web/actions/workflows/deploy-pages.yml)에서 **Run workflow**로 재실행할 수 있습니다.
- **중요:** 복구 이메일이 localhost로 이동하는 문제는 [Supabase Auth → URL Configuration](https://supabase.com/dashboard/project/bekkkxzgbwinhvduxtgw/auth/url-configuration)에서 Site URL을 해당 HTTPS 웹주소로, Redirect URLs에 `https://parkhantae.github.io/ajin-gas-web/reset.html`을 추가해야 해결됩니다. 실제 배포 전에는 복구 메일을 재발송하지 마세요.

## 운영 주의사항
- 기존 아진가스 앱의 수금 자료는 새 웹주소로 자동 이전되지 않습니다. 기존 앱에서 **수금 자료 백업**을 먼저 받은 뒤, 새 웹앱에서 **백업 복원**을 하세요.
- 공급자 정보(사업자번호, 연락처 및 입금계좌 표기)는 웹사이트의 청구서 UI에 포함됩니다.
- **고객 명단, 검침 엑셀, 문자 원문, 거래 및 수금 내역, 관리자 이메일·비밀번호, 서비스 비밀 키를 이 공개 저장소에 올리지 마세요.**
- 코드에 있는 Supabase **publishable key**는 공개용이며, 입금·백업 테이블은 별도의 사용자 인증 및 RLS로 보호합니다.
- 비밀번호 복구 페이지 reset.html은 준비되어 있고, 웹앱은 recovery 토큰을 reset.html로 전달합니다. Supabase Authentication → URL Configuration에서 Site URL을 Pages 기본 URL로 변경하고 Redirect URLs에 reset.html을 추가해야 정상 동작합니다.
- 실제 클라우드 로그인과 자동 입금 동기화는 아직 실기기 검증 전입니다. 은행 입금 문자만으로 자동 수금을 확정하지 않습니다.
