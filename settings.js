/* ─────────────────────────────────────────────────────────────
   현장 관리 사이트 설정 — 이 파일 하나만 고치시면 됩니다.
   다른 파일은 새 버전 받을 때마다 전부 덮어쓰셔도 됩니다.

   Apps Script → 배포 → 배포 관리 에 있는 주소를 아래 따옴표 안에
   붙여넣으세요. 끝이 /exec 로 끝나야 합니다.
   ───────────────────────────────────────────────────────────── */
window.AS_CONFIG = {
  apiUrl: 'https://script.google.com/macros/s/AKfycby9P7HHUZwSsXpFMbWQz_lK93tmNZMWXW8opOeqTjft_yHMwpRRLDPUouuzFK2Tjgk/exec',

  planDir: 'images/',        // 평면도가 들어 있는 폴더
  idleLogoutMinutes: 30      // 업무지시 화면 자동 로그아웃(분). 0이면 안 함
};
