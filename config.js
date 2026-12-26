// =====================================================================
//  책발자국 설정 파일 — 이 파일만 고치면 돼요. (안내서 README.md 참고)
// =====================================================================
window.APP_CONFIG = {

  // [1] 가족 폰끼리 기록을 함께 보려면 Firebase 설정을 붙여 넣으세요.
  //     null 그대로 두면 각 폰에만 저장돼요.
  //     Firebase 콘솔 → 프로젝트 설정 → 내 앱(웹) → "firebaseConfig" 내용을 그대로 복사
  firebase: {
    apiKey: "AIzaSyA3y-w2t4Ar6kjHkAE82ihLWkIIWEunCBM",
    authDomain: "my-books-4398d.firebaseapp.com",
    projectId: "my-books-4398d",
    storageBucket: "my-books-4398d.firebasestorage.app",
    messagingSenderId: "368555191624",
    appId: "1:368555191624:web:f658e536b50bdf4e09577d"
  },
  /* 예시 (따옴표와 쉼표까지 그대로):
  firebase: {
    apiKey: "AIza...",
    authDomain: "my-books-1234.firebaseapp.com",
    projectId: "my-books-1234",
    storageBucket: "my-books-1234.appspot.com",
    messagingSenderId: "1234567890",
    appId: "1:1234567890:web:abcdef"
  },
  */

  // [2] 한국 책 정보를 잘 찾으려면 카카오 REST API 키를 넣으세요. (무료)
  //     비워 두면 Google Books로만 찾아요. (국내 책은 못 찾을 때가 많아요)
  kakaoRestKey: "e5b7926fc95afa12cc8bc8aa14f76979"
};
