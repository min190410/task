/* 무시험검정 서류 접수 화면 연결 설정
   API_URL: 구글 시트의 Apps Script를 "웹 앱"으로 배포하면 나오는 주소(끝이 /exec)를 따옴표 안에 붙여 넣으세요.
            비워 두면 "연결 전 예시 모드"로 열리고 접수 내용이 저장되지 않습니다.
   TRAY:    접수를 마친 학생에게 안내할 서류함 번호입니다. 0으로 두면 "담당자에게 제출"로 안내합니다.
   TRAY_MAX: 서류함 전체 칸 수입니다.
   이 파일은 누구나 볼 수 있으니, 주소 말고 비밀번호는 절대 적지 마세요. */
window.EXAM_CONFIG = {
  API_URL: 'https://script.google.com/macros/s/AKfycbwvSr3ohX_euiQTNaii1EQRGPyQLW01kLM_hZNnlipnAfSyTOEKkGPr56GcURk-BdxAIA/exec',
  TRAY: 0,
  TRAY_MAX: 7
};
