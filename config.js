// 이 파일만 고치면 됩니다. 따옴표(" ")와 쉼표(,)는 지우지 마세요.
window.CONFIG = {
  // 구글 시트 주소에서 /d/ 와 /edit 사이의 글자. 비워 두면 샘플 데이터가 보입니다.
  sheetId: "1PPZejeaBfHlcA6NXlninpUKT8BO3_8ciIMM8JmMeSZI",

  // 화면 위에 보이는 팀 이름
  teamName: "동신 청년부 찬양팀",

  // 예배 요일과 시간. 시간이 바뀌면 한 줄을 추가하고 from에 바뀌는 첫 예배 날짜를 적으세요.
  services: [
    { day: "일", time: "오후 1:30" },
    { day: "일", time: "오후 2:00", from: "2027-01-03" },
  ],

  // 송폼에 쓰는 약어 설명. "이번 주" 화면 아래쪽에 보입니다.
  abbreviations: {
    AG: "Acoustic Guitar", AI: "All Instrument", AVC: "All Vocal", BG: "Bass Guitar", D: "Drum",
    EG: "Electric Guitar", P: "Piano", SC: "Second Piano", VC: "Vocal",
  },

  // "drive": 악보 보기를 누르면 새 탭에서 Drive로 엽니다.
  // "embed": 앱 안에서 열고 위에 필기할 수 있습니다. Apps Script 웹 앱(아래 saveUrl)이 악보를 보내 줍니다.
  sheetMusicMode: "drive",

  // 페이지에서 고친 BPM을 시트에 저장하는 주소(Apps Script 웹 앱). 비워 두면 BPM을 고칠 수 없고 보기만 합니다.
  saveUrl: "https://script.google.com/macros/s/AKfycbwFkUlBF8-sb6L3VrDRdghNWbW8vp18i4awSLuFYLj8Iolb3XsDDusm4Zh7HxgXKe5f/exec",

  // 휴대폰 알림(OneSignal)의 App ID. 비워 두면 알림 버튼이 보이지 않습니다. 비밀 열쇠(API key)는 여기에 적지 마세요.
  pushAppId: "6c91d7a3-5117-44af-97ce-f4f517a5d685",
};
