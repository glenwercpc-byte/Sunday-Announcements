// Apps Script 웹 앱 주소 — 배포 후 여기에 붙여넣으면 모든 기기에서 따로 설정할 필요가 없습니다.
// (비워두면 화면의 ⚙ 설정에서 입력한 주소를 이 브라우저에 저장해 사용)
window.CCPC_AD_CONFIG = {
  API_URL: 'https://script.google.com/macros/s/AKfycbyzaKgl18-V6U9tr9qToMO30nEWnRdDb-Mhbz59JjEVrRYdYcNVnSpxs-PZDTdC5GlhIw/exec',
  // 배경 디자인 (assets/themes/<key>-cover|banner|plain.jpg). key가 'sky'면 원래 하늘·첨탑 배경
  THEMES: [
    { key: 'sky', name: '1. 하늘·첨탑 (기본)', color: '185883' },
    { key: 'grace', name: '2. 은혜의 빛', color: '1f3352' },
    { key: 'navy', name: '3. 모던 네이비', color: '14365d' },
    { key: 'sunset', name: '4. 저녁 노을', color: '4a2f5e' },
    { key: 'watercolor', name: '5. 수채화 하늘', color: '2b3f7a' }
  ],
  // [Gemini 음성 이름, 설명, 'f' 여성 / 'm' 남성]
  VOICES: [
    ['Sulafat', '따뜻한 여성', 'f'], ['Kore', '또렷한 여성', 'f'], ['Aoede', '산뜻한 여성', 'f'], ['Leda', '젊은 여성', 'f'],
    ['Vindemiatrix', '부드러운 여성', 'f'], ['Achernar', '포근한 여성', 'f'], ['Despina', '매끄러운 여성', 'f'],
    ['Callirrhoe', '편안한 여성', 'f'], ['Erinome', '맑은 여성', 'f'], ['Zephyr', '밝은 여성', 'f'], ['Autonoe', '환한 여성', 'f'],
    ['Laomedeia', '명랑한 여성', 'f'], ['Pulcherrima', '힘 있는 여성', 'f'], ['Gacrux', '성숙한 여성', 'f'],
    ['Achird', '친근한 남성', 'm'], ['Charon', '차분한 남성', 'm'], ['Iapetus', '맑은 남성', 'm'],
    ['Sadaltager', '지적인 남성', 'm'], ['Puck', '경쾌한 남성', 'm']
  ]
};
