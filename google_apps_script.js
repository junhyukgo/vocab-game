// ============================================================
// Google Apps Script — 영단어 게임 서버
// 사용법: Google Sheets > 확장 프로그램 > Apps Script에 붙여넣기
// ============================================================

function doGet(e) {
  const action = e.parameter.action || 'getWords';

  if (action === 'sendEmail') {
    return handleSendEmail(e);
  }
  return handleGetWords(e);
}

function handleGetWords(e) {
  const date = e.parameter.date || getTodayDate();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(date);

  if (!sheet) {
    return jsonResponse({ error: `${date} 시트가 없습니다. Google Sheets에 시트를 추가해주세요.` });
  }

  const rows = sheet.getDataRange().getValues();
  const words = [];

  // 1행은 헤더(word, meaning)로 건너뜀
  for (let i = 1; i < rows.length; i++) {
    const w = String(rows[i][0] || '').trim();
    const m = String(rows[i][1] || '').trim();
    if (w && m) words.push({ word: w, meaning: m });
  }

  return jsonResponse({ words, date });
}

function handleSendEmail(e) {
  const email = e.parameter.email;
  const date  = e.parameter.date  || getTodayDate();
  const score = Number(e.parameter.score) || 0;
  const total = Number(e.parameter.total) || 10;

  if (!email) return jsonResponse({ error: 'email 파라미터가 없습니다.' });

  const perfect = score === total;
  const emoji   = perfect ? '🏆' : score >= total * 0.7 ? '🎉' : '💪';

  MailApp.sendEmail({
    to: email,
    subject: `[영단어 게임] ${date} 학습 완료! ${emoji}`,
    htmlBody: `
      <div style="font-family:-apple-system,BlinkMacSystemFont,'Helvetica Neue',Arial,sans-serif;
                  max-width:480px;margin:0 auto;padding:32px 24px;
                  background:#f2f2f7;border-radius:18px;">
        <h2 style="color:#667eea;margin:0 0 4px;font-size:1.5rem;">
          ${emoji} 영단어 학습 완료!
        </h2>
        <p style="color:#8e8e93;font-size:0.9rem;margin:0 0 24px;">${date}</p>

        <div style="background:white;border-radius:14px;padding:24px;text-align:center;margin-bottom:20px;">
          <span style="font-size:4rem;font-weight:900;color:#667eea;">${score}</span>
          <span style="font-size:2rem;color:#c7c7cc;"> / ${total}</span>
          <p style="color:#8e8e93;margin:4px 0 0;font-size:0.9rem;">점수</p>
        </div>

        ${perfect
          ? '<p style="color:#34c759;font-weight:700;text-align:center;">완벽해요! 🎊 모두 정답!</p>'
          : `<p style="color:#555;text-align:center;">오답 ${total - score}개 — 내일 다시 도전해보세요!</p>`
        }

        <p style="color:#aaa;font-size:0.78rem;text-align:center;margin-top:24px;">
          이 메일은 영단어 게임 앱에서 자동 발송되었습니다.
        </p>
      </div>
    `
  });

  return jsonResponse({ success: true });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getTodayDate() {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

// ============================================================
// 시트 구조 예시 (자동 생성 함수 — 한 번만 실행)
// Apps Script 편집기에서 직접 실행: createSampleSheet()
// ============================================================
function createSampleSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const date = getTodayDate();

  let sheet = ss.getSheetByName(date);
  if (!sheet) sheet = ss.insertSheet(date);

  sheet.clearContents();
  sheet.getRange('A1:B1').setValues([['word', 'meaning']]);
  sheet.getRange('A1:B1').setFontWeight('bold');

  const samples = [
    ['apple',       '사과'],
    ['banana',      '바나나'],
    ['book',        '책'],
    ['computer',    '컴퓨터'],
    ['dream',       '꿈'],
    ['elephant',    '코끼리'],
    ['flower',      '꽃'],
    ['guitar',      '기타'],
    ['hospital',    '병원'],
    ['island',      '섬'],
    ['journey',     '여행'],
    ['knowledge',   '지식'],
  ];
  sheet.getRange(2, 1, samples.length, 2).setValues(samples);

  SpreadsheetApp.getUi().alert(`✅ ${date} 시트에 샘플 단어 ${samples.length}개를 추가했습니다.`);
}
