/**
 * 논문 파일명 정리 도구 (구글 시트에 붙여 쓰는 앱스 스크립트)
 * 흐름: ① 폴더의 PDF 목록 불러오기 → ② 새 이름 제안(AI 또는 직접 입력)
 *      → ③ 시트에서 확인 칸 체크 → ④ 체크한 파일만 이름 바꾸기 → (필요하면) ⑤ 되돌리기
 * 원래 이름은 B열에 그대로 남아 언제든 되돌릴 수 있습니다.
 *
 * AI 제안을 쓰려면(선택): 확장 프로그램 > Apps Script > 프로젝트 설정 > 스크립트 속성에
 *   GEMINI_API_KEY = (Google AI Studio에서 받은 API 키)
 *   GEMINI_MODEL   = (선택, 비우면 아래 기본값. AI Studio에서 현재 모델 이름 확인)
 * API 키가 없으면 파일명에서 규칙으로 추정한 이름을 넣고, 교수님이 C열을 직접 고치시면 됩니다.
 */

const SHEET_NAME = '파일명정리';
const DEFAULT_MODEL = 'gemini-2.5-flash';   // 모델 이름은 바뀔 수 있으니 스크립트 속성으로 바꿔 쓰세요.
const HEADER = ['확인(체크)', '원래 이름', '새 이름(수정 가능)', '파일 ID', '상태', '처리 시각'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📄 논문 파일명')
    .addItem('① 폴더의 PDF 불러오기', 'listPdfs')
    .addItem('② 새 이름 제안 받기', 'suggestNames')
    .addSeparator()
    .addItem('③ 체크한 파일 이름 바꾸기', 'renameChecked')
    .addItem('④ 체크한 파일 원래 이름으로 되돌리기', 'undoChecked')
    .addToUi();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  return sh;
}

/** ① 폴더 주소를 받아 PDF 목록을 시트에 적기 */
function listPdfs() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('PDF가 있는 드라이브 폴더 주소(또는 ID)를 붙여 넣으세요.', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const m = res.getResponseText().match(/[-\w]{20,}/);
  if (!m) { ui.alert('폴더 ID를 찾지 못했습니다. 폴더 주소를 다시 확인해 주세요.'); return; }
  const folder = DriveApp.getFolderById(m[0]);
  const files = folder.getFilesByType(MimeType.PDF);
  const rows = [];
  while (files.hasNext()) {
    const f = files.next();
    rows.push([false, f.getName(), '', f.getId(), '대기', '']);
  }
  const sh = getSheet_();
  sh.clear();
  sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold').setBackground('#0b2545').setFontColor('#ffffff');
  if (rows.length) {
    sh.getRange(2, 1, rows.length, HEADER.length).setValues(rows);
    sh.getRange(2, 1, rows.length, 1).insertCheckboxes();
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(2, 3);
  ui.alert(`PDF ${rows.length}개를 불러왔습니다. 다음은 '② 새 이름 제안 받기'입니다.`);
}

/** ② C열이 비어 있는 행에 새 이름 제안 */
function suggestNames() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert('먼저 ①로 PDF 목록을 불러오세요.'); return; }
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  const data = sh.getRange(2, 1, last - 1, HEADER.length).getValues();
  data.forEach((r, i) => {
    if (r[2]) return;                          // 이미 이름이 있으면 건너뜀(교수님이 고친 값 보호)
    let name = '';
    try {
      name = key ? suggestWithGemini_(r[3], key) : guessFromName_(r[1]);
    } catch (e) {
      name = guessFromName_(r[1]);
      sh.getRange(i + 2, 5).setValue('AI 실패 → 규칙 추정: ' + String(e).slice(0, 60));
    }
    sh.getRange(i + 2, 3).setValue(name);
    if (!sh.getRange(i + 2, 5).getValue().toString().startsWith('AI 실패')) sh.getRange(i + 2, 5).setValue('제안됨 · 확인 필요');
  });
  SpreadsheetApp.getUi().alert('C열의 새 이름을 확인·수정한 뒤, 바꿀 파일만 A열을 체크하고 ③을 누르세요.');
}

/** Gemini에 PDF를 보내 저자·연도·제목을 받아 이름 만들기 */
function suggestWithGemini_(fileId, key) {
  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  if (blob.getBytes().length > 15 * 1024 * 1024) throw new Error('파일이 15MB보다 큼');
  const model = PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || DEFAULT_MODEL;
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${key}`;
  const prompt = '이 논문 PDF의 첫 쪽을 보고 제1저자 성(영문이면 성만), 출판 연도, 논문 제목(앞부분 8단어 이내)을 ' +
    'JSON으로만 답해: {"author":"","year":"","title":""}. 확실하지 않은 값은 빈 문자열로 둬.';
  const body = { contents: [{ parts: [
    { inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } },
    { text: prompt } ] }],
    generationConfig: { responseMimeType: 'application/json' } };
  const res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json',
    payload: JSON.stringify(body), muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('API ' + res.getResponseCode());
  const text = JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
  const j = JSON.parse(text);
  return makeName_(j.author || '저자미상', j.year || '연도미상', j.title || file.getName().replace(/\.pdf$/i, ''));
}

/** API 없이: 파일명에서 연도·저자를 규칙으로 추정 */
function guessFromName_(orig) {
  const base = orig.replace(/\.pdf$/i, '');
  const year = (base.match(/(19|20)\d{2}/) || [''])[0] || '연도미상';
  const words = base.replace(/(19|20)\d{2}/, '').split(/[_\-\s,.()]+/).filter(Boolean);
  const author = words.length ? words[0] : '저자미상';
  const title = words.slice(1, 7).join(' ') || base;
  return makeName_(author, year, title);
}

function makeName_(author, year, title) {
  const clean = s => String(s).replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();
  return `${clean(author)}_${clean(year)}_${clean(title).slice(0, 60)}.pdf`;
}

/** ③ 체크한 행만, 한 번 더 확인받고 이름 바꾸기 */
function renameChecked() {
  const ui = SpreadsheetApp.getUi();
  const sh = getSheet_();
  const last = sh.getLastRow(); if (last < 2) return;
  const data = sh.getRange(2, 1, last - 1, HEADER.length).getValues();
  const targets = data.map((r, i) => ({ r, row: i + 2 })).filter(o => o.r[0] === true && o.r[2]);
  if (!targets.length) { ui.alert('A열에 체크한 파일이 없습니다.'); return; }
  const preview = targets.slice(0, 10).map(o => `• ${o.r[1]}\n   → ${o.r[2]}`).join('\n');
  const ok = ui.alert(`${targets.length}개 파일의 이름을 바꿉니다.\n\n${preview}${targets.length > 10 ? '\n…' : ''}\n\n진행할까요?`, ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  targets.forEach(o => {
    try {
      DriveApp.getFileById(o.r[3]).setName(o.r[2]);
      sh.getRange(o.row, 5, 1, 2).setValues([['바꿈 ✅', new Date()]]);
      sh.getRange(o.row, 1).setValue(false);
    } catch (e) {
      sh.getRange(o.row, 5).setValue('실패: ' + String(e).slice(0, 60));
    }
  });
  ui.alert('완료했습니다. 되돌리려면 해당 행을 다시 체크하고 ④를 누르세요.');
}

/** ④ 체크한 행을 B열의 원래 이름으로 되돌리기 */
function undoChecked() {
  const ui = SpreadsheetApp.getUi();
  const sh = getSheet_();
  const last = sh.getLastRow(); if (last < 2) return;
  const data = sh.getRange(2, 1, last - 1, HEADER.length).getValues();
  const targets = data.map((r, i) => ({ r, row: i + 2 })).filter(o => o.r[0] === true);
  if (!targets.length) { ui.alert('되돌릴 행의 A열을 체크하세요.'); return; }
  if (ui.alert(`${targets.length}개 파일을 원래 이름으로 되돌릴까요?`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  targets.forEach(o => {
    DriveApp.getFileById(o.r[3]).setName(o.r[1]);
    sh.getRange(o.row, 5, 1, 2).setValues([['되돌림 ↩', new Date()]]);
    sh.getRange(o.row, 1).setValue(false);
  });
}
