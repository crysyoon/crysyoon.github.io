/* ==== 매체 등록 · 수정 (구글 시트 매체 탭에 기록) ====
 * index.html의 전역 변수(MEDIA, accessToken, SPREADSHEET_ID, TAB_MEDIA, $, esc, loadData, openDetail)를 사용합니다.
 * 쓰기에는 spreadsheets 범위(편집)가 필요합니다. 범위를 바꾼 뒤에는 로그아웃 → 다시 로그인이 필요합니다.
 */

// 편집 가능한 항목 (시트 헤더 이름과 같은 key)
const EDIT_FIELDS = [
  { key: '매체명(추정)', label: '매체명 (필수)', type: 'text' },
  { key: '지역',         label: '지역',          type: 'text' },
  { key: '위치',         label: '위치',          type: 'text' },
  { key: '매체종류',     label: '매체 종류',     type: 'text' },
  { key: '소재',         label: '소재',          type: 'text' },
  { key: '매체규격',     label: '매체 규격',     type: 'text' },
  { key: '운영조건',     label: '운영 조건',     type: 'text' },
  { key: '총수량',       label: '총 수량',       type: 'text' },
  { key: '월광고료원문', label: '월 광고료 원문', type: 'textarea' },
  { key: '제작비원문',   label: '제작비 원문',   type: 'textarea' },
  { key: '비고',         label: '비고',          type: 'textarea' },
  { key: '검토상태',     label: '검토 상태',     type: 'select', options: ['자동추출', '검토완료', '신규등록'] }
];

let editing = null;   // 수정 중인 매체 (null이면 신규 등록)

const SHEETS_BASE = () => `https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/`;

// 열 번호(1 → A, 27 → AA)
function colLetter(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

async function sheetsRequest(url, options) {
  const res = await fetch(url, {
    method: options.method || 'GET',
    headers: { Authorization: 'Bearer ' + accessToken, 'Content-Type': 'application/json' },
    body: options.body
  });
  if (res.status === 401) throw new Error('인증이 만료되었습니다. 로그아웃 후 다시 로그인해 주세요.');
  if (res.status === 403) throw new Error('시트 편집 권한이 없습니다. 로그아웃 후 다시 로그인해서 편집 권한에 동의하고, 시트가 "편집자"로 공유되어 있는지 확인해 주세요.');
  if (!res.ok) {
    const t = await res.text();
    throw new Error('시트 저장 실패 (' + res.status + '): ' + t.slice(0, 200));
  }
  return res.json();
}

async function getMediaHeader() {
  const body = await sheetsRequest(SHEETS_BASE() + encodeURIComponent(TAB_MEDIA + '!1:1'), {});
  return (body.values && body.values[0]) || [];
}

// 헤더 순서대로 한 행 만들기 (없는 항목은 빈칸)
function toRow(header, obj) {
  return header.map(h => (obj[h] == null ? '' : String(obj[h])));
}

function nextMediaId() {
  const max = MEDIA.reduce((acc, m) => {
    const n = parseInt(String(m.media_id).replace(/\D/g, ''), 10);
    return isNaN(n) ? acc : Math.max(acc, n);
  }, 0);
  return 'M-' + String(max + 1).padStart(4, '0');
}

function showEditor(on) {
  $('editor').style.display = on ? 'block' : 'none';
  $('list').style.display = on ? 'none' : 'block';
  $('basket').style.display = on ? 'none' : 'block';
  $('detail').style.display = 'none';
  window.scrollTo(0, 0);
}

function openEditor(mediaId) {
  if (!accessToken) { alert('먼저 구글 계정으로 로그인해 주세요.'); return; }
  editing = mediaId ? MEDIA.find(m => m.media_id === mediaId) || null : null;
  const raw = editing ? editing._raw : {};
  $('editorTitle').textContent = editing ? '매체 정보 수정 (' + editing.media_id + ')' : '새 매체 등록';
  $('editMsg').textContent = '';

  $('editorForm').innerHTML = EDIT_FIELDS.map(f => {
    let value = raw[f.key] == null ? '' : String(raw[f.key]);
    if (f.key === '검토상태' && !editing && !value) value = '검토완료';
    let input;
    if (f.type === 'select') {
      const opts = f.options.includes(value) ? f.options : f.options.concat(value ? [value] : []);
      input = `<select id="f_${f.key}">${opts.map(o => `<option ${o === value ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
    } else if (f.type === 'textarea') {
      input = `<textarea id="f_${f.key}" rows="3">${esc(value)}</textarea>`;
    } else {
      input = `<input id="f_${f.key}" value="${esc(value)}">`;
    }
    return `<label class="field"><span>${esc(f.label)}</span>${input}</label>`;
  }).join('');

  showEditor(true);
}

async function saveEditor() {
  const msg = $('editMsg');
  msg.textContent = '';
  const values = {};
  EDIT_FIELDS.forEach(f => { values[f.key] = document.getElementById('f_' + f.key).value.trim(); });
  if (!values['매체명(추정)']) { msg.textContent = '매체명은 필수입니다.'; return; }

  $('saveBtn').disabled = true;
  msg.textContent = '시트에 저장하는 중...';
  let targetId;
  try {
    const header = await getMediaHeader();
    if (!header.length) throw new Error('매체 탭의 헤더를 읽지 못했습니다.');

    if (editing) {
      // 기존 행 덮어쓰기 (다른 열 값은 그대로 유지)
      const merged = Object.assign({}, editing._raw, values);
      const range = `${TAB_MEDIA}!A${editing._row}:${colLetter(header.length)}${editing._row}`;
      await sheetsRequest(SHEETS_BASE() + encodeURIComponent(range) + '?valueInputOption=RAW', {
        method: 'PUT',
        body: JSON.stringify({ values: [toRow(header, merged)] })
      });
      targetId = editing.media_id;
    } else {
      // 새 행 추가
      const id = nextMediaId();
      const newObj = Object.assign({ media_id: id }, values);
      await sheetsRequest(SHEETS_BASE() + encodeURIComponent(TAB_MEDIA + '!A1') + ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS', {
        method: 'POST',
        body: JSON.stringify({ values: [toRow(header, newObj)] })
      });
      targetId = id;
    }
  } catch (e) {
    msg.textContent = e.message;
    $('saveBtn').disabled = false;
    return;
  }

  $('saveBtn').disabled = false;
  await loadData();          // 시트를 다시 읽어 화면 갱신
  showEditor(false);
  if (targetId) openDetail(targetId);
}

function cancelEditor() {
  if (editing) { showEditor(false); openDetail(editing.media_id); }
  else showEditor(false);
}

$('newBtn').addEventListener('click', () => openEditor(null));
$('saveBtn').addEventListener('click', saveEditor);
$('cancelBtn').addEventListener('click', cancelEditor);
// 상세 화면의 "정보 수정" 버튼 (상세 화면은 열릴 때마다 다시 그려지므로 위임 방식으로 처리)
document.addEventListener('click', e => {
  if (e.target && e.target.id === 'editBtn') openEditor(e.target.dataset.id);
});
