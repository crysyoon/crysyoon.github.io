/* ==== 매체 사진 관리 (구글 드라이브 원본 + 시트 '사진' 탭) ====
 * - 사진 원본은 축소 없이 드라이브 폴더 '옥외매체_사진'에 저장합니다.
 * - 시트 '사진' 탭에는 매체 ID, 역할, 순서, 드라이브 파일 ID 등을 기록합니다.
 * - 역할: 대표(우측 이미지) / 위치안내(좌측 지도) / 편성(편성 페이지, 제목과 표 포함)
 * - 필요 권한: spreadsheets(편집) + drive.file(앱이 만든 파일)
 * index.html 전역: accessToken, SPREADSHEET_ID, MEDIA, readTab, $, esc
 * editor.js 전역: sheetsRequest, SHEETS_BASE
 */

const TAB_PHOTO = '사진';
const PHOTO_FOLDER = '옥외매체_사진';
const PHOTO_HEADER = ['media_id', '역할', '순서', '제목', '표', '드라이브ID', '파일명', '등록일'];
const PHOTO_ROLES = ['대표', '위치안내', '편성'];

let photoFolderId = null;
const photoDataCache = new Map();   // 드라이브ID → data URL (제안서용)

/* ---- 드라이브 요청 ---- */
async function driveRequest(url, options = {}) {
  const res = await fetch(url, {
    method: options.method || 'GET',
    headers: Object.assign({ Authorization: 'Bearer ' + accessToken }, options.headers || {}),
    body: options.body
  });
  if (res.status === 401) throw new Error('인증이 만료되었습니다. 로그아웃 후 다시 로그인해 주세요.');
  if (res.status === 403) throw new Error('드라이브 권한이 없습니다. 로그아웃 후 다시 로그인해서 드라이브 권한에 동의해 주세요.');
  if (!res.ok) {
    const t = await res.text();
    throw new Error('드라이브 요청 실패 (' + res.status + '): ' + t.slice(0, 200));
  }
  return res;
}

// 사진 폴더 ID (없으면 만듭니다)
async function getPhotoFolderId() {
  if (photoFolderId) return photoFolderId;
  const q = encodeURIComponent(`name='${PHOTO_FOLDER}' and mimeType='application/vnd.google-apps.folder' and trashed=false`);
  const found = await (await driveRequest(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name)`)).json();
  if (found.files && found.files.length) {
    photoFolderId = found.files[0].id;
    return photoFolderId;
  }
  const created = await (await driveRequest('https://www.googleapis.com/drive/v3/files?fields=id', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name: PHOTO_FOLDER, mimeType: 'application/vnd.google-apps.folder' })
  })).json();
  photoFolderId = created.id;
  return photoFolderId;
}

// 원본 그대로 업로드 (축소·압축 없음)
async function uploadOriginal(file, mediaId) {
  const folderId = await getPhotoFolderId();
  const boundary = 'photo' + Date.now();
  const meta = JSON.stringify({ name: `${mediaId}_${file.name}`, parents: [folderId] });
  const body = new Blob([
    `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${meta}\r\n`,
    `--${boundary}\r\nContent-Type: ${file.type || 'application/octet-stream'}\r\n\r\n`,
    file,
    `\r\n--${boundary}--`
  ]);
  const res = await driveRequest('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name', {
    method: 'POST',
    headers: { 'Content-Type': `multipart/related; boundary=${boundary}` },
    body
  });
  return res.json();   // { id, name }
}

async function fetchPhotoBlob(driveId) {
  const res = await driveRequest(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(driveId)}?alt=media`);
  return res.blob();
}

function blobToDataUrl(blob) {
  return new Promise((ok, fail) => {
    const r = new FileReader();
    r.onload = () => ok(r.result);
    r.onerror = () => fail(r.error);
    r.readAsDataURL(blob);
  });
}

/* ---- 시트 '사진' 탭 ---- */
// 탭이 없으면 만들고 머리글을 씁니다.
async function ensurePhotoTab() {
  try {
    await readTab(TAB_PHOTO);
    return;
  } catch (e) {
    if (!String(e.message).includes('(400)')) throw e;   // 탭이 없을 때 400
  }
  await sheetsRequest(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}:batchUpdate`, {
    method: 'POST',
    body: JSON.stringify({ requests: [{ addSheet: { properties: { title: TAB_PHOTO } } }] })
  });
  await sheetsRequest(SHEETS_BASE() + encodeURIComponent(TAB_PHOTO + '!A1') + '?valueInputOption=RAW', {
    method: 'PUT',
    body: JSON.stringify({ values: [PHOTO_HEADER] })
  });
}

async function readPhotoRows() {
  try {
    return await readTab(TAB_PHOTO);
  } catch (e) {
    if (String(e.message).includes('(400)')) return [];   // 탭이 아직 없음
    throw e;
  }
}

// 매체별 사진 목록을 MEDIA 항목에 붙입니다 (이미지 데이터는 아직 안 받음)
async function loadPhotoRefs() {
  const rows = await readPhotoRows();
  const byId = {};
  rows.forEach(r => { (byId[r.media_id] = byId[r.media_id] || []).push(r); });
  Object.keys(byId).forEach(k => byId[k].sort((a, b) => Number(a['순서']) - Number(b['순서'])));
  MEDIA.forEach(m => { m.사진행 = byId[m.media_id] || []; });
}

async function appendPhotoRow(obj) {
  await sheetsRequest(SHEETS_BASE() + encodeURIComponent(TAB_PHOTO + '!A1') + ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS', {
    method: 'POST',
    body: JSON.stringify({ values: [PHOTO_HEADER.map(h => (obj[h] == null ? '' : String(obj[h])))] })
  });
}

// 시트 행만 비웁니다. 드라이브의 원본 파일은 지우지 않습니다.
async function clearPhotoRow(rowNo) {
  const range = `${TAB_PHOTO}!A${rowNo}:H${rowNo}`;
  await sheetsRequest(SHEETS_BASE() + encodeURIComponent(range) + '?valueInputOption=RAW', {
    method: 'PUT',
    body: JSON.stringify({ values: [PHOTO_HEADER.map(() => '')] })
  });
}

/* ---- 제안서용 이미지 데이터 ---- */
// 편성 표 텍스트("항목|값" 줄 목록)를 [항목, 값] 배열로
function parseScheduleRows(text) {
  return String(text || '').split('\n')
    .map(line => line.split('|'))
    .filter(p => p.length >= 2 && p[0].trim())
    .map(p => [p[0].trim(), p.slice(1).join('|').trim()]);
}

async function photoDataUrl(driveId) {
  if (!photoDataCache.has(driveId)) {
    photoDataCache.set(driveId, blobToDataUrl(await fetchPhotoBlob(driveId)));
  }
  return photoDataCache.get(driveId);
}

// 제안서 미리보기/PPT 전에 호출: 선택한 매체의 사진을 m.사진 에 채웁니다 (원본 그대로)
async function resolvePhotos(items) {
  for (const m of items) {
    const out = { 대표: [], 위치안내: [], 편성: [] };
    for (const r of (m.사진행 || [])) {
      if (!r['드라이브ID']) continue;
      const data = await photoDataUrl(r['드라이브ID']);
      if (r['역할'] === '편성') out.편성.push({ title: r['제목'] || '', rows: parseScheduleRows(r['표']), src: data });
      else if (out[r['역할']]) out[r['역할']].push(data);
    }
    m.사진 = out;
  }
}

/* ---- 매체 상세 화면의 사진 영역 ---- */
async function renderPhotoSection(mediaId) {
  const box = $('photoBox');
  if (!box) return;
  box.innerHTML = '<p class="meta">사진 불러오는 중...</p>';
  const m = MEDIA.find(x => x.media_id === mediaId);
  const rows = (m && m.사진행) || [];
  const items = await Promise.all(rows.map(async r => {
    let thumb = '';
    if (r['드라이브ID']) {
      try { thumb = URL.createObjectURL(await fetchPhotoBlob(r['드라이브ID'])); } catch (e) { thumb = ''; }
    }
    return { r, thumb };
  }));

  box.innerHTML = `
    <h3 style="font-size:15px">사진</h3>
    ${items.length ? items.map(({ r, thumb }) => `
      <div class="photo-row">
        ${thumb ? `<img src="${thumb}" alt="" class="photo-thumb">` : '<div class="photo-thumb"></div>'}
        <div class="meta">
          <b>${esc(r['역할'])}</b> · 순서 ${esc(r['순서'])}<br>
          ${esc(r['파일명'])}
          ${r['역할'] === '편성' && r['제목'] ? '<br>제목: ' + esc(r['제목']) : ''}
        </div>
        <button class="photoDel" data-row="${r._row}">삭제</button>
      </div>`).join('') : '<p class="meta">등록된 사진이 없습니다.</p>'}
    <div class="basket-box" style="margin-top:10px">
      <label class="field"><span>역할</span>
        <select id="photoRole">${PHOTO_ROLES.map(x => `<option>${x}</option>`).join('')}</select></label>
      <label class="field"><span>사진 파일 (원본 그대로 저장됩니다)</span>
        <input type="file" id="photoFile" accept="image/*"></label>
      <div id="schedFields" style="display:none">
        <label class="field"><span>편성 페이지 제목</span><input id="photoTitle" placeholder="예: 2호선 편성"></label>
        <label class="field"><span>표 (한 줄에 "항목|값")</span><textarea id="photoRows" rows="3" placeholder="1호선|16편성 · 160량"></textarea></label>
      </div>
      <button id="photoAddBtn">사진 추가</button>
      <p class="error" id="photoMsg"></p>
    </div>`;

  $('photoRole').addEventListener('change', () => {
    $('schedFields').style.display = $('photoRole').value === '편성' ? 'block' : 'none';
  });
  $('photoAddBtn').addEventListener('click', () => addPhotoFromForm(mediaId));
  box.querySelectorAll('.photoDel').forEach(b => b.addEventListener('click', () => deletePhoto(mediaId, Number(b.dataset.row))));
}

async function addPhotoFromForm(mediaId) {
  const msg = $('photoMsg');
  msg.textContent = '';
  const file = $('photoFile').files[0];
  const role = $('photoRole').value;
  if (!file) { msg.textContent = '사진 파일을 선택해 주세요.'; return; }
  if (role === '편성' && !$('photoTitle').value.trim()) { msg.textContent = '편성 페이지 제목을 입력해 주세요.'; return; }

  $('photoAddBtn').disabled = true;
  try {
    msg.textContent = '드라이브에 원본을 올리는 중...';
    await ensurePhotoTab();
    const up = await uploadOriginal(file, mediaId);
    const m = MEDIA.find(x => x.media_id === mediaId);
    const same = ((m && m.사진행) || []).filter(r => r['역할'] === role).length;
    msg.textContent = '시트에 기록하는 중...';
    await appendPhotoRow({
      media_id: mediaId, 역할: role, 순서: same + 1,
      제목: role === '편성' ? $('photoTitle').value.trim() : '',
      표: role === '편성' ? $('photoRows').value.trim() : '',
      드라이브ID: up.id, 파일명: file.name,
      등록일: new Date().toISOString().slice(0, 10)
    });
  } catch (e) {
    msg.textContent = e.message;
    $('photoAddBtn').disabled = false;
    return;
  }
  $('photoAddBtn').disabled = false;
  await loadPhotoRefs();
  renderPhotoSection(mediaId);
}

async function deletePhoto(mediaId, rowNo) {
  if (!confirm('이 사진을 매체에서 뺄까요? (드라이브의 원본 파일은 그대로 남습니다)')) return;
  try {
    await clearPhotoRow(rowNo);
  } catch (e) {
    alert(e.message);
    return;
  }
  await loadPhotoRefs();
  renderPhotoSection(mediaId);
}
