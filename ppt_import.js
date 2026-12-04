/* ==== PPT로 매체 가져오기 ====
 * 표(지역·위치·매체 종류 …)가 있는 슬라이드를 매체로 읽고, 확인 후 시트 '매체' 탭에 등록합니다.
 * - 이미지는 원본 그대로 드라이브에 올리고 '사진' 탭에 연결합니다.
 * - 같은 매체명·위치가 이미 있으면 기본으로 건너뜁니다.
 * - 외부 라이브러리 없이 PPTX(zip)를 직접 읽습니다 (DecompressionStream 'deflate-raw' 사용).
 * 전역 사용: MEDIA, $, esc, accessToken, SPREADSHEET_ID, TAB_MEDIA, sheetsRequest, SHEETS_BASE,
 *            getMediaHeader, toRow, loadData (editor.js / index.html)
 *            ensurePhotoTab, uploadOriginal, appendPhotoRow (photo.js)
 */

const IMPORT_FIELD_MAP = {
  '지역': '지역', '위치': '위치', '매체종류': '매체종류', '소재': '소재', '매체규격': '매체규격',
  '운영조건': '운영조건', '총수량': '총수량', '월광고료': '월광고료원문', '제작비': '제작비원문', '비고': '비고'
};
const IMAGE_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif' };
const EMU_PER_IN = 914400;

let IMPORT_ROWS = [];   // 읽은 매체 후보 목록

/* ---- zip 읽기 ---- */
function readZipEntries(buf) {
  const dv = new DataView(buf);
  const u8 = new Uint8Array(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('PPTX(zip) 형식이 아닙니다.');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const entries = {};
  const dec = new TextDecoder('utf-8');
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true);
    const csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true);
    const xlen = dv.getUint16(p + 30, true);
    const clen = dv.getUint16(p + 32, true);
    const lho = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    const lnlen = dv.getUint16(lho + 26, true);
    const lxlen = dv.getUint16(lho + 28, true);
    const start = lho + 30 + lnlen + lxlen;
    entries[name] = { method, data: u8.subarray(start, start + csize) };
    p += 46 + nlen + xlen + clen;
  }
  return entries;
}

async function entryBytes(e) {
  if (e.method === 0) return e.data;
  if (e.method !== 8) throw new Error('지원하지 않는 압축 방식입니다.');
  const stream = new Blob([e.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function entryText(zip, name) {
  const e = zip[name];
  if (!e) return null;
  return new TextDecoder('utf-8').decode(await entryBytes(e));
}

/* ---- XML 보조 ---- */
const parseXml = s => new DOMParser().parseFromString(s, 'application/xml');
const byLocal = (root, local) => Array.from(root.getElementsByTagName('*')).filter(e => e.localName === local);

function resolvePath(base, target) {
  const parts = base.split('/');
  parts.pop();
  target.split('/').forEach(seg => {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  });
  return parts.join('/');
}

function relMapOf(xml) {
  const map = {};
  if (!xml) return map;
  byLocal(parseXml(xml), 'Relationship').forEach(r => { map[r.getAttribute('Id')] = r.getAttribute('Target'); });
  return map;
}

// 위치·크기는 반드시 xfrm 바로 아래의 off/ext에서 읽습니다 (cNvPr 안의 extLst "ext"와 혼동 방지)
function shapeBox(el) {
  const xfrm = byLocal(el, 'xfrm')[0];
  if (!xfrm) return null;
  const kids = Array.from(xfrm.children);
  const off = kids.find(k => k.localName === 'off');
  const ext = kids.find(k => k.localName === 'ext');
  if (!off || !ext) return null;
  return {
    x: Number(off.getAttribute('x')) / EMU_PER_IN,
    y: Number(off.getAttribute('y')) / EMU_PER_IN,
    w: Number(ext.getAttribute('cx')) / EMU_PER_IN,
    h: Number(ext.getAttribute('cy')) / EMU_PER_IN
  };
}

function cellText(tc) {
  return byLocal(tc, 'p')
    .map(p => byLocal(p, 't').map(t => t.textContent).join(''))
    .join('\n').trim();
}

const normLabel = s => String(s || '').replace(/\s+/g, '').replace(/\(.*?\)/g, '').replace(/\*/g, '');

/* ---- 슬라이드 한 장 읽기 ---- */
async function readSlide(zip, slidePath, slideNo) {
  const xml = await entryText(zip, slidePath);
  if (!xml) return null;
  const sld = parseXml(xml);
  const relsPath = resolvePath(slidePath, '_rels/' + slidePath.split('/').pop() + '.rels');
  const rels = relMapOf(await entryText(zip, relsPath));

  // 1) 표: 지역·위치 등 라벨이 있으면 매체 슬라이드
  const fields = {};
  let hasTable = false;
  byLocal(sld, 'tbl').forEach(tbl => {
    byLocal(tbl, 'tr').forEach(tr => {
      const cells = byLocal(tr, 'tc').map(cellText);
      for (let i = 0; i + 1 < cells.length; i += 2) {
        const key = IMPORT_FIELD_MAP[normLabel(cells[i])];
        if (key) { fields[key] = cells[i + 1]; hasTable = true; }
      }
    });
  });
  if (!hasTable) return null;

  // 2) 제목: 머리글을 뺀 글상자 중 가장 위에 있는 글
  let title = '';
  let bestY = Infinity;
  byLocal(sld, 'sp').forEach(sp => {
    if (byLocal(sp, 'tbl').length) return;
    const text = byLocal(sp, 't').map(t => t.textContent).join(' ').replace(/\s+/g, ' ').trim();
    if (!text || /^MEDIA/i.test(text) || /^[-※]/.test(text)) return;
    const box = shapeBox(sp);
    if (box && box.y >= 0.5 && box.y < bestY) { bestY = box.y; title = text.replace(/^지하철\s*_\s*/, '').trim(); }
  });

  // 3) 사진: 왼쪽 중간 = 위치안내, 오른쪽 = 대표 (위에서 아래 순서)
  const photos = { 대표: [], 위치안내: [] };
  const pics = [];
  let skipped = 0;
  byLocal(sld, 'pic').forEach(pic => {
    const blip = byLocal(pic, 'blip')[0];
    const box = shapeBox(pic);
    if (!blip || !box || box.w < 1 || box.h < 1) return;
    const target = rels[blip.getAttribute('r:embed')];
    if (!target) return;
    const mediaPath = resolvePath(slidePath, target);
    const ext = (mediaPath.split('.').pop() || '').toLowerCase();
    if (!IMAGE_MIME[ext]) { skipped += 1; return; }   // emf/wmf 등 브라우저에서 못 쓰는 형식은 건너뜀
    pics.push({ box, mediaPath, ext });
  });
  pics.sort((a, b) => a.box.y - b.box.y);
  for (const p of pics) {
    const role = (p.box.x + p.box.w / 2) < 5 ? '위치안내' : '대표';
    const bytes = await entryBytes(zip[p.mediaPath]);
    photos[role].push({ name: p.mediaPath.split('/').pop(), mime: IMAGE_MIME[p.ext], bytes });
  }

  return { slideNo, title, fields, photos, skipped };
}

/* ---- PPTX 전체 ---- */
async function parsePptx(file) {
  const zip = await readZipEntries(await file.arrayBuffer());
  const pres = parseXml(await entryText(zip, 'ppt/presentation.xml'));
  const presRels = relMapOf(await entryText(zip, 'ppt/_rels/presentation.xml.rels'));
  const slideRIds = byLocal(pres, 'sldId').map(s => s.getAttribute('r:id'));

  const out = [];
  for (let i = 0; i < slideRIds.length; i++) {
    const target = presRels[slideRIds[i]];
    if (!target) continue;
    const slidePath = resolvePath('ppt/presentation.xml', target);
    const row = await readSlide(zip, slidePath, i + 1);
    if (row) out.push(row);
  }
  return out;
}

/* ---- 중복 확인 ---- */
const normText = s => String(s || '').replace(/\s+/g, '').toLowerCase();
function isDuplicate(c) {
  return MEDIA.some(m => normText(m.매체명) === normText(c.title) && normText(m.위치) === normText(c.fields['위치']));
}

/* ---- 화면 ---- */
function showImport(on) {
  $('importSec').style.display = on ? 'block' : 'none';
  $('list').style.display = on ? 'none' : 'block';
  $('basket').style.display = on ? 'none' : 'block';
  $('detail').style.display = 'none';
  $('editor').style.display = 'none';
  window.scrollTo(0, 0);
}

function renderImportList() {
  const count = IMPORT_ROWS.length;
  $('importMsg').textContent = count ? `매체 후보 ${count}개를 읽었습니다. 등록할 매체를 체크하세요.` : '매체로 읽을 슬라이드를 찾지 못했습니다.';
  $('importList').innerHTML = IMPORT_ROWS.map((c, i) => {
    const dup = isDuplicate(c);
    const noName = !c.title;
    const checked = !dup && !noName;
    const photoCount = c.photos.대표.length + c.photos.위치안내.length;
    return `
      <div class="card" style="cursor:default">
        <label><input type="checkbox" class="imp-chk" data-i="${i}" ${checked ? 'checked' : ''}> 슬라이드 ${c.slideNo}</label>
        <span class="badge">${dup ? '중복' : noName ? '매체명 없음' : '신규'}</span>
        <input class="imp-name" data-i="${i}" value="${esc(c.title)}" placeholder="매체명" style="margin-top:6px">
        <div class="meta">
          ${esc(c.fields['지역'] || '')} · ${esc(c.fields['위치'] || '')}<br>
          ${esc(c.fields['매체종류'] || '')} · ${esc(c.fields['소재'] || '')} · 사진 ${photoCount}장${c.skipped ? ` (미지원 형식 ${c.skipped}개 제외)` : ''}
        </div>
      </div>`;
  }).join('');
  $('importRunBtn').style.display = count ? 'inline-block' : 'none';
}

async function onImportFile(e) {
  const file = e.target.files[0];
  if (!file) return;
  if (!/\.pptx$/i.test(file.name)) { $('importMsg').textContent = 'PPTX 파일만 올릴 수 있습니다.'; return; }
  if (!accessToken) { alert('먼저 구글 계정으로 로그인해 주세요.'); return; }
  $('importMsg').textContent = 'PPT를 읽는 중... (파일이 크면 시간이 걸립니다)';
  try {
    IMPORT_ROWS = await parsePptx(file);
  } catch (err) {
    $('importMsg').textContent = '읽기 실패: ' + err.message;
    return;
  }
  renderImportList();
}

async function registerChecked() {
  const checks = Array.from(document.querySelectorAll('.imp-chk')).filter(c => c.checked);
  if (!checks.length) { alert('등록할 매체를 체크해 주세요.'); return; }
  const picked = checks.map(c => {
    const i = Number(c.dataset.i);
    const name = document.querySelector(`.imp-name[data-i="${i}"]`).value.trim();
    return Object.assign({}, IMPORT_ROWS[i], { title: name });
  }).filter(c => c.title);
  if (!picked.length) { alert('매체명이 비어 있습니다.'); return; }

  $('importRunBtn').disabled = true;
  let done = 0;
  try {
    const header = await getMediaHeader();
    if (picked.some(c => c.photos.대표.length || c.photos.위치안내.length)) await ensurePhotoTab();
    let n = MEDIA.reduce((acc, m) => Math.max(acc, parseInt(String(m.media_id).replace(/\D/g, ''), 10) || 0), 0);
    const today = new Date().toISOString().slice(0, 10);

    for (const c of picked) {
      n += 1;
      const id = 'M-' + String(n).padStart(4, '0');
      const obj = Object.assign({ media_id: id, '매체명(추정)': c.title, 검토상태: '자동추출' });
      Object.keys(IMPORT_FIELD_MAP).forEach(k => { obj[IMPORT_FIELD_MAP[k]] = c.fields[k] || ''; });
      await sheetsRequest(SHEETS_BASE() + encodeURIComponent(TAB_MEDIA + '!A1') + ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS', {
        method: 'POST',
        body: JSON.stringify({ values: [toRow(header, obj)] })
      });
      for (const role of ['대표', '위치안내']) {
        for (let k = 0; k < c.photos[role].length; k++) {
          const ph = c.photos[role][k];
          const up = await uploadOriginal(new File([ph.bytes], ph.name, { type: ph.mime }), id);
          await appendPhotoRow({ media_id: id, 역할: role, 순서: k + 1, 제목: '', 표: '', 드라이브ID: up.id, 파일명: ph.name, 등록일: today });
        }
      }
      done += 1;
    }
  } catch (err) {
    alert(`${done}개 등록 후 오류가 났습니다: ` + err.message);
  }
  $('importRunBtn').disabled = false;
  await loadData();
  $('importMsg').textContent = `${done}개 매체를 등록했습니다. 검토상태는 '자동추출'입니다.`;
  IMPORT_ROWS = [];
  $('importList').innerHTML = '';
  $('importRunBtn').style.display = 'none';
}

$('importOpenBtn').addEventListener('click', () => showImport(true));
$('importBackBtn').addEventListener('click', () => showImport(false));
$('importFile').addEventListener('change', onImportFile);
$('importRunBtn').addEventListener('click', registerChecked);
