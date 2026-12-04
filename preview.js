/* ==== 제안서 미리보기 (화면) ====
 * proposal.js 의 buildSlideSpecs()가 만든 슬라이드 명세를 화면에 그립니다.
 * PPT 다운로드(writePptx)도 같은 명세를 쓰므로 화면과 PPT의 배치가 같습니다.
 * 좌표 단위는 인치이며, 화면에서는 1인치 = 72px 로 보여 줍니다.
 */

let CURRENT_SLIDES = [];
const SLIDE_PX_W = 960;    // 13.33in × 72
const SLIDE_PX_H = 540;    // 7.5in × 72
const toPx = v => (v * 72) + 'px';

function boxStyle(o) {
  return `left:${toPx(o.x)};top:${toPx(o.y)};width:${toPx(o.w)};height:${toPx(o.h)}`;
}

function slideHtml(s) {
  let html = '';
  if (s.bg) html += `<div style="position:absolute;inset:0;background:#${s.bg}"></div>`;
  (s.texts || []).forEach(t => {
    html += `<div class="pv-text" style="${boxStyle(t)};font-size:${t.size}pt;font-weight:${t.bold ? 700 : 400};color:#${t.color}">${esc(t.text).replace(/\n/g, '<br>')}</div>`;
  });
  (s.images || []).forEach(im => {
    html += `<img class="pv-img" src="${esc(im.src)}" style="${boxStyle(im)};object-fit:contain" alt="">`;
  });
  if (s.table) {
    const t = s.table;
    const cols = t.colW.map(c => `<col style="width:${toPx(c)}">`).join('');
    const rows = t.rows.map(([label, value]) =>
      `<tr><th>${esc(label)}</th><td>${esc(value).replace(/\n/g, '<br>')}</td></tr>`).join('');
    html += `<table class="pv-table" style="position:absolute;left:${toPx(t.x)};top:${toPx(t.y)};width:${toPx(t.w)};font-size:${t.size}pt"><colgroup>${cols}</colgroup>${rows}</table>`;
  }
  return html;
}

function kindLabel(s) {
  return s.kind === 'cover' ? '표지' : s.kind === 'schedule' ? '편성 페이지' : '매체';
}

function showPreview(on) {
  $('preview').style.display = on ? 'block' : 'none';
  $('basket').style.display = on ? 'none' : 'block';
  $('list').style.display = on ? 'none' : 'block';
  $('detail').style.display = 'none';
  $('editor').style.display = 'none';
  window.scrollTo(0, 0);
}

// 미리보기 칸 너비에 맞춰 슬라이드를 축소/확대
function fitPreview() {
  document.querySelectorAll('.pv-box').forEach(box => {
    const scale = box.clientWidth / SLIDE_PX_W;
    box.querySelector('.pv-slide').style.transform = `scale(${scale})`;
    box.style.height = (SLIDE_PX_H * scale) + 'px';
  });
}

async function openPreview() {
  const items = MEDIA.filter(m => BASKET.has(m.media_id));
  if (!items.length) return;
  $('previewCount').textContent = '사진 불러오는 중...';
  showPreview(true);
  try {
    await resolvePhotos(items);
  } catch (e) {
    alert('사진을 불러오지 못했습니다: ' + e.message);
  }
  CURRENT_SLIDES = buildSlideSpecs(items, $('advertiser').value.trim());
  $('previewCount').textContent = `매체 ${items.length}개 · 슬라이드 ${CURRENT_SLIDES.length}장`;
  $('previewSlides').innerHTML = CURRENT_SLIDES.map((s, i) => `
    <div class="pv-label">${i + 1}. ${kindLabel(s)}</div>
    <div class="pv-box"><div class="pv-slide">${slideHtml(s)}</div></div>`).join('');
  showPreview(true);
  fitPreview();
}

$('previewBtn').addEventListener('click', openPreview);
$('previewBackBtn').addEventListener('click', () => showPreview(false));
$('downloadPptBtn').addEventListener('click', () => writePptx(CURRENT_SLIDES));
window.addEventListener('resize', () => {
  if ($('preview').style.display === 'block') fitPreview();
});
