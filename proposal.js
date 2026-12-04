/* ==== 제안 바구니 · 슬라이드 명세 · PPTX 저장 ====
 * 흐름: 바구니 → 미리보기(preview.js) → PPT 다운로드(writePptx)
 * buildSlideSpecs()가 만든 명세 하나를 화면 미리보기와 PPT 저장이 함께 씁니다.
 * index.html의 전역 변수(MEDIA, $, esc, filterMedia, renderList)를 사용합니다.
 * 라이브러리: pptxgenjs 3.12.0 (index.html에서 먼저 불러옴)
 */

const BASKET = new Set();   // 담은 매체의 media_id

// 제안서 표의 항목 (샘플 PPTX와 같은 순서)
const PROPOSAL_FIELDS = [
  ['지역',       m => m.지역],
  ['위치',       m => m.위치],
  ['매체 종류',  m => m.매체종류],
  ['소재',       m => m.소재],
  ['매체 규격',  m => m.매체규격],
  ['운영 조건',  m => m.운영조건],
  ['총 수량',    m => m.총수량],
  ['월 광고료 (VAT 별도)', m => priceText(m, '월광고료')],
  ['제작비',     m => priceText(m, '제작비')],
  ['비고',       m => m.비고]
];

const FONT = 'Pretendard';
const C = { navy: '1F3A5F', text: '1D1D1F', muted: '6B6B72', head: 'EEF2F7', line: 'CCCCCC', cover: 'DDE6F2' };

// 레이아웃 좌표 (인치, 샘플 PPTX 기준: 슬라이드 13.33 × 7.5)
const POS = {
  rightFull: { x: 6.86, y: 0,    w: 6.47, h: 7.5  },   // 우측 1장 (31페이지)
  rightTop:  { x: 6.86, y: 0,    w: 6.47, h: 3.75 },   // 우측 2장 위 (28페이지)
  rightBot:  { x: 6.86, y: 3.75, w: 6.47, h: 3.75 },   // 우측 2장 아래
  loc:       { x: 0.61, y: 2.5,  w: 3.15, h: 1.79 }    // 위치 안내 (30페이지)
};

/* 가격 행을 "구분: 최소~최대원" 줄 목록으로 */
function priceText(m, kind) {
  const rows = (m.가격 || []).filter(p => p['항목'] === kind);
  if (!rows.length) return '-';
  return rows.map(p => {
    const min = Number(p['금액_최소']);
    const max = Number(p['금액_최대']);
    const range = !p['금액_최소'] ? '-'
      : (p['금액_최대'] && max !== min)
        ? min.toLocaleString('ko-KR') + '~' + max.toLocaleString('ko-KR') + '원'
        : min.toLocaleString('ko-KR') + '원';
    return (p['구분'] ? p['구분'] + ': ' : '') + range;
  }).join('\n');
}

function toggleBasket(id, checked) {
  if (checked) BASKET.add(id); else BASKET.delete(id);
  renderBasket();
}

function renderBasket() {
  const items = MEDIA.filter(m => BASKET.has(m.media_id));
  $('basketCount').textContent = items.length + '개 담김';
  $('basketItems').innerHTML = items.map(m =>
    `<li>${esc(m.매체명 || '(이름 없음)')} <button class="rm" data-id="${esc(m.media_id)}">제거</button></li>`
  ).join('') || '<li class="meta">담긴 매체가 없습니다. 검색 결과에서 "담기"를 체크하세요.</li>';
  $('previewBtn').disabled = items.length === 0;
  document.querySelectorAll('.rm').forEach(b => b.addEventListener('click', () => {
    BASKET.delete(b.dataset.id);
    renderBasket();
    renderList(filterMedia());
  }));
}

function todayText() {
  const d = new Date();
  const pad = n => String(n).padStart(2, '0');
  return { ymd: `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`,
           label: `${d.getFullYear()}.${pad(d.getMonth() + 1)}.${pad(d.getDate())}` };
}

/* 매체의 사진. 사진 관리 기능이 연결되기 전에는 비어 있어 텍스트 레이아웃이 됩니다.
 * m.사진 = { 대표: [이미지 데이터], 위치안내: [이미지 데이터], 편성: [{ title, rows, src }] }
 * 이미지 데이터는 원본 고화질 그대로 사용합니다 (축소하지 않음). */
function getPhotos(m) {
  const p = m.사진 || {};
  return { 대표: p.대표 || [], 위치안내: p.위치안내 || [], 편성: p.편성 || [] };
}

/* 매체 슬라이드: 사진 구성에 따라 레이아웃을 정합니다.
 * 위치안내 사진 있음 → loc (좌측 중간 지도, 표는 아래로)
 * 대표 사진 없음 → text (표 전체 폭)
 * 대표 사진 1장 → right1, 2장 이상 → right2 (앞의 2장만 사용) */
function mediaSlide(m, layout, rep, loc, rows) {
  const full = layout === 'text';
  const leftW = full ? 12.1 : 5.9;
  const images = [];
  if (loc) images.push({ src: loc, ...POS.loc });
  if (rep.length === 1) images.push({ src: rep[0], ...POS.rightFull });
  else if (rep.length >= 2) images.push({ src: rep[0], ...POS.rightTop }, { src: rep[1], ...POS.rightBot });

  const tableY = full ? 1.95 : (loc ? 4.3 : 3.55);
  return {
    kind: 'media', layout,
    texts: [
      { text: 'MEDIA INTRODUCTION', x: 0.52, y: 0.6, w: 4, h: 0.27, size: 10, color: C.muted },
      { text: m.매체명 || '(이름 없음)', x: 0.52, y: 0.9, w: leftW, h: 0.5, size: 22, bold: true, color: C.navy },
      { text: [m.지역, m.위치].filter(Boolean).join(' · '), x: 0.52, y: 1.45, w: leftW, h: 0.35, size: 12, color: C.muted }
    ],
    images,
    table: { x: 0.61, y: tableY, w: full ? 12.1 : 5.51, colW: full ? [2.8, 9.3] : [1.9, 3.61],
             size: full ? 11 : (loc ? 9.5 : 10), rows }
  };
}

/* 편성 페이지 (샘플 7, 9페이지 형식): 매체마다 여러 장 추가 가능 */
function scheduleSlide(m, pg, i) {
  const hasRows = Array.isArray(pg.rows) && pg.rows.length > 0;
  return {
    kind: 'schedule', layout: 'right1',
    texts: [
      { text: 'SCHEDULE', x: 0.52, y: 0.6, w: 4, h: 0.27, size: 10, color: C.muted },
      { text: `${m.매체명 || '(이름 없음)'} · 편성 ${i + 1}`, x: 0.52, y: 0.9, w: 5.9, h: 0.5, size: 22, bold: true, color: C.navy },
      { text: pg.title || '', x: 0.52, y: 1.45, w: 5.9, h: 0.35, size: 12, color: C.muted }
    ],
    images: pg.src ? [{ src: pg.src, ...POS.rightFull }] : [],
    table: hasRows ? { x: 0.61, y: 1.95, w: 5.51, colW: [1.9, 3.61], size: 10, rows: pg.rows } : null
  };
}

/* 제안서 전체 슬라이드 명세 (화면 미리보기와 PPT 저장이 함께 씁니다) */
function buildSlideSpecs(items, advertiser) {
  const today = todayText();
  const slides = [{
    kind: 'cover', bg: C.navy,
    texts: [
      { text: '옥외매체 제안서', x: 0.8, y: 2.4, w: 11.7, h: 1.0, size: 36, bold: true, color: 'FFFFFF' },
      { text: (advertiser ? advertiser + ' 귀중\n' : '') + today.label, x: 0.8, y: 3.6, w: 11.7, h: 1.0, size: 18, color: C.cover }
    ],
    images: [], table: null
  }];

  items.forEach(m => {
    const ph = getPhotos(m);
    const rep = ph.대표.slice(0, 2);
    const loc = ph.위치안내[0] || null;
    const layout = loc ? 'loc' : rep.length === 0 ? 'text' : rep.length === 1 ? 'right1' : 'right2';
    const rows = PROPOSAL_FIELDS.map(([label, get]) => [label, String(get(m) || '-')]);
    slides.push(mediaSlide(m, layout, rep, loc, rows));
    ph.편성.forEach((pg, i) => slides.push(scheduleSlide(m, pg, i)));
  });
  return slides;
}

/* 슬라이드 명세를 .pptx 파일로 저장 (Pretendard 글꼴 지정) */
function writePptx(slides) {
  if (!slides || !slides.length) return;
  if (typeof PptxGenJS === 'undefined') {
    alert('제안서 라이브러리를 불러오지 못했습니다. 인터넷 연결이나 회사 보안 설정을 확인해 주세요.');
    return;
  }
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';            // 13.33 x 7.5 in
  pptx.title = '옥외매체 제안서';

  slides.forEach(s => {
    const slide = pptx.addSlide();
    if (s.bg) slide.background = { color: s.bg };
    (s.texts || []).forEach(t => slide.addText(t.text, {
      x: t.x, y: t.y, w: t.w, h: t.h, fontFace: FONT, fontSize: t.size,
      bold: !!t.bold, color: t.color, valign: 'top', margin: 0
    }));
    (s.images || []).forEach(im => slide.addImage({
      data: im.src, x: im.x, y: im.y, w: im.w, h: im.h,
      sizing: { type: 'contain', w: im.w, h: im.h }
    }));
    if (s.table) {
      const t = s.table;
      slide.addTable(t.rows.map(([label, value]) => [
        { text: label, options: { bold: true, fill: { color: C.head } } },
        { text: String(value) }
      ]), {
        x: t.x, y: t.y, w: t.w, colW: t.colW,
        fontFace: FONT, fontSize: t.size, color: C.text,
        border: { type: 'solid', color: C.line, pt: 0.75 },
        valign: 'middle'
      });
    }
  });

  const today = todayText();
  pptx.writeFile({ fileName: `옥외매체_제안서_${today.ymd}.pptx` });
}

renderBasket();
