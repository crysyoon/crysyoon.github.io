/* ==== 제안 바구니 & 제안서(.pptx) 생성 ====
 * index.html의 전역 변수(MEDIA, $, esc, won, renderList, filterMedia)를 사용합니다.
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

const FONT = 'Malgun Gothic';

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
  $('makeProposalBtn').disabled = items.length === 0;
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

function makeProposal() {
  const items = MEDIA.filter(m => BASKET.has(m.media_id));
  if (!items.length) return;
  if (typeof PptxGenJS === 'undefined') {
    alert('제안서 라이브러리를 불러오지 못했습니다. 인터넷 연결이나 회사 보안 설정을 확인해 주세요.');
    return;
  }

  const advertiser = $('advertiser').value.trim();
  const today = todayText();
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';            // 13.33 x 7.5 in
  pptx.title = '옥외매체 제안서';

  // 표지
  const cover = pptx.addSlide();
  cover.background = { color: '1F3A5F' };
  cover.addText('옥외매체 제안서', {
    x: 0.8, y: 2.4, w: 11.7, h: 1.0, fontFace: FONT, fontSize: 36, bold: true, color: 'FFFFFF'
  });
  cover.addText((advertiser ? advertiser + ' 귀중' : '') + (advertiser ? '\n' : '') + today.label, {
    x: 0.8, y: 3.6, w: 11.7, h: 1.0, fontFace: FONT, fontSize: 18, color: 'DDE6F2'
  });

  // 매체별 슬라이드
  items.forEach(m => {
    const s = pptx.addSlide();
    s.addText(m.매체명 || '(이름 없음)', {
      x: 0.5, y: 0.3, w: 12.3, h: 0.7, fontFace: FONT, fontSize: 24, bold: true, color: '1F3A5F'
    });
    s.addText([m.지역, m.위치].filter(Boolean).join(' · '), {
      x: 0.5, y: 0.95, w: 12.3, h: 0.4, fontFace: FONT, fontSize: 14, color: '6B6B72'
    });
    const rows = PROPOSAL_FIELDS.map(([label, get]) => [
      { text: label, options: { bold: true, fill: { color: 'EEF2F7' } } },
      { text: String(get(m) || '-') }
    ]);
    s.addTable(rows, {
      x: 0.5, y: 1.5, w: 12.3, colW: [2.8, 9.5],
      fontFace: FONT, fontSize: 12, color: '1D1D1F',
      border: { type: 'solid', color: 'CCCCCC', pt: 0.75 },
      valign: 'middle'
    });
  });

  pptx.writeFile({ fileName: `옥외매체_제안서_${today.ymd}.pptx` });
}

$('makeProposalBtn').addEventListener('click', makeProposal);
renderBasket();
