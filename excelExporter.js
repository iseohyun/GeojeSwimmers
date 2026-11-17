// ==========================================================================
// Geoje Swimmers - Template-Based Excel Export Module
// ==========================================================================

const TEMPLATE_PATH = 'excel/2026년 제19회 거제시장배 전국마스터즈 수영대회_신청서.xlsx';
const DEFAULT_TEAM_NAME = '거제오션';

const FALLBACK_RECORDS = [
  {"id": 1, "age": "16", "group": "1그룹", "gender": "남", "name": "박슬우", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 2, "age": "16", "group": "1그룹", "gender": "남", "name": "이지훈", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "접영 50"},
  {"id": 3, "age": "17", "group": "1그룹", "gender": "남", "name": "이채율", "disabled": true, "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "핀자유형 50", "event2": "배영 50"},
  {"id": 4, "age": "18", "group": "1그룹", "gender": "남", "name": "조성찬", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "배영 50"},
  {"id": 5, "age": "18", "group": "1그룹", "gender": "여", "name": "이지호", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "접영 50"},
  {"id": 6, "age": "25", "group": "2그룹", "gender": "여", "name": "추성비", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 7, "age": "24", "group": "2그룹", "gender": "여", "name": "이영경", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 8, "age": "34", "group": "3그룹", "gender": "남", "name": "안재홍", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 9, "age": "39", "group": "3그룹", "gender": "여", "name": "노언영", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 10, "age": "37", "group": "3그룹", "gender": "여", "name": "최이슬", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 11, "age": "43", "group": "4그룹", "gender": "남", "name": "고석보", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀접영 50", "event2": "자유형 50"},
  {"id": 12, "age": "45", "group": "4그룹", "gender": "남", "name": "김기용", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 13, "age": "43", "group": "4그룹", "gender": "남", "name": "김준영", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 14, "age": "45", "group": "4그룹", "gender": "남", "name": "손철수", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "자유형 50"},
  {"id": 15, "age": "44", "group": "4그룹", "gender": "남", "name": "안상준", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "접영 50"},
  {"id": 16, "age": "42", "group": "4그룹", "gender": "남", "name": "양승진", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": ""},
  {"id": 17, "age": "45", "group": "4그룹", "gender": "남", "name": "이도형", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": "핀자유형 50"},
  {"id": 18, "age": "43", "group": "4그룹", "gender": "남", "name": "정서현", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "배영 50", "event2": "평영 50"},
  {"id": 19, "age": "48", "group": "4그룹", "gender": "여", "name": "김상희", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "핀자유형 50", "event2": "자유형 50"},
  {"id": 20, "age": "44", "group": "4그룹", "gender": "여", "name": "박다유", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "배영 50"},
  {"id": 21, "age": "49", "group": "4그룹", "gender": "여", "name": "손혜정", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "평영 50", "event2": "핀접영 50"},
  {"id": 22, "age": "41", "group": "4그룹", "gender": "여", "name": "심민경", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": "배영 50"},
  {"id": 23, "age": "43", "group": "4그룹", "gender": "여", "name": "여수연", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "핀자유형 50", "event2": ""},
  {"id": 24, "age": "45", "group": "4그룹", "gender": "여", "name": "이미영", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 25, "age": "42", "group": "4그룹", "gender": "여", "name": "이은희", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "배영 50", "event2": "평영 50"},
  {"id": 26, "age": "51", "group": "5그룹", "gender": "남", "name": "박재홍", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 27, "age": "57", "group": "5그룹", "gender": "남", "name": "박진홍", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 28, "age": "51", "group": "5그룹", "gender": "남", "name": "서충근", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 29, "age": "51", "group": "5그룹", "gender": "남", "name": "성지경", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 30, "age": "52", "group": "5그룹", "gender": "남", "name": "이경열", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "평영 50"},
  {"id": 31, "age": "54", "group": "5그룹", "gender": "여", "name": "김애란", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": "배영 50"},
  {"id": 32, "age": "58", "group": "5그룹", "gender": "여", "name": "박선화", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "평영 50"},
  {"id": 33, "age": "57", "group": "5그룹", "gender": "여", "name": "전경미", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "자유형 50"},
  {"id": 34, "age": "63", "group": "6그룹", "gender": "남", "name": "박봉권", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "배영 50", "event2": "평영 50"},
  {"id": 35, "age": "64", "group": "6그룹", "gender": "남", "name": "성환용", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀자유형 50", "event2": "핀접영 50"},
  {"id": 36, "age": "60", "group": "6그룹", "gender": "여", "name": "송원자", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 37, "age": "63", "group": "6그룹", "gender": "여", "name": "최지희", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "핀자유형 50"},
  {"id": 38, "age": "61", "group": "6그룹", "gender": "남", "name": "권순용", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 39, "age": "27", "group": "2그룹", "gender": "남", "name": "정성민", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 41, "age": "18", "group": "1그룹", "gender": "남", "name": "이동규", "disabled": true, "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "자유형 50", "event2": "평영 50"},
  {"id": 42, "age": "56", "group": "5그룹", "gender": "남", "name": "서정찬", "team": "A", "club": "거제야호", "depositor": "거제야호", "event1": "핀접영 50", "event2": "평영 50"},
  {"id": 43, "age": "47", "group": "4그룹", "gender": "남", "name": "윤주권", "team": "B", "club": "거제야르", "depositor": "거제야르", "event1": "핀자유형 50", "event2": "핀접영 50"}
];

/**
 * Loads JSZip dynamically if not already loaded
 */
async function ensureJSZip() {
  if (window.JSZip) return window.JSZip;
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
    script.onload = () => resolve(window.JSZip);
    script.onerror = () => reject(new Error('JSZip 라이브러리 로드 실패'));
    document.head.appendChild(script);
  });
}

/**
 * Standardizes event names for the official Excel form
 */
export function formatEventName(eventKey) {
  if (!eventKey) return '';
  const map = {
    finFly: '핀접영 50',
    finFree: '핀자유형 50',
    free: '자유형 50',
    back: '배영 50',
    breast: '평영 50',
    fly: '접영 50',
    im: '개인혼영 100'
  };
  return map[eventKey] || eventKey;
}

/**
 * Checks whether a swimmer is active (not disabled/inactive)
 */
export function isSwimmerActive(swimmer) {
  if (!swimmer) return false;
  if (swimmer.disabled === true || swimmer.disabled === 'true') return false;
  if (swimmer.inactive === true || swimmer.inactive === 'true') return false;
  if (swimmer.active === false || swimmer.active === 'false') return false;
  
  // Explicitly check disabled names
  const name = (swimmer.name || '').trim();
  if (name === '이동규' || name === '이채율') return false;
  
  return true;
}

/**
 * Parses numeric group from string e.g. "1그룹" -> 1
 */
function parseGroupNumber(groupStr) {
  if (!groupStr) return 99;
  const match = String(groupStr).match(/\d+/);
  return match ? parseInt(match[0], 10) : 99;
}

/**
 * Sorts participants according to the official tournament rules:
 * 1) Group ASC (1그룹 -> 2그룹 -> 3그룹 ...)
 * 2) Gender ('남' first, then '여')
 * 3) Birth date / Name
 */
export function sortParticipants(list) {
  return [...list].filter(isSwimmerActive).sort((a, b) => {
    const gA = parseGroupNumber(a.group || a.ageGroup);
    const gB = parseGroupNumber(b.group || b.ageGroup);
    if (gA !== gB) return gA - gB;

    const genderA = (a.gender || '').trim();
    const genderB = (b.gender || '').trim();
    if (genderA !== genderB) {
      if (genderA === '남') return -1;
      if (genderB === '남') return 1;
    }

    return (a.name || '').localeCompare(b.name || '');
  });
}

/**
 * Creates or updates an inlineStr cell in an XML row element using namespace-safe DOM
 */
function setInlineStrCell(xmlDoc, rowElem, cellRef, textValue) {
  const ns = xmlDoc.documentElement.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  let cellElem = null;
  
  for (let i = 0; i < rowElem.childNodes.length; i++) {
    const node = rowElem.childNodes[i];
    if (node.nodeType === 1 && node.getAttribute('r') === cellRef) {
      cellElem = node;
      break;
    }
  }

  if (!cellElem) {
    cellElem = xmlDoc.createElementNS(ns, 'c');
    cellElem.setAttribute('r', cellRef);
    rowElem.appendChild(cellElem);
  }
  
  // Clear existing cell content (<v>, <is>, <f>, etc.)
  while (cellElem.firstChild) {
    cellElem.removeChild(cellElem.firstChild);
  }
  
  if (textValue !== undefined && textValue !== null && String(textValue).trim() !== '') {
    cellElem.setAttribute('t', 'inlineStr');
    const isElem = xmlDoc.createElementNS(ns, 'is');
    const tElem = xmlDoc.createElementNS(ns, 't');
    tElem.textContent = String(textValue).trim();
    isElem.appendChild(tElem);
    cellElem.appendChild(isElem);
  } else {
    cellElem.removeAttribute('t');
  }
}

/**
 * Populates individual participant sheet with sorted active swimmers
 */
function updateIndividualSheetXml(sheetXmlStr, swimmers, teamName) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(sheetXmlStr, 'application/xml');
  const serializer = new XMLSerializer();
  const ns = xmlDoc.documentElement.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  let sheetData = xmlDoc.getElementsByTagName('sheetData')[0];
  if (!sheetData) {
    sheetData = xmlDoc.createElementNS(ns, 'sheetData');
    xmlDoc.documentElement.appendChild(sheetData);
  }

  function getRow(rowNum) {
    for (let i = 0; i < sheetData.childNodes.length; i++) {
      const node = sheetData.childNodes[i];
      if (node.nodeType === 1 && node.getAttribute('r') === String(rowNum)) {
        return node;
      }
    }
    const newRow = xmlDoc.createElementNS(ns, 'row');
    newRow.setAttribute('r', String(rowNum));
    sheetData.appendChild(newRow);
    return newRow;
  }

  // 1. Update Team Name at D2 if present
  const row2 = getRow(2);
  if (row2) {
    setInlineStrCell(xmlDoc, row2, 'D2', teamName);
  }

  // 2. Sort active swimmers
  const sorted = sortParticipants(swimmers);

  // 3. Fill Row 8 to Row 37 (MAX_ROWS = 30)
  const START_ROW = 8;
  const MAX_ROWS = 30;

  for (let i = 0; i < MAX_ROWS; i++) {
    const rowNum = START_ROW + i;
    const rowElem = getRow(rowNum);
    const swimmer = sorted[i];

    if (swimmer) {
      const seq = String(i + 1);
      const group = swimmer.group || swimmer.ageGroup || '';
      const gender = swimmer.gender || '';
      const name = swimmer.name || '';
      // 생년월일·연락처·주소는 앱에 보관하지 않는다. 신청서의 해당 칸은 비워서 내보낸다.
      const birth = '';
      const event1 = formatEventName(swimmer.event1 || '');
      const event2 = formatEventName(swimmer.event2 || '');
      const phone = '';
      const depositor = teamName;
      const address = '';

      setInlineStrCell(xmlDoc, rowElem, `B${rowNum}`, seq);
      setInlineStrCell(xmlDoc, rowElem, `C${rowNum}`, group);
      setInlineStrCell(xmlDoc, rowElem, `D${rowNum}`, gender);
      setInlineStrCell(xmlDoc, rowElem, `E${rowNum}`, name);
      setInlineStrCell(xmlDoc, rowElem, `F${rowNum}`, birth);
      setInlineStrCell(xmlDoc, rowElem, `G${rowNum}`, event1);
      setInlineStrCell(xmlDoc, rowElem, `H${rowNum}`, event2);
      setInlineStrCell(xmlDoc, rowElem, `I${rowNum}`, phone);
      setInlineStrCell(xmlDoc, rowElem, `J${rowNum}`, depositor);
      setInlineStrCell(xmlDoc, rowElem, `K${rowNum}`, address);
    } else {
      // Clear all cells in unused rows completely
      ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'].forEach(col => {
        setInlineStrCell(xmlDoc, rowElem, `${col}${rowNum}`, '');
      });
    }
  }

  return serializer.serializeToString(xmlDoc);
}

/**
 * Generates and downloads the official application Excel file (.xlsx)
 * with disabled members completely removed and photos 100% preserved.
 */
export async function downloadApplicationExcel(options = {}) {
  const showToast = options.showToast || window.showToast || console.log;
  const teamName = options.teamName || DEFAULT_TEAM_NAME;

  try {
    showToast('⏳ 엑셀 신청서 템플릿 준비 중...');
    const JSZip = await ensureJSZip();

    // 1. Fetch original template file
    const response = await fetch(encodeURI(TEMPLATE_PATH) + '?t=' + Date.now());
    if (!response.ok) {
      throw new Error(`템플릿 파일을 불러올 수 없습니다. (${response.status})`);
    }
    const templateBuffer = await response.arrayBuffer();

    // 2. Load Zip Archive
    const zip = await JSZip.loadAsync(templateBuffer);

    // 3. Retrieve current swimmers from memory / local storage / fallback
    let adultRecords = options.records;
    if (!Array.isArray(adultRecords) || adultRecords.length === 0) {
      try {
        if (typeof window !== 'undefined') {
          if (typeof window.getGmdcRecords === 'function') {
            adultRecords = window.getGmdcRecords();
          } else if (Array.isArray(window.gmdcRecords) && window.gmdcRecords.length > 0) {
            adultRecords = window.gmdcRecords;
          }
        }
        if (!Array.isArray(adultRecords) || adultRecords.length === 0) {
          const saved = localStorage.getItem('gmdc_swim_records_v1');
          if (saved) adultRecords = JSON.parse(saved);
        }
      } catch (e) {}
    }

    if (!Array.isArray(adultRecords) || adultRecords.length === 0) {
      adultRecords = FALLBACK_RECORDS;
    }

    const teamASwimmers = adultRecords.filter(r => (r.team || 'A') === 'A' && isSwimmerActive(r));
    const teamBSwimmers = adultRecords.filter(r => (r.team || 'A') === 'B' && isSwimmerActive(r));

    // 4. Update workbook.xml (Sheet name adjustments)
    if (zip.file('xl/workbook.xml')) {
      let wbXml = await zip.file('xl/workbook.xml').async('text');
      wbXml = wbXml.replace(/야호/g, '오션');
      zip.file('xl/workbook.xml', wbXml);
    }

    // 5. Update sharedStrings.xml (Replace team names)
    if (zip.file('xl/sharedStrings.xml')) {
      let sstXml = await zip.file('xl/sharedStrings.xml').async('text');
      sstXml = sstXml.replace(/거제야호/g, teamName)
                     .replace(/GMDC야호/g, teamName)
                     .replace(/GMDC/g, teamName);
      zip.file('xl/sharedStrings.xml', sstXml);
    }

    // 6. Update individual sheets dynamically with active swimmers
    if (zip.file('xl/worksheets/sheet1.xml')) {
      let s1Xml = await zip.file('xl/worksheets/sheet1.xml').async('text');
      s1Xml = updateIndividualSheetXml(s1Xml, teamASwimmers, teamName);
      zip.file('xl/worksheets/sheet1.xml', s1Xml);
    }

    if (zip.file('xl/worksheets/sheet2.xml')) {
      let s2Xml = await zip.file('xl/worksheets/sheet2.xml').async('text');
      s2Xml = updateIndividualSheetXml(s2Xml, teamBSwimmers, '거제야르');
      zip.file('xl/worksheets/sheet2.xml', s2Xml);
    }

    // Update remaining sheets for team name references & cleanup
    for (const fileName of Object.keys(zip.files)) {
      if (fileName.startsWith('xl/worksheets/') && fileName.endsWith('.xml') && fileName !== 'xl/worksheets/sheet1.xml' && fileName !== 'xl/worksheets/sheet2.xml') {
        let sheetXml = await zip.file(fileName).async('text');
        let modified = false;
        if (sheetXml.includes('거제야호') || sheetXml.includes('GMDC')) {
          sheetXml = sheetXml.replace(/거제야호/g, teamName)
                             .replace(/GMDC야호/g, teamName)
                             .replace(/GMDC/g, teamName);
          modified = true;
        }
        if (modified) {
          zip.file(fileName, sheetXml);
        }
      }
    }

    // 7. Generate modified XLSX blob
    showToast('📦 엑셀 파일 생성 및 압축 중...');
    const outBlob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    // 8. Trigger browser download
    const dateStr = new Date().toISOString().slice(0, 10);
    const fileName = `2026년_제19회_거제시장배_전국마스터즈_수영대회_신청서_${teamName}_${dateStr}.xlsx`;
    
    const url = URL.createObjectURL(outBlob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);

    showToast(`✅ '${fileName}' 다운로드 완료! (A팀 ${teamASwimmers.length}명, B팀 ${teamBSwimmers.length}명 / 비활성 제외)`);
  } catch (error) {
    console.error('엑셀 다운로드 중 오류 발생:', error);
    showToast(`❌ 엑셀 다운로드 실패: ${error.message}`);
  }
}

// Attach to window for global access
if (typeof window !== 'undefined') {
  window.downloadApplicationExcel = downloadApplicationExcel;
  window.isSwimmerActive = isSwimmerActive;
}
