// server.js
console.log("🔥 FILE PATH:", __filename);

// =======================================
// AML Monitor API v14 (HISTORY)
// - KoFIU VASP (엑셀 자동 다운로드 + 미갱신 자동 파싱 + fallback)
// - KoFIU 금융거래 제한대상자 (원격 PDF + 로컬 PDF + diff)
// - OFAC SDN (자동 XML + history)
// - UN 제재 리스트 (자동 XML + history)
// =======================================

const xml2js = require("xml2js");
const express = require("express");
const cors = require("cors");
const axios = require("axios");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");
const pdfParse = require("pdf-parse");

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());

// 공통 KoFIU 헤더
const KOFIU_HEADERS = {
  "User-Agent": "Mozilla/5.0",
  Accept: "application/json, text/javascript, */*; q=0.01",
  Referer: "https://www.kofiu.go.kr/",
};

// 공통 데이터 폴더 & 히스토리 파일 경로
const DATA_DIR = path.join(__dirname, "data");
const OFAC_HISTORY_PATH = path.join(DATA_DIR, "ofac_history.json");
const UN_HISTORY_PATH = path.join(DATA_DIR, "un_history.json");

// 공통: 히스토리 로드/저장 유틸
function loadHistory(historyPath) {
  try {
    if (!fs.existsSync(historyPath)) return [];
    const raw = fs.readFileSync(historyPath, "utf8");
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    console.warn("[HISTORY] load error:", historyPath, e.message || e);
    return [];
  }
}

function saveHistory(historyPath, snapshots) {
  try {
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    fs.writeFileSync(historyPath, JSON.stringify(snapshots, null, 2), "utf8");
  } catch (e) {
    console.warn("[HISTORY] save error:", historyPath, e.message || e);
  }
}

// 공통: 마지막 스냅샷과 비교해서 동일하면 추가 안 함
function appendHistorySnapshot(historyPath, snapshot) {
  const list = loadHistory(historyPath);
  const last = list[list.length - 1];

  if (
    last &&
    last.updatedAt === snapshot.updatedAt &&
    last.total === snapshot.total &&
    (last.totalKorea || 0) === (snapshot.totalKorea || 0)
  ) {
    // 기준일/총건수/한국건수 모두 같으면 스킵
    return;
  }

  list.push(snapshot);
  saveHistory(historyPath, list);
}

/* =======================================================
   1) KoFIU VASP (정상 신고 + 미갱신 자동 파싱)
======================================================= */

const VASP_OR = "194"; // 게시글 번호
const VASP_SECD = "0007"; // 게시판 코드

// 첨부파일 리스트 API
const VASP_FILE_API =
  "https://www.kofiu.go.kr/cmn/board/selectBoardListFile.do" +
  `?ntcnYardOrdrNo=${VASP_OR}&seCd=${VASP_SECD}`;

// 정상 fallback 27개 (엑셀 파싱 실패 시)
const VASP_FALLBACK_DATA = [
  { no: 1, service: "업비트", company: "두나무 주식회사", ceo: "오경석" },
  { no: 2, service: "코빗", company: "주식회사 코빗", ceo: "오세진" },
  { no: 3, service: "코인원", company: "주식회사 코인원", ceo: "이성현" },
  { no: 4, service: "빗썸", company: "주식회사 빗썸", ceo: "이재원" },
  { no: 5, service: "플라이빗", company: "주식회사 한국디지털거래소", ceo: "김석진" },
  { no: 6, service: "고팍스", company: "주식회사 스트리미", ceo: "이준행" },
  { no: 7, service: "BTX", company: "차일들리 주식회사", ceo: "김은태" },
  { no: 8, service: "포블", company: "주식회사 포블게이트", ceo: "안현준" },
  { no: 9, service: "코어닥스", company: "㈜코어닥스", ceo: "김찬우" },
  { no: 10, service: "비블록", company: "주식회사 그레이브릿지", ceo: "황익찬" },
  { no: 11, service: "오케이비트", company: "주식회사 포리스닥스코리아리미티드", ceo: "라파엘드마르코이멜로" },
  { no: 12, service: "빗크몬", company: "주식회사 골든퓨쳐스", ceo: "권정만" },
  { no: 13, service: "프라뱅", company: "주식회사 프라뱅", ceo: "김상진" },
  { no: 14, service: "보라비트", company: "주식회사 뱅코", ceo: "김성훈" },
  { no: 15, service: "코다(KODA)", company: "주식회사 한국디지털에셋", ceo: "조진석" },
  { no: 16, service: "케이닥(KDAC)", company: "주식회사 한국디지털자산수탁", ceo: "조성일, 김준홍" },
  { no: 17, service: "오하이월렛", company: "주식회사 월렛원", ceo: "강준우, 박인수" },
  { no: 18, service: "하이퍼리즘", company: "주식회사 하이퍼리즘", ceo: "오상록, 이원준" },
  { no: 19, service: "오아시스거래소", company: "㈜가디언홀딩스", ceo: "이동민" },
  { no: 20, service: "커스텔라", company: "주식회사 마인드시프트", ceo: "박용건" },
  { no: 21, service: "인피닛블록", company: "주식회사 인피닛블록", ceo: "정구태" },
  { no: 22, service: "디에스알브이랩스", company: "㈜디에스알브이랩스", ceo: "김지윤" },
  { no: 23, service: "비댁스", company: "비댁스 주식회사", ceo: "류홍열" },
  { no: 24, service: "INEX(인엑스)", company: "㈜인피니티익스체인지코리아", ceo: "이재강" },
  { no: 25, service: "돌핀(Dolfin)", company: "㈜웨이브릿지", ceo: "오종욱" },
  { no: 26, service: "바우맨", company: "㈜해피블록", ceo: "김규윤" },
  { no: 27, service: "로빗", company: "㈜블로세이프", ceo: "한성주" },
];

// KoFIU 제공 미갱신 문구 (엑셀에 들어있는 것과 동일 형식)
const VASP_EXPIRED_NOTE_FALLBACK =
  "※ 신고 유효기간 만료된 미갱신 사업자 : 지닥(GDAC)(㈜피어테크), 프로비트(오션스㈜), 후오비코리아(후오비㈜), 플랫타익스체인지(㈜플랫타이엑스), 한빗코(㈜한빗코코리아), 비트레이드(㈜블록체인컴퍼니), 코인엔코인(㈜코엔코코리아), 캐셔레스트(㈜뉴링크), 텐앤텐(㈜텐앤텐), 에이프로빗(㈜에이프로코리아), 마이키핀월렛(㈜씨피랩스), 큐비트(큐비트㈜), 카르도(㈜카르도), 델리오(㈜델리오), 페이코인(PayProtocol AG), 코인빗(㈜엑시아소프트)";

const VASP_EXPIRED_NOTE_2 =
  "※ 미갱신 사업자도 이용자 자산의 이전·반환이 완료될 때까지, 「가상자산이용자보호법」상 가상자산사업자에 해당";

// ▶ 미갱신 한 줄을 "서비스명 / 법인명"으로 쪼개기
function splitExpiredText(raw) {
  if (!raw) return { service: "", company: raw };

  const parens = raw.match(/\([^()]*\)/g) || [];

  if (parens.length >= 2) {
    const company = parens[parens.length - 1].replace(/[()]/g, "").trim();
    const lastIdx = raw.lastIndexOf("(");
    const service = raw.slice(0, lastIdx).trim();
    return { service, company };
  }

  if (parens.length === 1) {
    const company = parens[0].replace(/[()]/g, "").trim();
    const service = raw.split("(")[0].trim();
    return { service, company };
  }

  return { service: raw.trim(), company: "" };
}

// ▶ Fallback (27개 + 미갱신 자동) – 엑셀 완전 실패 시 사용
function getFallbackVasp() {
  const note = VASP_EXPIRED_NOTE_FALLBACK;

  const expired = note
    .replace("※ 신고 유효기간 만료된 미갱신 사업자 :", "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean)
    .map((raw, idx) => {
      const { service, company } = splitExpiredText(raw);
      return {
        no: 1001 + idx,
        service,
        company,
      };
    });

  return {
    source: "embedded",
    updatedAt: "2025-10-22T00:00:00.000Z",
    total: VASP_FALLBACK_DATA.length,
    normal: VASP_FALLBACK_DATA,
    expired,
    expiredNote: VASP_EXPIRED_NOTE_2,
  };
}

// ▶ KoFIU 파일 메타 → 실제 엑셀 다운로드 URL 만들기
async function fetchLatestVaspExcelUrlFromKofiu() {
  const res = await axios.get(VASP_FILE_API, {
    headers: KOFIU_HEADERS,
  });

  const body = res.data;
  const list = body.resultList || body.fileList || body || [];

  const arr = Array.isArray(list) ? list : [];
  if (arr.length === 0) {
    throw new Error("KoFIU VASP 첨부파일 리스트가 비어 있습니다.");
  }

  // .xlsx인 첫 파일 선택
  const file =
    arr.find((f) => String(f.fileNm || f.fileNm || "").endsWith(".xlsx")) ||
    arr[0];

  const fileNm = file.fileNm || file.FILE_NM || file.fileNmOrigin;
  const fileOrdrNo = file.fileOrdrNo || file.FILE_ORDR_NO || 1;
  const ordrNo = file.ordrNo || file.ORDR_NO || VASP_OR;
  const seCd = file.seCd || file.SE_CD || VASP_SECD;

  if (!fileNm) {
    throw new Error("KoFIU VASP 엑셀 파일명을 찾지 못했습니다.");
  }

  const downloadUrl =
    "https://www.kofiu.go.kr/cmn/file/downloadBoard.do" +
    `?fileNm=${encodeURIComponent(fileNm)}` +
    `&fileOrdrNo=${fileOrdrNo}` +
    `&ordrNo=${ordrNo}` +
    `&seCd=${seCd}`;

  console.log("[KoFIU VASP] download url:", downloadUrl);
  return downloadUrl;
}

// ▶ 엑셀 바이너리 다운로드
async function fetchLatestVaspExcelBuffer() {
  const url = await fetchLatestVaspExcelUrlFromKofiu();
  const res = await axios.get(url, {
    responseType: "arraybuffer",
    headers: {
      "User-Agent": "Mozilla/5.0",
      Accept:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*",
      Referer: "https://www.kofiu.go.kr/",
    },
  });
  return Buffer.from(res.data);
}

// ▶ 엑셀에서 기준일(YYYY.MM.DD) 추출
function extractVaspBaseDate(sheet) {
  const range = XLSX.utils.decode_range(sheet["!ref"]);
  const maxRow = Math.min(range.e.r, 14);

  const dateRegex = /(\d{4})\.(\d{1,2})\.(\d{1,2})/;

  for (let r = 0; r <= maxRow; r++) {
    for (let c = 0; c <= range.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.v == null) continue;
      const text = String(cell.v);
      const m = text.match(dateRegex);
      if (m) {
        const [_, y, mo, d] = m;
        const yyyy = y;
        const mm = mo.padStart(2, "0");
        const dd = d.padStart(2, "0");
        return `${yyyy}-${mm}-${dd}T00:00:00.000Z`;
      }
    }
  }

  return null;
}

// ▶ 엑셀 파싱: 정상 27개 + 미갱신 문구 자동 추출
function parseVaspExcel(buffer) {
  const wb = XLSX.read(buffer, { type: "buffer" });
  const sheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];

  const range = XLSX.utils.decode_range(sheet["!ref"]);

  // 1) 헤더 행 탐색 (상위 15행에서)
  let headerRow = -1;
  let idxNo = -1;
  let idxService = -1;
  let idxCompany = -1;
  let idxCeo = -1;

  for (let r = 0; r <= Math.min(range.e.r, 14); r++) {
    const rowValues = [];
    for (let c = 0; c <= range.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      rowValues.push(cell && cell.v != null ? String(cell.v).trim() : "");
    }

    const lowered = rowValues.map((v) => v.toLowerCase());

    for (let c = 0; c < rowValues.length; c++) {
      const v = rowValues[c];
      const low = lowered[c];

      if (idxNo < 0 && (/no/i.test(v) || v.includes("순번"))) idxNo = c;
      if (idxService < 0 && (v.includes("서비스") || low.includes("service")))
        idxService = c;
      if (
        idxCompany < 0 &&
        (v.includes("법인") ||
          v.includes("상호") ||
          v.includes("회사") ||
          low.includes("company"))
      ) {
        idxCompany = c;
      }
      if (
        idxCeo < 0 &&
        (v.includes("대표") || low.includes("ceo") || v.includes("대표자"))
      ) {
        idxCeo = c;
      }
    }

    if (idxNo >= 0 && idxService >= 0 && idxCompany >= 0) {
      headerRow = r;
      console.log("[KoFIU VASP] header row:", rowValues);
      break;
    }
  }

  if (headerRow === -1) {
    console.warn("[KoFIU VASP] 헤더 행을 찾지 못했습니다. fallback 사용 예정.");
    throw new Error("VASP 엑셀 헤더를 찾지 못했습니다.");
  }

  // 2) 정상 리스트 파싱
  const normal = [];
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    const getCell = (colIdx) => {
      const cell = sheet[XLSX.utils.encode_cell({ r, c: colIdx })];
      return cell && cell.v != null ? String(cell.v).trim() : "";
    };

    const noRaw = getCell(idxNo);
    const service = getCell(idxService);
    const company = getCell(idxCompany);
    const ceo = idxCeo >= 0 ? getCell(idxCeo) : "";

    if (!service && !company) continue;

    const noNum = parseInt(noRaw, 10);
    if (Number.isNaN(noNum)) {
      // 번호가 아니면 아래는 메모/각주일 가능성 → break
      if (service.startsWith("※") || company.startsWith("※")) break;
      continue;
    }

    normal.push({
      no: noNum,
      service,
      company,
      ceo,
    });
  }

  // 3) 엑셀 전체 텍스트에서 미갱신 문구 찾기
  const fullJson = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: false,
  });

  let expiredNoteRaw = "";
  for (const row of fullJson) {
    for (const cell of row) {
      if (!cell) continue;
      const text = String(cell);
      if (text.includes("신고 유효기간 만료된 미갱신 사업자")) {
        expiredNoteRaw = text;
        break;
      }
    }
    if (expiredNoteRaw) break;
  }

  if (!expiredNoteRaw) {
    console.warn("[KoFIU VASP] 엑셀에서 미갱신 문구를 찾지 못했습니다. fallback 문구 사용.");
    expiredNoteRaw = VASP_EXPIRED_NOTE_FALLBACK;
  }

  const expiredList = expiredNoteRaw
    .replace("※ 신고 유효기간 만료된 미갱신 사업자 :", "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean)
    .map((raw, idx) => {
      const { service, company } = splitExpiredText(raw);
      return {
        no: 1001 + idx,
        service,
        company,
      };
    });

  const baseDate = extractVaspBaseDate(sheet);

  return {
    source: "kofiu_excel",
    updatedAt: baseDate || new Date().toISOString(),
    total: normal.length,
    normal,
    expired: expiredList,
    expiredNote: VASP_EXPIRED_NOTE_2,
  };
}

// ▶ 캐시
let cachedVasp = null;
let cachedVaspExpiresAt = 0;
const VASP_TTL_MS = 6 * 60 * 60 * 1000; // 6시간

async function getVaspData() {
  const now = Date.now();

  if (cachedVasp && now < cachedVaspExpiresAt) {
    return cachedVasp;
  }

  try {
    const buffer = await fetchLatestVaspExcelBuffer();
    const parsed = parseVaspExcel(buffer);

    cachedVasp = parsed;
    cachedVaspExpiresAt = now + VASP_TTL_MS;

    console.log(
      `[KoFIU VASP] 최신 엑셀 파싱 성공: ${parsed.total}개, updatedAt=${parsed.updatedAt}`
    );
    return parsed;
  } catch (err) {
    console.error("=== KoFIU VASP ERROR ===");
    console.error(err);

    const f = getFallbackVasp();
    cachedVasp = f;
    cachedVaspExpiresAt = now + VASP_TTL_MS;
    console.log("[KoFIU VASP] fallback 데이터 사용");
    return f;
  }
}
app.get("/kofiu/vasp/latest", async (req, res) => {
  try {
    res.json(await getVaspData());
  } catch (err) {
    res.status(500).json({ error: "VASP 조회 실패", message: err.message });
  }
});

/* =======================================================
   2) 금융거래 제한대상자 (PDF → 파싱 + diff)
   - 1순위: 환경변수 KOFIU_RESTRICTED_PDF_URL (원격 자동)
   - 2순위: ./data/restricted-persons.pdf (수동 파일)
======================================================= */

const PDF_PATH = path.join(__dirname, "data", "restricted-persons.pdf");
const KOFIU_RESTRICTED_PDF_URL = process.env.KOFIU_RESTRICTED_PDF_URL || "";

// 캐시
let cachedRestrictData = null; // [{ id, name, birth, country, text }]
let cachedRestrictMeta = null; // { updatedAt, total }
let previousRestrictData = null; // 직전 버전 data 배열
let cachedRestrictFetchedAt = 0;
const RESTRICT_TTL_MS = 6 * 60 * 60 * 1000; // 6시간

// 월 영문 → 숫자
const MONTH_MAP = {
  Jan: "01",
  Feb: "02",
  Mar: "03",
  Apr: "04",
  May: "05",
  Jun: "06",
  Jul: "07",
  Aug: "08",
  Sep: "09",
  Sept: "09",
  Oct: "10",
  Nov: "11",
  Dec: "12",
};

// 국가 영어 → 한국어 단순 매핑
const COUNTRY_MAP = {
  // 한국
  korea: "한국",
  "south korea": "한국",
  "republic of korea": "한국",

  // 중국 / 일본 / 러시아
  china: "중국",
  "people's republic of china": "중국",
  japan: "일본",
  russia: "러시아",
  "russian federation": "러시아",

  // 동남아
  philippines: "필리핀",
  vietnam: "베트남",
  cambodia: "캄보디아",
  laos: "라오스",
  myanmar: "미얀마",
  thailand: "태국",
  malaysia: "말레이시아",
  singapore: "싱가포르",
  indonesia: "인도네시아",

  // 서남아
  india: "인도",
  pakistan: "파키스탄",
  afghanistan: "아프가니스탄",

  // 중앙아시아
  kazakhstan: "카자흐스탄",
  kyrgyzstan: "키르기스스탄",
  uzbekistan: "우즈베키스탄",
  tajikistan: "타지키스탄",
};

function capitalizeWords(str) {
  return str
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase())
    .join(" ");
}

// DOB 정규화
function normalizeDob(raw) {
  if (!raw) return "";

  const trimmed = raw.trim();

  // 예: "21 Jan 1963"
  const m = trimmed.match(/^(\d{1,2})\s+([A-Za-z]{3,})\.?,?\s+(\d{4})$/);
  if (m) {
    const day = m[1].padStart(2, "0");
    const monKey = m[2].slice(0, 3);
    const year = m[3];
    const mm = MONTH_MAP[monKey] || null;
    if (mm) return `${year}-${mm}-${day}`;
    return trimmed;
  }

  if (/^\d{4}$/.test(trimmed)) return trimmed;

  return trimmed;
}

// 국적 문자열 정규화
function normalizeCountry(raw) {
  if (!raw) return "";

  let cleaned = String(raw)
    .replace(/\r/g, " ")
    .replace(/\n/g, " ")
    .trim();

  cleaned = cleaned.replace(/^(Nationality|nationality)\s*:\s*/g, "");
  cleaned = cleaned.replace(
    /\b(citizen|citizens|national|nationals|of|the)\b/gi,
    ""
  );
  cleaned = cleaned.replace(/\s+/g, " ").trim();

  if (!cleaned) return "";

  const lower = cleaned.toLowerCase();

  if (
    /(unknown|stateless|various|multiple|unspecified|undetermined)/i.test(
      cleaned
    )
  ) {
    return "";
  }

  if (/[\/,&]/.test(cleaned) || /\band\b/i.test(cleaned)) {
    return "";
  }

  const detected = [];
  for (const key of Object.keys(COUNTRY_MAP)) {
    if (lower.includes(key)) {
      detected.push(COUNTRY_MAP[key]);
    }
  }

  if (detected.length > 1) return "";
  if (detected.length === 1) return detected[0];

  return capitalizeWords(cleaned);
}

// 개별 엔트리 파싱
function parseRestrictedEntry(entryText) {
  const lines = entryText
    .split("\n")
    .map((l) => l.trim())
    .filter((l) => l.length > 0);

  if (lines.length === 0) return null;

  let header = lines[0];

  header = header.replace(/^- \d+ -\s*/, "").trim();

  const m = header.match(/^(\d+)\.\s*(.+)$/);
  if (!m) return null;

  const num = parseInt(m[1], 10);
  let rest = m[2].trim();

  if (Number.isNaN(num) || num < 1) return null;

  let cutIdx = rest.indexOf("  (");
  if (cutIdx === -1) {
    const idx2 = rest.indexOf(" (");
    if (idx2 !== -1) cutIdx = idx2;
  }
  const bIdx = rest.indexOf(" [");
  if (bIdx !== -1 && (cutIdx === -1 || bIdx < cutIdx)) {
    cutIdx = bIdx;
  }
  const sIdx = rest.indexOf(" ;");
  if (sIdx !== -1 && (cutIdx === -1 || sIdx < cutIdx)) {
    cutIdx = sIdx;
  }

  let name = cutIdx !== -1 ? rest.slice(0, cutIdx).trim() : rest.trim();

  if (!name || /지정/.test(name) || /^[\d\.\s]+$/.test(name)) {
    return null;
  }

  let birth = "";
  let dobMatch =
    entryText.match(/DOB\s+(\d{1,2}\s+[A-Za-z]{3,}\.?,?\s+\d{4})/) ||
    entryText.match(/DOB[:\s]+(\d{4})/);

  if (dobMatch) {
    birth = normalizeDob(dobMatch[1]);
  }

  let rawCountry = "";
  const natMatch = entryText.match(/Nationality:\s*([A-Za-z ,\/&-]+)/);
  if (natMatch) {
    rawCountry = natMatch[1].split(/[;,]/)[0].trim();
  } else {
    const citMatch = entryText.match(
      /citizen\s+([A-Za-z ,\/&-]+?)(?:[.;,)]|$)/i
    );
    if (citMatch) {
      rawCountry = citMatch[1].trim();
    }
  }

  const country = normalizeCountry(rawCountry);

  return {
    name,
    birth,
    country,
    raw: entryText,
  };
}

// PDF 전체 파싱
async function parseRestrictedFromPdfBuffer(buffer) {
  const pdf = await pdfParse(buffer);
  const fullText = pdf.text.replace(/\r/g, "");

  let startIdx = fullText.indexOf("- 1 -<별첨>");
  if (startIdx === -1) {
    startIdx = fullText.indexOf("<별첨>");
  }

  const body = startIdx !== -1 ? fullText.slice(startIdx) : fullText;

  const entryRegex = /(?:- \d+ -)?\s*(\d+)\.\s/g;
  const indices = [];
  let m;

  while ((m = entryRegex.exec(body)) !== null) {
    const num = parseInt(m[1], 10);
    if (!Number.isNaN(num) && num >= 1) {
      indices.push({ idx: m.index, num });
    }
  }

  const entries = [];
  for (let i = 0; i < indices.length; i++) {
    const start = indices[i].idx;
    const end = i + 1 < indices.length ? indices[i + 1].idx : body.length;
    const chunk = body.slice(start, end).trim();
    entries.push(chunk);
  }

  const results = [];
  let runningId = 1;

  for (const chunk of entries) {
    const parsed = parseRestrictedEntry(chunk);
    if (!parsed) continue;

    results.push({
      id: runningId++,
      name: parsed.name,
      birth: parsed.birth || "",
      country: parsed.country || "",
      text: parsed.raw
        .split("\n")
        .map((l) => l.trim())
        .filter((l) => l)
        .join(" "),
    });
  }

  return results;
}

// 원격 또는 로컬 PDF 버퍼 얻기
async function fetchRestrictedPdfBuffer() {
  // 1) 환경변수가 있으면 원격 우선
  if (KOFIU_RESTRICTED_PDF_URL) {
    try {
      const res = await axios.get(KOFIU_RESTRICTED_PDF_URL, {
        responseType: "arraybuffer",
        headers: {
          "User-Agent": "Mozilla/5.0",
          Accept: "application/pdf,*/*",
          Referer: "https://www.kofiu.go.kr/",
        },
      });
      console.log("[KOFIU Restricted] 원격 PDF 다운로드 성공");
      return {
        buffer: Buffer.from(res.data),
        updatedAt: res.headers["last-modified"]
          ? new Date(res.headers["last-modified"]).toISOString()
          : new Date().toISOString(),
        source: "remote",
      };
    } catch (e) {
      console.warn(
        "[KOFIU Restricted] 원격 PDF 다운로드 실패, 로컬 파일 시도:",
        e.message || e
      );
    }
  }

  // 2) 로컬 파일
  try {
    const stat = fs.statSync(PDF_PATH);
    const buf = fs.readFileSync(PDF_PATH);
    console.log("[KOFIU Restricted] 로컬 PDF 사용:", PDF_PATH);
    return {
      buffer: buf,
      updatedAt: new Date(stat.mtimeMs).toISOString(),
      source: "local",
    };
  } catch (e) {
    throw new Error(
      "원격/로컬 PDF 모두 읽을 수 없습니다. data 폴더에 PDF 파일이 있는지 확인하세요."
    );
  }
}

// 최신 제한대상자 조회 (TTL 기반)
async function getRestricted() {
  const now = Date.now();

  if (
    cachedRestrictData &&
    cachedRestrictMeta &&
    now - cachedRestrictFetchedAt < RESTRICT_TTL_MS
  ) {
    return {
      updatedAt: cachedRestrictMeta.updatedAt,
      total: cachedRestrictMeta.total,
      data: cachedRestrictData,
    };
  }

  if (cachedRestrictData) {
    previousRestrictData = cachedRestrictData;
  }

  const { buffer, updatedAt, source } = await fetchRestrictedPdfBuffer();

  const persons = await parseRestrictedFromPdfBuffer(buffer);

  cachedRestrictData = persons;
  cachedRestrictMeta = {
    updatedAt: updatedAt || new Date().toISOString(),
    total: persons.length,
    source,
  };
  cachedRestrictFetchedAt = now;

  return {
    updatedAt: cachedRestrictMeta.updatedAt,
    total: cachedRestrictMeta.total,
    data: cachedRestrictData,
  };
}

// key: name + birth
function makeRestrictedKey(p) {
  const name = (p.name || "").trim().toLowerCase();
  const birth = (p.birth || "").trim();
  return `${name}||${birth}`;
}

// diff 계산
function computeRestrictedDiff(currentList, previousList) {
  const prevMap = new Map();
  const currMap = new Map();

  if (Array.isArray(previousList)) {
    previousList.forEach((p) => {
      prevMap.set(makeRestrictedKey(p), p);
    });
  }

  if (Array.isArray(currentList)) {
    currentList.forEach((p) => {
      currMap.set(makeRestrictedKey(p), p);
    });
  }

  const added = [];
  const removed = [];

  for (const [key, cur] of currMap.entries()) {
    if (!prevMap.has(key)) {
      added.push(cur);
    }
  }

  for (const [key, prev] of prevMap.entries()) {
    if (!currMap.has(key)) {
      removed.push(prev);
    }
  }

  return { added, removed };
}

// 최신 리스트
app.get("/kofiu/restricted/latest", async (req, res) => {
  try {
    const result = await getRestricted();
    res.json(result);
  } catch (err) {
    console.error(err);
    res.status(500).json({
      error: "금융거래등제한대상자 리스트 조회에 실패했습니다.",
      message: err.message || String(err),
    });
  }
});

// 변경(diff) 리스트
app.get("/kofiu/restricted/diff", async (req, res) => {
  try {
    const latest = await getRestricted();
    const currentList = latest.data || [];
    const previousList = previousRestrictData || [];

    if (!previousList || previousList.length === 0) {
      return res.json({
        updatedAt: latest.updatedAt,
        currentTotal: currentList.length,
        previousTotal: 0,
        addedCount: 0,
        removedCount: 0,
        added: [],
        removed: [],
        note: "이전 스냅샷이 없어 최초 상태입니다. 이후 PDF가 교체되면 diff가 계산됩니다.",
      });
    }

    const { added, removed } = computeRestrictedDiff(
      currentList,
      previousList
    );

    res.json({
      updatedAt: latest.updatedAt,
      currentTotal: currentList.length,
      previousTotal: previousList.length,
      addedCount: added.length,
      removedCount: removed.length,
      added,
      removed,
    });
  } catch (err) {
    console.error("Restricted diff error:", err);
    res.status(500).json({
      error: "제한대상자 증감(diff) 조회 실패",
      message: err.message || String(err),
    });
  }
});

/* =======================================================
   3) OFAC SDN (+ history)
======================================================= */
const OFAC_SDN_URL = "https://www.treasury.gov/ofac/downloads/sdn.xml";

const ofacXmlParser = new xml2js.Parser({
  explicitArray: false,
  mergeAttrs: true,
  trim: true,
});

let cachedOfacSdn = null;
let cachedOfacSdnMeta = null;
let cachedOfacSdnFetchedAt = 0;
let previousOfacSdn = null;

const OFAC_SDN_TTL = 24 * 60 * 60 * 1000;

const OFAC_MONTH_MAP = {
  Jan: "01",
  Feb: "02",
  Mar: "03",
  Apr: "04",
  May: "05",
  Jun: "06",
  Jul: "07",
  Aug: "08",
  Sep: "09",
  Sept: "09",
  Oct: "10",
  Nov: "11",
  Dec: "12",
};

function normalizeOfacDob(raw) {
  if (!raw) return "";
  const t = String(raw).trim();

  let m = t.match(/^(\d{4})[-\/\.](\d{1,2})[-\/\.](\d{1,2})$/);
  if (m) {
    const y = m[1];
    const mm = m[2].padStart(2, "0");
    const dd = m[3].padStart(2, "0");
    return `${y}-${mm}-${dd}`;
  }

  m = t.match(/^(\d{1,2})\s+([A-Za-z]{3,})\.?,?\s+(\d{4})$/);
  if (m) {
    const dd = m[1].padStart(2, "0");
    const monKey = m[2].slice(0, 3);
    const y = m[3];
    const mm = OFAC_MONTH_MAP[monKey] || null;
    if (mm) {
      return `${y}-${mm}-${dd}`;
    }
    return t;
  }

  m = t.match(/^([A-Za-z]{3,})\.?,?\s+(\d{4})$/);
  if (m) {
    const monKey = m[1].slice(0, 3);
    const y = m[2];
    const mm = OFAC_MONTH_MAP[monKey] || null;
    if (mm) {
      return `${y}-${mm}`;
    }
    return t;
  }

  if (/^\d{4}$/.test(t)) {
    return t;
  }

  return t;
}

function collectText(v) {
  if (!v) return "";
  if (typeof v === "string" || typeof v === "number") {
    return String(v);
  }
  if (Array.isArray(v)) {
    return v.map(collectText).join(" ");
  }
  if (typeof v === "object") {
    return Object.values(v)
      .map(collectText)
      .join(" ");
  }
  return "";
}

/* ------------------------------------------
   한국(남한) 판정: 국적(nationality) + 주소(address)
------------------------------------------ */
const OFAC_SK_INCLUDE = [
  "south korea",
  "republic of korea",
  "korea, south",
  "south korean",
];

const OFAC_SK_EXCLUDE = [
  "north korea",
  "korea, north",
  "democratic people's republic of korea",
  "dprk",
];

function isOfacSouthKorea(entry) {
  // 1) 국적(nationality) 텍스트
  const natSource =
    entry.nationalityList && entry.nationalityList.nationality
      ? entry.nationalityList.nationality
      : entry.nationalityList;

  const natText = collectText(natSource).toLowerCase();

  // 2) 주소(address) 텍스트
  const addrSource =
    entry.addressList && entry.addressList.address
      ? entry.addressList.address
      : entry.addressList;

  const addrText = collectText(addrSource).toLowerCase();

  // 3) 북한 관련 표현이 국적/주소 어디든 하나라도 있으면 무조건 제외
  for (const bad of OFAC_SK_EXCLUDE) {
    if (
      (natText && natText.includes(bad)) ||
      (addrText && addrText.includes(bad))
    ) {
      return false;
    }
  }

  // 4) 국적에 남한 표현이 있으면 무조건 한국(true)
  if (natText) {
    for (const good of OFAC_SK_INCLUDE) {
      if (natText.includes(good)) {
        return true;
      }
    }
  }

  // 5) 국적으로는 애매하지만, 주소에 남한이 명시돼 있으면 한국(true)
  if (addrText) {
    for (const good of OFAC_SK_INCLUDE) {
      if (addrText.includes(good)) {
        return true;
      }
    }
  }

  // 6) 그 외엔 전부 한국 아님(false)
  return false;
}

async function parseOfacSdnXml(xml) {
  const json = await ofacXmlParser.parseStringPromise(xml);
  const root = json && json.sdnList;
  if (!root || !root.sdnEntry) {
    throw new Error("OFAC SDN XML 구조를 인식하지 못했습니다.");
  }

  let entries = root.sdnEntry;
  if (!Array.isArray(entries)) {
    entries = [entries];
  }

  const result = [];

  entries.forEach((entry, idx) => {
    const uid = String(entry.uid || entry.uidNumber || idx + 1);

    const sdnType = entry.sdnType || "";
    let name = "";

    if (sdnType === "Individual") {
      const parts = [];
      if (entry.firstName) parts.push(entry.firstName);
      if (entry.middleName) parts.push(entry.middleName);
      if (entry.lastName) parts.push(entry.lastName);
      name = parts.join(" ").trim();
    } else {
      name = (entry.lastName || entry.firstName || "").trim();
    }

    if (!name) {
      return;
    }

    let birth = "";
    const dobList =
      entry.dateOfBirthList && entry.dateOfBirthList.dateOfBirthItem;
    if (dobList) {
      if (Array.isArray(dobList)) {
        const d = dobList[0].dateOfBirth || dobList[0];
        birth = normalizeOfacDob(collectText(d));
      } else {
        const d = dobList.dateOfBirth || dobList;
        birth = normalizeOfacDob(collectText(d));
      }
    }

    let country = "";
    const natList =
      entry.nationalityList && entry.nationalityList.nationality;
    if (natList) {
      if (Array.isArray(natList)) {
        country = collectText(natList[0]).trim();
      } else {
        country = collectText(natList).trim();
      }
    } else if (entry.addressList && entry.addressList.address) {
      const addr = entry.addressList.address;
      if (Array.isArray(addr)) {
        country = collectText(addr[0]).trim();
      } else {
        country = collectText(addr).trim();
      }
    }

    const isKorea = isOfacSouthKorea(entry);

    // 🔹 한국 여부와 상관없이 remark / fullText 같이 보관
    const remark = collectText(entry.remarks);
    const fullText = collectText(entry);

    result.push({
      uid,
      id: uid,
      type: sdnType,
      name,
      birth,
      country,
      isKorea,
      remark,
      fullText,
    });
  });

  return result;
}

// OFAC diff 계산 (uid 기반)
function computeOfacSdnDiff(currentList, previousList) {
  const prevMap = new Map();
  const currMap = new Map();

  if (Array.isArray(previousList)) {
    previousList.forEach((e) => {
      prevMap.set(String(e.uid), e);
    });
  }

  if (Array.isArray(currentList)) {
    currentList.forEach((e) => {
      currMap.set(String(e.uid), e);
    });
  }

  const added = [];
  const removed = [];

  for (const [uid, cur] of currMap.entries()) {
    if (!prevMap.has(uid)) {
      added.push(cur);
    }
  }

  for (const [uid, prev] of prevMap.entries()) {
    if (!currMap.has(uid)) {
      removed.push(prev);
    }
  }

  return { added, removed };
}

async function getOfacSdnLatest() {
  const now = Date.now();

  if (
    cachedOfacSdn &&
    cachedOfacSdnMeta &&
    now - cachedOfacSdnFetchedAt < OFAC_SDN_TTL
  ) {
    return {
      updatedAt: cachedOfacSdnMeta.updatedAt,
      total: cachedOfacSdnMeta.total,
      data: cachedOfacSdn,
    };
  }

  // TTL 지났으면 이전 버전을 previous로 보관
  if (cachedOfacSdn) {
    previousOfacSdn = cachedOfacSdn;
  }

  const res = await axios.get(OFAC_SDN_URL, {
    responseType: "text",
    headers: {
      "User-Agent": "AML-Monitor-Server/1.0",
      Accept: "application/xml,text/xml,*/*;q=0.9",
    },
    maxContentLength: 50 * 1024 * 1024,
    maxBodyLength: 50 * 1024 * 1024,
  });

  const xml = res.data;
  console.log("[OFAC] xml length:", xml.length);

  const parsed = await parseOfacSdnXml(xml);
  console.log("[OFAC] parsed entries:", parsed.length);

  // 캐시 갱신
  cachedOfacSdn = parsed;
  cachedOfacSdnMeta = {
    updatedAt: new Date().toISOString(),
    total: parsed.length,
  };
  cachedOfacSdnFetchedAt = now;

  // === 히스토리 스냅샷 저장 ===
  const koreaList = parsed.filter((e) => e.isKorea);
  let addedCount = 0;
  let removedCount = 0;

  if (previousOfacSdn && previousOfacSdn.length > 0) {
    const { added, removed } = computeOfacSdnDiff(parsed, previousOfacSdn);
    addedCount = added.length;
    removedCount = removed.length;
  }

  appendHistorySnapshot(OFAC_HISTORY_PATH, {
    updatedAt: cachedOfacSdnMeta.updatedAt,
    total: parsed.length,
    totalKorea: koreaList.length,
    addedCount,
    removedCount,
  });

  return {
    updatedAt: cachedOfacSdnMeta.updatedAt,
    total: parsed.length,
    data: parsed,
  };
}

app.get("/ofac/sdn/latest", async (req, res) => {
  try {
    const latest = await getOfacSdnLatest();
    res.json(latest);
  } catch (err) {
    console.error("OFAC SDN latest error:", err);
    res.status(500).json({
      error: "OFAC SDN 리스트 조회 실패",
      stage: "ofac-latest",
      message: err.message || String(err),
    });
  }
});

app.get("/ofac/sdn/korea", async (req, res) => {
  try {
    const latest = await getOfacSdnLatest();
    const koreaList = latest.data.filter((e) => e.isKorea);

    res.json({
      updatedAt: latest.updatedAt,
      total: koreaList.length,
      data: koreaList,
    });
  } catch (err) {
    console.error("OFAC SDN korea error:", err);
    res.status(500).json({
      error: "OFAC SDN 한국 관련 리스트 조회 실패",
      message: err.message || String(err),
    });
  }
});

app.get("/ofac/sdn/diff", async (req, res) => {
  try {
    const latest = await getOfacSdnLatest();
    const currentList = latest.data || [];
    const previousList = previousOfacSdn || [];

    if (!previousList || previousList.length === 0) {
      return res.json({
        updatedAt: latest.updatedAt,
        currentTotal: currentList.length,
        previousTotal: 0,
        addedCount: 0,
        removedCount: 0,
        added: [],
        removed: [],
        note: "이전 스냅샷이 없어 최초 조회 상태입니다.",
      });
    }

    const { added, removed } = computeOfacSdnDiff(currentList, previousList);

    res.json({
      updatedAt: latest.updatedAt,
      currentTotal: currentList.length,
      previousTotal: previousList.length,
      addedCount: added.length,
      removedCount: removed.length,
      added,
      removed,
    });
  } catch (err) {
    console.error("OFAC SDN diff error:", err);
    res.status(500).json({
      error: "OFAC SDN 증감(diff) 조회 실패",
      message: err.message || String(err),
    });
  }
});

app.get("/ofac/sdn/summary", async (req, res) => {
  try {
    const latest = await getOfacSdnLatest();
    const koreaList = latest.data.filter((e) => e.isKorea);

    res.json({
      updatedAt: latest.updatedAt,
      totalAll: latest.total,
      totalKorea: koreaList.length,
    });
  } catch (err) {
    console.error("OFAC SDN summary error:", err);
    res.status(500).json({
      error: "OFAC SDN summary 조회 실패",
      message: err.message || String(err),
    });
  }
});

// 🔹 NEW: OFAC history 라우터
app.get("/ofac/history", (req, res) => {
  try {
    const snapshots = loadHistory(OFAC_HISTORY_PATH);
    res.json({ snapshots });
  } catch (err) {
    console.error("OFAC history error:", err);
    res.status(500).json({
      error: "OFAC history 조회 실패",
      message: err.message || String(err),
    });
  }
});
// OFAC 원격 사이트 헬스 체크
app.get("/health/ofac", async (req, res) => {
  const startedAt = Date.now();
  try {
    const resp = await axios.get(OFAC_SDN_URL, {
      method: "GET",          // 일부 서버는 HEAD 싫어해서 GET으로 둠
      timeout: 7000,          // 7초 제한
      responseType: "text",
      maxContentLength: 512 * 1024, // 512KB까지만 확인
    });

    const elapsed = Date.now() - startedAt;

    res.json({
      status: "ok",
      stage: "ofac-upstream",
      upstreamUrl: OFAC_SDN_URL,
      upstreamStatus: resp.status,
      elapsedMs: elapsed,
      note: "OFAC 원격 사이트까지는 정상 연결됩니다.",
    });
  } catch (err) {
    const elapsed = Date.now() - startedAt;
    console.error("[health/ofac] error:", err);

    res.status(500).json({
      status: "fail",
      stage: "ofac-upstream",
      upstreamUrl: OFAC_SDN_URL,
      elapsedMs: elapsed,
      message: err.message || String(err),
    });
  }
});

/* =======================================================
   4) UN 제재 리스트 (+ history)
======================================================= */

const UN_XML_URL =
  "https://scsanctions.un.org/resources/xml/en/consolidated.xml";

const unXmlParser = new xml2js.Parser({
  explicitArray: false,
  mergeAttrs: true,
  trim: true,
});

let UN_CACHE = null;
let UN_META = null;
let UN_FETCHED_AT = 0;
let UN_PREVIOUS = null;
const UN_TTL = 24 * 60 * 60 * 1000; // 24시간 캐시

/* -------------------------------------------------------
   한국 판정 로직
------------------------------------------------------- */

const SK_INCLUDE = [
  "south korea",
  "republic of korea",
  "south korean",
  "korea, south",
];

const SK_EXCLUDE = [
  "north korea",
  "dprk",
  "democratic people's republic of korea",
  "korea", // 단독 금지
  "korean", // 단독 금지
  "pyongyang",
  "dpr korea",
];

function normalizeLower(s) {
  return (s || "").toLowerCase();
}

function isSouthKorea(entry) {
  const txt = normalizeLower(JSON.stringify(entry));

  for (const bad of SK_EXCLUDE) {
    if (txt.includes(bad)) return false;
  }
  for (const good of SK_INCLUDE) {
    if (txt.includes(good)) return true;
  }

  return false;
}

/* -------------------------------------------------------
   텍스트 추출 보조 함수
------------------------------------------------------- */
function toText(v) {
  if (!v) return "";
  if (typeof v === "string") return v.trim();
  if (Array.isArray(v)) return v.map(toText).join(" ");
  if (typeof v === "object") return Object.values(v).map(toText).join(" ");
  return "";
}

/* -------------------------------------------------------
   UN 제재 리스트 파서
------------------------------------------------------- */
async function parseUN(xml) {
  const json = await unXmlParser.parseStringPromise(xml);

  const root = json.CONSOLIDATED_LIST;
  if (!root) throw new Error("UN XML: CONSOLIDATED_LIST 노드를 찾을 수 없음");

  const individualsRaw = root.INDIVIDUALS?.INDIVIDUAL || [];
  const entitiesRaw = root.ENTITIES?.ENTITY || [];

  const individuals = Array.isArray(individualsRaw)
    ? individualsRaw
    : [individualsRaw];

  const entities = Array.isArray(entitiesRaw)
    ? entitiesRaw
    : [entitiesRaw];

  const combined = [...individuals, ...entities];

  const results = [];

  for (const n of combined) {
    if (!n) continue;

    const uid = toText(n.DATAID);
    if (!uid) continue;

    const name =
      [
        toText(n.FIRST_NAME),
        toText(n.SECOND_NAME),
        toText(n.THIRD_NAME),
        toText(n.FOURTH_NAME),
      ]
        .filter(Boolean)
        .join(" ") ||
      toText(n.NAME) ||
      toText(n.NAME_ORIGINAL_SCRIPT);

    const birth =
      toText(n.INDIVIDUAL_DATE_OF_BIRTH) ||
      toText(n.YEAR_OF_BIRTH) ||
      toText(n.ENTITY_DATE_OF_BIRTH);

    const natRaw =
      toText(n.INDIVIDUAL_NATIONALITY) ||
      toText(n.NATIONALITY) ||
      toText(n.NATIONALITIES) ||
      "";

    const country = natRaw.split(/[,\n;]/)[0].trim();

    const isKorea = isSouthKorea(n);

    // 🔹 한국 관련일 때 모달에 보여줄 원문/설명
    const remark =
      toText(n.COMMENTS1) ||
      toText(n.COMMENTS2) ||
      toText(n.COMMENTS) ||
      toText(n.COMMENT);

    const fullText = toText(n);

    results.push({
      uid,
      id: uid,
      type: individuals.includes(n) ? "Individual" : "Entity",
      name,
      birth,
      country,
      isKorea,
      remark,
      fullText,
    });
  }

  // DATAID 기준 중복 제거
  const seen = new Set();
  const unique = [];

  for (const e of results) {
    if (!seen.has(e.uid)) {
      seen.add(e.uid);
      unique.push(e);
    }
  }

  return unique;
}

// UN diff (uid 기반)
function computeUNDiff(currentList, previousList) {
  const prevMap = new Map();
  const currMap = new Map();

  if (Array.isArray(previousList)) {
    previousList.forEach((e) => {
      prevMap.set(String(e.uid), e);
    });
  }

  if (Array.isArray(currentList)) {
    currentList.forEach((e) => {
      currMap.set(String(e.uid), e);
    });
  }

  const added = [];
  const removed = [];

  for (const [uid, cur] of currMap.entries()) {
    if (!prevMap.has(uid)) {
      added.push(cur);
    }
  }

  for (const [uid, prev] of prevMap.entries()) {
    if (!currMap.has(uid)) {
      removed.push(prev);
    }
  }

  return { added, removed };
}

/* -------------------------------------------------------
   UN 최신 정보 가져오기 (+ history)
------------------------------------------------------- */
async function getUNLatest() {
  const now = Date.now();

  if (UN_CACHE && UN_META && now - UN_FETCHED_AT < UN_TTL) {
    return {
      updatedAt: UN_META.updatedAt,
      total: UN_META.total,
      data: UN_CACHE,
    };
  }

  // TTL 만료 → 이전 버전 보관
  if (UN_CACHE) {
    UN_PREVIOUS = UN_CACHE;
  }

  const res = await axios.get(UN_XML_URL, {
    responseType: "text",
    headers: {
      "User-Agent": "AML-Monitor-Server/1.0",
      Accept: "application/xml,text/xml,*/*;q=0.9",
    },
    maxContentLength: 50 * 1024 * 1024,
    maxBodyLength: 50 * 1024 * 1024,
  });

  console.log("[UN] xml length:", res.data.length);
  const parsed = await parseUN(res.data);

  UN_CACHE = parsed;
  UN_META = {
    updatedAt: new Date().toISOString(),
    total: parsed.length,
  };
  UN_FETCHED_AT = now;

  // === 히스토리 스냅샷 저장 ===
  const koreaList = parsed.filter((e) => e.isKorea);
  let addedCount = 0;
  let removedCount = 0;

  if (UN_PREVIOUS && UN_PREVIOUS.length > 0) {
    const { added, removed } = computeUNDiff(parsed, UN_PREVIOUS);
    addedCount = added.length;
    removedCount = removed.length;
  }

  appendHistorySnapshot(UN_HISTORY_PATH, {
    updatedAt: UN_META.updatedAt,
    total: UN_META.total,
    totalKorea: koreaList.length,
    addedCount,
    removedCount,
  });

  return {
    updatedAt: UN_META.updatedAt,
    total: UN_META.total,
    data: UN_CACHE,
  };
}
// UN 원격 사이트 헬스 체크
app.get("/health/un", async (req, res) => {
  const startedAt = Date.now();
  try {
    const resp = await axios.get(UN_XML_URL, {
      method: "GET",
      timeout: 7000,
      responseType: "text",
      maxContentLength: 512 * 1024,
    });

    const elapsed = Date.now() - startedAt;

    res.json({
      status: "ok",
      stage: "un-upstream",
      upstreamUrl: UN_XML_URL,
      upstreamStatus: resp.status,
      elapsedMs: elapsed,
      note: "UN 제재 리스트 XML 원격 사이트까지는 정상 연결됩니다.",
    });
  } catch (err) {
    const elapsed = Date.now() - startedAt;
    console.error("[health/un] error:", err);

    res.status(500).json({
      status: "fail",
      stage: "un-upstream",
      upstreamUrl: UN_XML_URL,
      elapsedMs: elapsed,
      message: err.message || String(err),
    });
  }
});

/* -------------------------------------------------------
   UN 라우터
------------------------------------------------------- */
app.get("/un/latest", async (req, res) => {
  try {
    const r = await getUNLatest();
    res.json(r);
  } catch (err) {
    console.error("UN latest error:", err);
    res.status(500).json({
      error: "UN latest fail",
      stage: "un-latest",
      message: err.message || String(err),
    });
  }
});

app.get("/un/korea", async (req, res) => {
  try {
    const r = await getUNLatest();
    const korea = r.data.filter((e) => e.isKorea);

    res.json({
      updatedAt: r.updatedAt,
      total: korea.length,
      data: korea,
    });
  } catch (err) {
    res.status(500).json({ error: "UN korea fail", message: err.message });
  }
});

app.get("/un/summary", async (req, res) => {
  try {
    const r = await getUNLatest();
    const korea = r.data.filter((e) => e.isKorea);

    res.json({
      updatedAt: r.updatedAt,
      totalAll: r.total,
      totalKorea: korea.length,
    });
  } catch (err) {
    res.status(500).json({ error: "UN summary fail", message: err.message });
  }
});

// 🔹 NEW: UN history 라우터
app.get("/un/history", (req, res) => {
  try {
    const snapshots = loadHistory(UN_HISTORY_PATH);
    res.json({ snapshots });
  } catch (err) {
    console.error("UN history error:", err);
    res.status(500).json({
      error: "UN history 조회 실패",
      message: err.message || String(err),
    });
  }
});

/* =======================================================
   5) 헬스 체크 + 서버 시작
======================================================= */
// server.js 맨 아래쪽 라우터들 끝나기 전에 추가

app.get("/health", (req, res) => {
  res.json({
    status: "ok",
    service: "aml-monitor-api",
    version: "v1",
    now: new Date().toISOString(),
    note: "Node 서버는 정상입니다.",
  });
});
app.get("/", (req, res) => {
  res.json({
    status: "ok",
    service: "AML Monitor API v14",
  });
});

app.listen(PORT, () => {
  console.log(`✅ AML Monitor API v14 running on port ${PORT}`);
});
