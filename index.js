// aml-monitor-api/index.js
//-----------------------------------------------------------
// AML Monitor - OFAC / UN 샘플 API 서버 (v1)
//-----------------------------------------------------------

const express = require("express");
const cors = require("cors");

const app = express();
const PORT = 3001; // server.js(3000)와 충돌 방지

app.use(cors());
app.use(express.json());

// ----------------------------------------------------------
// 1) OFAC 최신 스냅샷
// ----------------------------------------------------------
app.get("/ofac/latest", (req, res) => {
  const data = {
    lastUpdated: "2025-11-30 09:00 기준",
    prevSnapshotLabel: "2025-10-31 09:00",
    curSnapshotLabel: "2025-11-30 09:00",
    prevTotalCount: 12500,
    curTotalCount: 12520,
    prevKrCount: 37,
    curKrCount: 39,
    krCurrent: [
      {
        id: "kr-cur-001",
        name: "홍길동",
        birth: "1980-05-12",
        nationality: "대한민국",
        program: "DPRK-Related Sanctions",
      },
      {
        id: "kr-cur-002",
        name: "ABC Trading Co., Ltd.",
        nationality: "대한민국",
        program: "Non-Proliferation Sanctions",
      },
      {
        id: "kr-cur-003",
        name: "김AML",
        birth: "1975-09-01",
        nationality: "대한민국",
        program: "DPRK-Related Sanctions",
      },
      {
        id: "kr-cur-004",
        name: "Korea Shipping Co.",
        nationality: "대한민국",
        program: "Maritime Sanctions",
      },
    ],
    krAdded: [
      {
        id: "kr-add-001",
        name: "홍길동",
        birth: "1980-05-12",
        nationality: "대한민국",
        program: "DPRK-Related Sanctions",
      },
      {
        id: "kr-add-002",
        name: "ABC Trading Co., Ltd.",
        nationality: "대한민국",
        program: "Non-Proliferation Sanctions",
      },
    ],
    krRemoved: [
      {
        id: "kr-rem-001",
        name: "김제재",
        birth: "1975-09-01",
        nationality: "대한민국",
        program: "DPRK-Related Sanctions",
      },
    ],
  };

  res.json(data);
});

// ----------------------------------------------------------
// 2) OFAC 히스토리
// ----------------------------------------------------------
app.get("/ofac/history", (req, res) => {
  const snapshots = [
    {
      id: "2025-11-30",
      label: "2025-11-30 09:00",
      takenAt: "2025-11-30T09:00:00Z",
      totalCount: 12520,
      krCount: 39,
      addedKrCount: 2,
      removedKrCount: 1,
    },
    {
      id: "2025-10-31",
      label: "2025-10-31 09:00",
      takenAt: "2025-10-31T09:00:00Z",
      totalCount: 12500,
      krCount: 37,
      addedKrCount: 1,
      removedKrCount: 0,
    },
    {
      id: "2025-09-30",
      label: "2025-09-30 09:00",
      takenAt: "2025-09-30T09:00:00Z",
      totalCount: 12480,
      krCount: 38,
      addedKrCount: 3,
      removedKrCount: 1,
    },
  ];

  res.json({ snapshots });
});

// ----------------------------------------------------------
// 3) UN 최신 스냅샷
// ----------------------------------------------------------
app.get("/un/latest", (req, res) => {
  res.json({
    updated: "2025-11-30 09:00",
    totalCount: 990,
    krCount: 3,
    koreanList: [
      {
        id: "UN-KR-001",
        name: "김한국",
        birth: "1968-04-20",
        program: "UNSCR 1718",
      },
      {
        id: "UN-KR-002",
        name: "Lee Sample",
        program: "UNSCR 2231",
      },
      {
        id: "UN-KR-003",
        name: "Sample Co., Ltd.",
        program: "UNSCR 1718",
      },
    ],
  });
});

// ----------------------------------------------------------
// 서버 실행
// ----------------------------------------------------------
app.listen(PORT, () => {
  console.log(`AML Monitor sample API (OFAC/UN) running on port ${PORT}`);
});
