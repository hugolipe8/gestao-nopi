const fetch = require("node-fetch");
const XLSX  = require("xlsx");

const EXCEL_URL =
  "https://www.dropbox.com/scl/fi/y4i9m6v4q8snd2m3qljoh/Motherboard-2026.xlsx" +
  "?rlkey=4px2hpxbg8p6fot2l65bkdamg&st=4h2vu72e&dl=1";

const HEADERS = {
  "Access-Control-Allow-Origin":  "*",
  "Access-Control-Allow-Methods": "GET, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
  "Cache-Control": "no-store",
  "Content-Type":  "application/json",
};

function val(sheet, row, col) {
  const addr = XLSX.utils.encode_cell({ r: row - 1, c: col });
  const cell = sheet[addr];
  if (!cell || cell.v === undefined || cell.v === null) return 0;
  const n = Number(cell.v);
  return isNaN(n) ? 0 : n;
}

exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") {
    return { statusCode: 204, headers: HEADERS, body: "" };
  }
  try {
    const resp = await fetch(EXCEL_URL);
    if (!resp.ok) throw new Error(`HTTP ${resp.status} ao descarregar Excel`);
    const buffer = await resp.buffer();
    const wb = XLSX.read(buffer, { type: "buffer" });
    const sh = wb.Sheets["RE"];
    if (!sh) throw new Error('Folha "RE" não encontrada no Excel');

    const mes = new Date().getMonth() + 1;
    const FAT = 2, ANG = 4, CON = 6;
    const mFAT = 1, mANG = 3, mCON = 5;

    const result = {
      mes,
      global: {
        mes_fat: val(sh, 7 + mes, FAT),
        mes_ang: val(sh, 7 + mes, ANG),
        mes_con: val(sh, 7 + mes, CON),
        ano_fat: val(sh, 20, FAT),
        ano_ang: val(sh, 20, ANG),
        ano_con: val(sh, 20, CON),
      },
      brg: {
        mes_fat:      val(sh, 27 + mes, FAT),
        mes_ang:      val(sh, 27 + mes, ANG),
        mes_con:      val(sh, 27 + mes, CON),
        ano_fat:      val(sh, 27, FAT),
        ano_ang:      val(sh, 27, ANG),
        ano_con:      val(sh, 27, CON),
        meta_fat:     Math.round(Math.abs(val(sh, 28, mFAT))),
        meta_ang:     Math.round(Math.abs(val(sh, 28, mANG))),
        meta_con:     Math.round(Math.abs(val(sh, 28, mCON))),
        meta_ano_fat: Math.round(Math.abs(val(sh, 27, mFAT))),
        meta_ano_ang: Math.round(Math.abs(val(sh, 27, mANG))),
        meta_ano_con: Math.round(Math.abs(val(sh, 27, mCON))),
      },
      bcl: {
        mes_fat:      val(sh, 40 + mes, FAT),
        mes_ang:      val(sh, 40 + mes, ANG),
        mes_con:      val(sh, 40 + mes, CON),
        ano_fat:      val(sh, 40, FAT),
        ano_ang:      val(sh, 40, ANG),
        ano_con:      val(sh, 40, CON),
        meta_fat:     Math.round(Math.abs(val(sh, 41, mFAT))),
        meta_ang:     Math.round(Math.abs(val(sh, 41, mANG))),
        meta_con:     Math.round(Math.abs(val(sh, 41, mCON))),
        meta_ano_fat: Math.round(Math.abs(val(sh, 40, mFAT))),
        meta_ano_ang: Math.round(Math.abs(val(sh, 40, mANG))),
        meta_ano_con: Math.round(Math.abs(val(sh, 40, mCON))),
      },
      bgc: {
        mes_fat:      val(sh, 53 + mes, FAT),
        mes_ang:      val(sh, 53 + mes, ANG),
        mes_con:      val(sh, 53 + mes, CON),
        ano_fat:      val(sh, 53, FAT),
        ano_ang:      val(sh, 53, ANG),
        ano_con:      val(sh, 53, CON),
        meta_fat:     Math.round(Math.abs(val(sh, 54, mFAT))),
        meta_ang:     Math.round(Math.abs(val(sh, 54, mANG))),
        meta_con:     Math.round(Math.abs(val(sh, 54, mCON))),
        meta_ano_fat: Math.round(Math.abs(val(sh, 53, mFAT))),
        meta_ano_ang: Math.round(Math.abs(val(sh, 53, mANG))),
        meta_ano_con: Math.round(Math.abs(val(sh, 53, mCON))),
      },
    };

    return {
      statusCode: 200,
      headers: HEADERS,
      body: JSON.stringify(result, null, 2),
    };
  } catch (err) {
    return {
      statusCode: 500,
      headers: HEADERS,
      body: JSON.stringify({ error: err.message }),
    };
  }
};
