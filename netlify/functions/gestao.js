/**
 * Netlify Serverless Function — gestao-nopi
 * GET /.netlify/functions/gestao
 *
 * Lê a folha RE do Excel Motherboard-2026 e devolve KPIs
 * de faturação, angariação e contratação para Global + 3 lojas.
 */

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
        mes_fat: val(sh, 6 + mes, FAT),
        mes_ang: val(sh, 6 + mes, ANG),
        mes_con: val(sh, 6 + mes, CON),
        ano_fat: val(sh, 19, FAT),
        ano_ang: val(sh, 19, ANG),
        ano_con: val(sh, 19, CON),
      },

      brg: {
        mes_fat:      val(sh, 26 + mes, FAT),
        mes_ang:      val(sh, 26 + mes, ANG),
        mes_con:      val(sh, 26 + mes, CON),
        ano_fat:      val(sh, 26, FAT),
        ano_ang:      val(sh, 26, ANG),
        ano_con:      val(sh, 26, CON),
        meta_fat:     Math.abs(val(sh, 27, mFAT)),
        meta_ang:     Math.abs(val(sh, 27, mANG)),
        meta_con:     Math.abs(val(sh, 27, mCON)),
        meta_ano_fat: Math.abs(val(sh, 26, mFAT)),
        meta_ano_ang: Math.abs(val(sh, 26, mANG)),
        meta_ano_con: Math.abs(val(sh, 26, mCON)),
      },

      bcl: {
        mes_fat:      val(sh, 39 + mes, FAT),
        mes_ang:      val(sh, 39 + mes, ANG),
        mes_con:      val(sh, 39 + mes, CON),
        ano_fat:      val(sh, 39, FAT),
        ano_ang:      val(sh, 39, ANG),
        ano_con:      val(sh, 39, CON),
        meta_fat:     Math.abs(val(sh, 40, mFAT)),
        meta_ang:     Math.abs(val(sh, 40, mANG)),
        meta_con:     Math.abs(val(sh, 40, mCON)),
        meta_ano_fat: Math.abs(val(sh, 39, mFAT)),
        meta_ano_ang: Math.abs(val(sh, 39, mANG)),
        meta_ano_con: Math.abs(val(sh, 39, mCON)),
      },

      bgc: {
        mes_fat:      val(sh, 52 + mes, FAT),
        mes_ang:      val(sh, 52 + mes, ANG),
        mes_con:      val(sh, 52 + mes, CON),
        ano_fat:      val(sh, 52, FAT),
        ano_ang:      val(sh, 52, ANG),
        ano_con:      val(sh, 52, CON),
        meta_fat:     Math.abs(val(sh, 53, mFAT)),
        meta_ang:     Math.abs(val(sh, 53, mANG)),
        meta_con:     Math.abs(val(sh, 53, mCON)),
        meta_ano_fat: Math.abs(val(sh, 52, mFAT)),
        meta_ano_ang: Math.abs(val(sh, 52, mANG)),
        meta_ano_con: Math.abs(val(sh, 52, mCON)),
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
