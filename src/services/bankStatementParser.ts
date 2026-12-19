/**
 * Parser de extractos bancarios en PDF (Bancolombia, Itaú, Nequi, AV Villas y otros), con contraseña.
 *
 * Decisión de diseño clave: el extracto es un sistema contable cerrado, así que
 * NO confiamos ciegamente en el parseo: se VERIFICA matemáticamente.
 *  - La dirección (ingreso/egreso) se decide por el delta del SALDO corriente
 *    (agnóstico al banco: Bancolombia trae valor firmado, Itaú columnas separadas).
 *  - Motor de cuadre: (a) continuidad del saldo (cada fila: |saldo−saldo_prev| == valor)
 *    y (b) totales de control declarados en el propio extracto (abonos/cargos).
 *  Si algo no cuadra, se reporta en `reconciliation.issues` y la UI lo bloquea.
 */
import { createRequire } from "module";
import ExcelJS from "exceljs";

const require = createRequire(import.meta.url);
// pdf.js empaquetado por pdf-parse (soporta contraseña vía getDocument({password})).
// eslint-disable-next-line @typescript-eslint/no-var-requires
const pdfjsLib = require("pdf-parse/lib/pdf.js/v2.0.550/build/pdf.js");

export type MovKind = "ingreso" | "egreso" | "bank_fee";

export interface BankMovement {
  date: string;
  description: string;
  value: number;
  balance: number;
  kind: MovKind;
  direction: "in" | "out";
}

export interface Reconciliation {
  ok: boolean;
  balanceChainOk: boolean;
  totalsOk: boolean;
  openingBalance: number | null;
  closingBalance: number | null;
  declared: { credits: number | null; debits: number | null };
  parsed: { credits: number; debits: number; count: number };
  issues: string[];
}

export interface ParsedStatement {
  bank: string;
  movements: BankMovement[];
  reconciliation: Reconciliation;
}

export class StatementError extends Error {
  status: number;
  code: string;
  constructor(message: string, status = 422, code = "statement_error") {
    super(message);
    this.name = "StatementError";
    this.status = status;
    this.code = code;
  }
}

const TOL = 1; // tolerancia en pesos para el cuadre
const num = (s: unknown): number => Number(String(s ?? "").replace(/[^\d.-]/g, ""));

const FEE_RX =
  /4\s*x\s*1\.?000|gmf|gravamen|rendimientos financ|cobro transf|manejo portal|cobro serv disp|davipl|impto gobierno|cargo por impuesto|correccion impto|impuesto trans|impuesto al valor agregado|\biva\b|i\.v\.a|comisi|comtransferencia|cuota (de )?(plan|manejo)|manejo tarj|inter[eé]s|intereses|seguro de vida|cobro tarifa plan|^servicio\b/i;

// ─── Extracción de texto del PDF (líneas reconstruidas por coordenada Y) ──
async function extractLines(buffer: Buffer, password?: string, yTol = 0): Promise<string[][]> {
  const data = new Uint8Array(buffer);
  let doc: any;
  try {
    doc = await pdfjsLib.getDocument({ data, password }).promise;
  } catch (e: any) {
    const name = String(e?.name || e?.message || "");
    if (/password/i.test(name)) {
      throw new StatementError(
        password ? "La contraseña del PDF es incorrecta." : "El PDF está protegido: ingresa la contraseña.",
        422,
        password ? "wrong_password" : "password_required"
      );
    }
    throw new StatementError("No se pudo leer el PDF (¿archivo dañado?).", 422, "pdf_invalido");
  }
  const pages: string[][] = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const content = await page.getTextContent();
    const rows = new Map<number, { x: number; s: string }[]>();
    for (const it of content.items as any[]) {
      let y = Math.round(it.transform[5]);
      // Con tolerancia, las celdas desfasadas unos puntos caen en la misma fila.
      if (yTol) y = [...rows.keys()].find((k) => Math.abs(k - y) <= yTol) ?? y;
      if (!rows.has(y)) rows.set(y, []);
      rows.get(y)!.push({ x: it.transform[4], s: it.str });
    }
    const lines = [...rows.keys()]
      .sort((a, b) => b - a)
      .map((y) =>
        rows
          .get(y)!
          .sort((a, b) => a.x - b.x)
          .map((i) => i.s)
          .join(" ")
          .replace(/\s+/g, " ")
          .trim()
      )
      .filter(Boolean);
    pages.push(lines);
  }
  return pages;
}

function detectBank(pages: string[][]): string {
  const allText = pages.flat().join(" ").toLowerCase();
  const head = allText; // reutilizamos allText para los checks de encabezado también
  // Nequi y AV Villas primero, por marcadores propios de su plantilla: sus movimientos
  // pueden mencionar otros bancos (y el pie de Nequi trae "bancolombia.com").
  if (allText.includes("extracto de cuenta de ahorro de:")) return "nequi";
  if (/rentavillas|avvillas\.com\.co/.test(allText)) return "avvillas";
  // Banco de Bogotá primero: su pie siempre contiene "bancodebogota.com", pero sus
  // movimientos mencionan "BANCO DAVIVIENDA" en transferencias entrantes, lo que
  // dispararía una detección falsa si se verifica davivienda antes.
  if (allText.includes("bancodebogota.com")) return "bancobogota";
  // Davivienda: extractos Davivienda siempre traen "davivienda" en el pie.
  // Sus movimientos pueden mencionar "BANCOLOMBIA" en transferencias entrantes.
  if (allText.includes("davivienda")) return "davivienda";
  // Bancolombia antes de Occidente: un extracto de Bancolombia puede tener pagos PSE a
  // "Banco de Occidente S.A." que disparan la detección de Occidente si se verificara primero.
  // bancolombia.com aparece en el pie DCF y es un marcador inequívoco del banco emisor.
  if (/paralelo\s+\d{3}/i.test(allText)) return "bancolombia";
  if (allText.includes("bancolombia.com") || /sucursal\s+virtual\s+personas/i.test(allText)) return "bancolombia";
  // Occidente: "banco de occidente" aparece en el encabezado/pie del propio extracto.
  if (allText.includes("banco de occidente")) return "occidente";
  const head40 = pages.flat().slice(0, 40).join(" ").toLowerCase();
  if (head40.includes("itaú") || head40.includes("itau")) return "itau";
  // BBVA: "PUBLICADO EN BBVANET" aparece en el encabezado de cada página.
  if (allText.includes("bbvanet")) return "bbva";
  // Banco Caja Social: dominio y NIT propios en el pie de cada página.
  if (allText.includes("bancocajasocial.com") || allText.includes("banco caja social")) return "cajasocial";
  return "desconocido";
}

interface RawMov {
  date: string;
  description: string;
  value: number;
  balance: number;
  // Afecta el saldo (se valida en la cadena de continuidad) pero el propio
  // banco no lo cuenta en sus totales declarados de ABONOS/CARGOS — p.ej.
  // una "CORRECCION" que reversa un cargo de impuesto previo (ver BBVA).
  excludeFromTotals?: boolean;
}

// ─── Bancolombia Sucursal Virtual: "DD mmm YYYY DESCRIPCIÓN [-] $ VALOR" ──
// Reporte de movimientos descargado desde la banca en línea. No incluye saldo
// anterior ni corriente; la dirección se infiere del signo del valor.
function parseBancolombiaVirtual(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  const MONTH: Record<string, string> = {
    ene: "01", feb: "02", mar: "03", abr: "04", may: "05", jun: "06",
    jul: "07", ago: "08", sep: "09", oct: "10", nov: "11", dic: "12",
  };
  const rowRx = /^(\d{1,2})\s+(\w{3})\s+(\d{4})\s+(.+?)\s*(-\s*)?\$\s*([\d.]+,\d{2})$/;
  const skipRx = /^Fecha\s+Descripci|^Direcci[oó]n\s+IP/i;
  const dateRx = /^\d{1,2}\s+\w{3}\s+\d{4}/;
  const numCo  = (s: string) => parseFloat(s.replace(/\./g, "").replace(",", "."));

  let runBal = 0;
  const raws: RawMov[] = [];

  for (let i = 0; i < all.length; i++) {
    const line = all[i];
    if (skipRx.test(line)) continue;
    const m = line.match(rowRx);
    if (!m) continue;

    const [, dd, mmm, yyyy, descRaw, sign] = m;
    const value = numCo(m[6]);
    const isDebit = !!sign;

    // La línea siguiente puede ser una continuación de la descripción
    // (ej. "VIRTUAL", "NEQUI") si no empieza con fecha ni es encabezado.
    let desc = descRaw;
    const next = all[i + 1];
    if (next && !skipRx.test(next) && !dateRx.test(next)) {
      desc = `${desc} ${next}`.trim();
      i++;
    }

    // Limpiar referencia numérica larga y "null" del texto de descripción.
    desc = desc
      .replace(/\s+null\b/gi, "")
      .replace(/\s+\d{6,}\b/g, "")
      .replace(/\s+/g, " ")
      .trim();

    const mm = MONTH[mmm.toLowerCase()] ?? "01";
    const date = `${yyyy}-${mm}-${dd.padStart(2, "0")}`;

    if (isDebit) runBal -= value; else runBal += value;
    raws.push({ date, description: desc, value, balance: Math.round(runBal * 100) / 100 });
  }

  return { raws, opening: 0, declared: { credits: null, debits: null }, closing: null };
}

// ─── Bancolombia Portal Empresarial: "YYYY/MM/DD DESCRIPCIÓN CANAL  ±VALOR" ─
// Reporte descargado desde el portal empresarial Bancolombia. Columnas:
// FECHA | DESCRIPCIÓN | SUCURSAL/CANAL | REFERENCIA 1 | REFERENCIA 2 | DOCUMENTO | VALOR
// El canal más frecuente es "PARALELO 108" (sucursal empresarial). El valor
// usa formato US (coma=miles, punto=decimal) y viene con signo: negativo = egreso.
// No hay saldo corriente por fila ni saldo de apertura; la dirección se infiere del signo.
function parseBancolombiaPortalEmpresarial(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  const numUS = (s: string) => parseFloat(s.replace(/,/g, ""));
  const rowRx = /^(\d{4}\/\d{2}\/\d{2})\s+(.+?)\s+(-?[\d,]+\.\d{2})$/;
  const skipRx = /^P[aá]gina\s+\d+/i;

  let runBal = 0;
  const raws: RawMov[] = [];

  for (const line of all) {
    if (skipRx.test(line)) continue;
    const m = line.match(rowRx);
    if (!m) continue;

    const [, dateStr, descRaw, valueStr] = m;
    const signed = numUS(valueStr);
    const value = Math.abs(signed);

    let desc = descRaw
      .replace(/\s+PARALELO\s+\d+\b.*/i, "")
      .replace(/\s+TDC\s+MASTER\s+CARD\b.*/i, "")
      .replace(/\s+EST\.\s+AFILIADOS\b.*/i, "")
      .replace(/\s+/g, " ")
      .trim();

    const date = dateStr.replace(/\//g, "-");

    if (signed < 0) runBal -= value; else runBal += value;
    raws.push({ date, description: desc, value, balance: Math.round(runBal * 100) / 100 });
  }

  return { raws, opening: 0, declared: { credits: null, debits: null }, closing: null };
}

// ─── Bancolombia: "D/MM DESCRIPCIÓN VALOR(±) SALDO" ───────────────────────
function parseBancolombia(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  let year = "";
  const hasta = all.find((l) => /HASTA:/i.test(l));
  if (hasta) { const m = hasta.match(/HASTA:\s*(\d{4})/); if (m) year = m[1]; }

  // Bancolombia usa "$ .00" (sin dígito antes del punto) para saldo cero.
  const findMoney = (rx: RegExp): number | null => {
    const line = all.find((l) => rx.test(l));
    if (!line) return null;
    const m = line.match(/([\d,]*\.\d{2})/);
    return m ? num(m[1]) : null;
  };
  const opening = findMoney(/SALDO ANTERIOR/i);
  const closing = findMoney(/SALDO ACTUAL/i);
  const credits = findMoney(/TOTAL ABONOS/i);
  const debits = findMoney(/TOTAL CARGOS/i);

  const raws: RawMov[] = [];
  // Bancolombia omite el 0 inicial en centavos/cero: ".44", ".00" en vez de "0.44", "0.00"
  // Tanto el valor como el saldo pueden venir así → [\d,]* en ambos grupos.
  const rowRx = /^(\d{1,2}\/\d{2})\s+(.+?)\s+(-?[\d,]*\.\d{2})\s+([\d,]*\.\d{2})$/;
  for (const line of all) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, dm, desc, valueStr, balanceStr] = m;
    const [d, mo] = dm.split("/");
    raws.push({
      date: `${year || new Date().getFullYear()}-${mo.padStart(2, "0")}-${d.padStart(2, "0")}`,
      description: desc.trim(),
      value: Math.abs(num(valueStr)),
      balance: num(balanceStr),
    });
  }
  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Itaú: columnas separadas; texto desordenado; fila a veces partida ────
function parseItau(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  let year = "", month = "";
  const per = all.find((l) => /\d{2}\/\d{2}\/\d{4}\s+AL\s+\d{2}\/\d{2}\/\d{4}/i.test(l));
  if (per) { const m = per.match(/(\d{2})\/(\d{2})\/(\d{4})\s+AL/i); if (m) { month = m[2]; year = m[3]; } }

  let opening: number | null = null;
  const sal = all.find((l) => /Saldo al \d{2}\/\d{2}\/\d{4}/i.test(l));
  if (sal) { const m = sal.match(/Saldo al \d{2}\/\d{2}\/\d{4}\s+([\d,]+\.\d{2})/i); if (m) opening = num(m[1]); }

  // Resumen "Cuenta corriente <n> <saldoIni> <créditos> <débitos> <saldoFin>"
  let credits: number | null = null, debits: number | null = null, closing: number | null = null;
  const resumen = all.find((l) => /Cuenta corriente\s+[\d-]+\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}\s+[\d,]+\.\d{2}/i.test(l));
  if (resumen) {
    const nums = resumen.match(/[\d,]+\.\d{2}/g) || [];
    if (nums.length >= 4) { credits = num(nums[1]); debits = num(nums[2]); closing = num(nums[3]); }
  }

  const NOISE = /^(A\.|Itaú|Itau|Nit\.|0{3,}|_|Pasan|Tiro|Viene|Página|P á gina|Cuenta corriente|CASTRO|NIT|Movimientos|Descripci|Día|Oficina|Número|transacci|docum|\d{2}\/\d{2}\/\d{4}$)/i;
  const raws: RawMov[] = [];
  let pendingDesc = "";
  const push = (dd: string, desc: string, valueStr: string, balanceStr: string) => {
    raws.push({
      date: `${year || new Date().getFullYear()}-${(month || "01").padStart(2, "0")}-${dd.padStart(2, "0")}`,
      description: desc.replace(/\bCalle 73\b/i, "").replace(/\s+/g, " ").trim(),
      value: num(valueStr),
      balance: num(balanceStr),
    });
  };
  for (const raw of all) {
    const line = raw.trim();
    if (!line || NOISE.test(line)) continue;
    let m = line.match(/^(\d{2})\s+\d+\s+(.+?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})$/);
    if (m) { push(m[1], m[2], m[3], m[4]); pendingDesc = ""; continue; }
    m = line.match(/^(\d{2})\s+\d+\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})$/);
    if (m && pendingDesc) { push(m[1], pendingDesc, m[2], m[3]); pendingDesc = ""; continue; }
    if (!/^\d/.test(line) && /[A-Za-z]/.test(line)) pendingDesc = line.replace(/\bCalle 73\b/i, "").trim();
  }
  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Banco de Occidente: extracto CONSOLIDADO; solo la CUENTA CORRIENTE ────
// Tabla "DIA TRANSACCIÓN IDENT DEBITOS CREDITOS SALDO". Hay que acotar a la
// sección "Extracto - CUENTA CORRIENTE" (el PDF trae también tarjetas de crédito).
function parseOccidente(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  // Acotar a la sección de cuenta (corriente o ahorros), desde su título hasta tarjetas/crédito.
  const startIdx = all.findIndex((l) => /Extracto\s*-\s*CUENTA\s+(CORRIENTE|AHORROS)/i.test(l));
  let endIdx = all.length;
  if (startIdx >= 0) {
    const rel = all.slice(startIdx + 1).findIndex((l) => /MASTERCARD|TARJETA No\.|CREDENCIAL/i.test(l));
    if (rel >= 0) endIdx = startIdx + 1 + rel;
  }
  const sec = startIdx >= 0 ? all.slice(startIdx, endIdx) : all;

  let year = "", month = "";
  const corte = sec.find((l) => /FECHA DE CORTE:\s*\d{2}\/\d{2}\/\d{4}/i.test(l));
  if (corte) { const m = corte.match(/FECHA DE CORTE:\s*\d{2}\/(\d{2})\/(\d{4})/i); if (m) { month = m[1]; year = m[2]; } }

  const findMoney = (rx: RegExp): number | null => {
    const line = sec.find((l) => rx.test(l));
    const m = line?.match(rx);
    return m && m[1] ? num(m[1]) : null;
  };
  const opening = findMoney(/SALDO ANTERIOR\s+([\d,]+\.\d{2})/i);
  const closing = findMoney(/SALDO ACTUAL\s+([\d,]+\.\d{2})/i);
  const credits = findMoney(/\bCREDITOS\s+([\d,]+\.\d{2})/i);
  const debits = findMoney(/\bDEBITOS\s+([\d,]+\.\d{2})/i);

  // Tabla: desde el primer encabezado "DIA TRANSACCI" hasta el fin de sec.
  // No se corta con "Hoja X de Y" porque en el formato unificado esa etiqueta aparece
  // como pie de página intermedio entre páginas, no al final del estado de cuenta.
  // sec ya está acotado hasta MASTERCARD/tarjeta por el startIdx/endIdx de arriba.
  const hdr = sec.findIndex((l) => /DIA\s+TRANSACCI/i.test(l));
  const tableLines = hdr >= 0 ? sec.slice(hdr + 1) : sec;

  const raws: RawMov[] = [];
  const rowRx = /^(\d{1,2})\s+(.+?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})$/;
  for (const line of tableLines) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, dd, descIdent, debStr, credStr, balStr] = m;
    const deb = num(debStr), cred = num(credStr);
    const value = cred > 0 ? cred : deb;
    // Quitar el identificador final (A700827 / 0000000) de la descripción.
    const description = descIdent.replace(/\s+(?:[A-Z]\d{4,}|0{4,})$/i, "").replace(/\s+/g, " ").trim();
    raws.push({
      date: `${year || new Date().getFullYear()}-${(month || "01").padStart(2, "0")}-${dd.padStart(2, "0")}`,
      description,
      value: Math.abs(value),
      balance: num(balStr),
    });
  }
  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Banco de Bogotá: "DD/MM CODTRANS DESC ... VALOR(±) SALDO" ─────────────
// Resumen separa Cargos/IVA/GMF/Retención/Intereses; los débitos reales son su suma.
function parseBancoBogota(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  // Año: del rango del periodo (o primer 20xx del encabezado).
  let year = "";
  const yhead = all.slice(0, 25).join(" ").match(/\b(20\d{2})\b/);
  if (yhead) year = yhead[1];

  const findMoney = (rx: RegExp): number | null => {
    const line = all.find((l) => rx.test(l));
    const m = line?.match(rx);
    return m && m[1] ? num(m[1]) : null;
  };
  const opening = findMoney(/Saldo Inicial:\s*(-?[\d,]+\.\d{2})/i);
  const closing = findMoney(/Saldo Final:\s*(-?[\d,]+\.\d{2})/i);
  const credits = findMoney(/Abonos:\s*(-?[\d,]+\.\d{2})/i);
  // Débitos declarados = Cargos + IVA + GMF + Retención + Intereses (vienen separados).
  const sumAbs = (rx: RegExp): number => {
    const line = all.find((l) => rx.test(l));
    const m = line?.match(rx);
    return m && m[1] ? Math.abs(num(m[1])) : 0;
  };
  const debits =
    sumAbs(/Cargos:\s*(-?[\d,]+\.\d{2})/i) +
    sumAbs(/Total IVA:\s*(-?[\d,]+\.\d{2})/i) +
    sumAbs(/GMF:\s*(-?[\d,]+\.\d{2})/i) +
    sumAbs(/Retencion:\s*(-?[\d,]+\.\d{2})/i) +
    sumAbs(/Total Intereses:\s*(-?[\d,]+\.\d{2})/i);

  // Filas de movimiento: DD/MM ... VALOR(±) SALDO. Las líneas de continuación
  // (descripción partida, "efectuada el...", "DAVIVIENDA el...") no casan.
  const raws: RawMov[] = [];
  // El texto vertical del margen ("SUPERINTENDENCIA / FINANCIERA DE COLOMBIA") puede
  // caer en la misma línea que un movimiento y anteponerse a la fecha: se descarta.
  const rowRx = /^(\d{2})\/(\d{2})\s+(.+?)\s+(-?[\d,]+\.\d{2})\s+([\d,]+\.\d{2})$/;
  for (const rawLine of all) {
    const line = rawLine.replace(/^(?:SUPERINTENDENCIA|FINANCIERA DE COLOMBIA)\s+(?=\d{2}\/\d{2}\s)/i, "");
    const m = line.match(rowRx);
    if (!m) continue;
    const [, dd, mm, desc, valueStr, balanceStr] = m;
    raws.push({
      date: `${year || new Date().getFullYear()}-${mm}-${dd}`,
      description: desc.replace(/\s+(Bogota|Calle 104 Av 19|Gcia Oper Trans)\b/gi, " ").replace(/\s+\d{6,}\s*$/, "").replace(/\s+/g, " ").trim(),
      value: Math.abs(num(valueStr)),
      balance: num(balanceStr),
    });
  }
  return { raws, opening, declared: { credits, debits: debits || null }, closing };
}

// ─── Davivienda: cuenta de ahorros/corriente ──────────────────────────────
// Formato actual:  "DD MM DESCRIPCION OFICINA DOC $MONTO+/- $SALDO+/-"
// Formato antiguo: "DD MM $ MONTO +/- DOCNUM DESCRIPCION [refs...]"
// Los totales vienen en el encabezado en la misma línea que su label.
function parseDavivienda(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();

  // Año: "INFORME DEL MES:" puede estar en una línea y "/2026" en la siguiente.
  let year = "";
  const informeIdx = all.findIndex((l) => /INFORME DEL MES:/i.test(l));
  if (informeIdx >= 0) {
    const search = all.slice(informeIdx, informeIdx + 3).join(" ");
    const ym = search.match(/\/(\d{4})/);
    if (ym) year = ym[1];
  }
  if (!year) { const m = all.slice(0, 30).join(" ").match(/\b(20\d{2})\b/); if (m) year = m[1]; }

  // Totales: el valor puede estar en la misma línea que el label (formato actual)
  // o en la línea siguiente (formato antiguo). Se prueban ambas.
  const findMoney = (rx: RegExp, label?: string): number | null => {
    for (const l of all) {
      const m = l.match(rx);
      if (m) return num(m[1]);
    }
    // Fallback: label exacto en una línea, valor (con "$") en la siguiente.
    if (label) {
      const idx = all.findIndex((l) => l.trim() === label);
      if (idx >= 0) { const m = all[idx + 1]?.match(/\$([\d,]+\.\d{2})/); if (m) return num(m[1]); }
    }
    return null;
  };
  const opening = findMoney(/Saldo Anterior\s+\$([\d,]+\.\d{2})/, "Saldo Anterior");
  const credits  = findMoney(/Más:?\s*Créditos\s+\$([\d,]+\.\d{2})/, "Más Créditos");
  const debits   = findMoney(/Menos:\s*Débitos\s+\$([\d,]+\.\d{2})/, "Menos Débitos");
  const closing  = findMoney(/Nuevo Saldo\s+\$([\d,]+\.\d{2})/, "Nuevo Saldo");

  // Formato actual: "DD MM DESCRIPCION [OFICINA] DOC $MONTO+/- $SALDO+/-"
  // El saldo explícito en el PDF se usa directamente (más fiable que calcular).
  const newRowRx = /^(\d{1,2})\s+(\d{2})\s+(.+?)\s+\d{3,6}\s+\$([\d,]+\.\d{2})([+-])\s+\$([\d,]+\.\d{2})[+-]\s*$/;
  // Formato antiguo: "DD MM $ MONTO +/- DOCNUM DESCRIPCION"
  const oldRowRx = /^(\d{2})\s+(\d{2})\s+\$\s*([\d,]+\.\d{2})\s+([+-])\s+\d{1,6}\s+(.+)/;
  // Formato "Cuenta de Ahorros DAMAS": "DD MM OFICINA DESCRIPCION DOC $ DEBITO $ CREDITO"
  // (sin saldo por fila; se acumula desde Saldo Anterior). El grupo de descripción
  // es greedy a propósito: el backtracking deja el último número suelto (3-10 dígitos)
  // como Doc., aunque la descripción traiga otros números de referencia intermedios.
  const damasRowRx = /^(\d{1,2})\s+(\d{2})\s+\d{3,6}\s+(.+)\s+\d{3,10}\s+\$\s*([\d,]+\.\d{2})\s+\$\s*([\d,]+\.\d{2})\s*$/;

  let runBal = opening ?? 0;
  const raws: RawMov[] = [];

  for (const line of all) {
    const nm = line.match(newRowRx);
    if (nm) {
      const [, dd, mm, descRaw, amountStr, sign, balStr] = nm;
      const value = num(amountStr);
      const balance = num(balStr);
      const description = descRaw
        .replace(/\s+\d{7,}/g, "")
        .replace(/\b(\w+)\s+\1\b/gi, "$1")
        .replace(/\s+/g, " ")
        .trim();
      raws.push({ date: `${year || new Date().getFullYear()}-${mm}-${dd}`, description, value, balance });
      continue;
    }
    const om = line.match(oldRowRx);
    if (om) {
      const [, dd, mm, amountStr, sign, descRaw] = om;
      const value = num(amountStr);
      if (sign === "+") runBal += value; else runBal -= value;
      const description = descRaw
        .replace(/\s+\d{7,}/g, "")
        .replace(/\b(\w+)\s+\1\b/gi, "$1")
        .replace(/\s+/g, " ")
        .trim();
      raws.push({ date: `${year || new Date().getFullYear()}-${mm}-${dd}`, description, value, balance: Math.round(runBal * 100) / 100 });
      continue;
    }
    const dm = line.match(damasRowRx);
    if (dm) {
      const [, dd, mm, descRaw, debitoStr, creditoStr] = dm;
      const debito = num(debitoStr);
      const credito = num(creditoStr);
      if (debito === 0 && credito === 0) continue;
      const signed = credito - debito;
      runBal += signed;
      const description = descRaw
        .replace(/\s+\d{7,}/g, "")
        .replace(/\b(\w+)\s+\1\b/gi, "$1")
        .replace(/\s+/g, " ")
        .trim();
      raws.push({ date: `${year || new Date().getFullYear()}-${mm}-${dd}`, description, value: Math.abs(signed), balance: Math.round(runBal * 100) / 100 });
    }
  }
  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── BBVA: "SEQ FECHA_PROCESO FECHA_VALOR DESCRIPCIÓN VALOR SALDO" ─────────
// El resumen separa CARGOS de sus impuestos (IVA, 4x1000, RETENCIONES); los
// débitos declarados reales son la suma de todos esos rubros (verificado:
// SALDO CIERRE MES ANTERIOR + ABONOS - (CARGOS+IVA+4x1000+RETENCIONES) == SALDO FINAL).
// Se usa la primera fecha (fecha de proceso) porque es la que respeta el
// orden cronológico de la cadena de saldos; la segunda (fecha valor) puede
// ir desfasada para efectos de intereses.
function parseBBVA(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();

  const findMoney = (rx: RegExp): number | null => {
    const line = all.find((l) => rx.test(l));
    const m = line?.match(rx);
    return m && m[1] ? num(m[1]) : null;
  };
  const opening = findMoney(/SALDO CIERRE MES ANTERIOR\s+([\d,]+\.\d{2})/i);
  const closing = findMoney(/SALDO FINAL\s+([\d,]+\.\d{2})/i);
  const credits = findMoney(/\+\s*ABONOS\s+\d+\s+([\d,]+\.\d{2})/i);
  const cargos = findMoney(/-\s*CARGOS\s+\d+\s+([\d,]+\.\d{2})/i) ?? 0;
  const iva = findMoney(/-\s*IVA\s+\d+\s+([\d,]+\.\d{2})/i) ?? 0;
  const gmf = findMoney(/-\s*4\s*POR\s*MIL\s+\d+\s+([\d,]+\.\d{2})/i) ?? 0;
  const ret = findMoney(/-\s*RETENCIONES\s+([\d,]+\.\d{2})/i) ?? 0;
  const debits = cargos + iva + gmf + ret;

  const raws: RawMov[] = [];
  const rowRx = /^\d+\s+(\d{2})-(\d{2})-(\d{4})\s+\d{2}-\d{2}-\d{4}\s+(.+?)\s+([\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})$/;
  for (const line of all) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, dd, mm, yyyy, desc, valueStr, balanceStr] = m;
    raws.push({
      date: `${yyyy}-${mm}-${dd}`,
      description: desc.replace(/\s+/g, " ").trim(),
      value: Math.abs(num(valueStr)),
      balance: num(balanceStr),
    });
  }

  // "CORRECCION IMPTO DECRETO" es una devolución (exención por decreto) de un
  // "CARGO POR IMPUESTO 4X1.000" previo del mismo monto. Contablemente es un
  // menor valor del impuesto, no un ingreso: se neta contra ese cargo y ambas
  // filas se eliminan como movimientos aparte. Los saldos de las filas
  // intermedias se ajustan (+monto) para que la cadena de continuidad cuadre.
  for (let k = raws.length - 1; k >= 0; k--) {
    const corr = raws[k];
    if (!/^CORRECCION\s+IMPTO/i.test(corr.description)) continue;
    let j = -1;
    for (let p = k - 1; p >= 0; p--) {
      if (/^CARGO POR IMPUESTO 4X1\.000$/i.test(raws[p].description) && Math.abs(raws[p].value - corr.value) < TOL) {
        j = p;
        break;
      }
    }
    if (j < 0) {
      // Sin cargo previo que la absorba (cargo de un mes anterior): al menos
      // no contarla como ingreso en el cuadre de totales declarados.
      corr.excludeFromTotals = true;
      continue;
    }
    for (let m = j; m < k; m++) {
      raws[m].balance = Math.round((raws[m].balance + corr.value) * 100) / 100;
    }
    raws[j].value = Math.round((raws[j].value - corr.value) * 100) / 100;
    raws.splice(k, 1);
    if (raws[j].value < TOL) raws.splice(j, 1);
  }
  return { raws, opening, declared: { credits, debits: debits || null }, closing };
}

// ─── Banco Caja Social: "Extracto Individual" Cuenta Corriente ───────────
// Fila: "MES DD DESCRIPCIÓN DOCUMENTO LUGAR VALOR SALDO_DISPONIBLE SALDO_TOTAL"
// (ej. "AGO 01 DEBITO PAGO NOMINA Y O PR 06946038 ACH -25,883,652.00 183,687,461.25 183,687,461.25").
// Cada fila suele traer una línea de referencia extra justo debajo (ej.
// "DEBITO POR LOTE:..."), que se descarta (no aporta al cuadre). El año no
// viene en la fecha de cada fila, se toma del rango "Periodo del Informe".
function parseBancoCajaSocial(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  const MONTH: Record<string, string> = {
    ene: "01", feb: "02", mar: "03", abr: "04", may: "05", jun: "06",
    jul: "07", ago: "08", sep: "09", oct: "10", nov: "11", dic: "12",
  };

  const periodoLine = all.find((l) => /^\d{1,2}\s+de\s+\w+\s+a\s+\d{1,2}\s+de\s+\w+\s+de\s+\d{4}$/i.test(l));
  const year = periodoLine?.match(/(\d{4})$/)?.[1] ?? String(new Date().getFullYear());

  const headerIdx = all.findIndex((l) => /^Saldo Disponible Anterior/i.test(l));
  let opening: number | null = null, credits: number | null = null, debits: number | null = null, closing: number | null = null;
  if (headerIdx !== -1 && all[headerIdx + 1]) {
    const vals = all[headerIdx + 1].match(/-?[\d,]+\.\d{2}/g) ?? [];
    // Orden: Saldo Disponible Anterior | Saldo Total Anterior | Más Créditos | Menos Débitos | Nuevo Saldo
    if (vals.length >= 5) {
      opening = num(vals[1]);
      credits = num(vals[2]);
      debits = Math.abs(num(vals[3]));
      closing = num(vals[4]);
    }
  }

  const rowRx = /^(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\s+(\d{2})\s+(.+?)\s+\S+\s+\S+\s+(-?[\d,]+\.\d{2})\s+[\d,]+\.\d{2}\s+([\d,]+\.\d{2})$/i;
  const raws: RawMov[] = [];
  for (const line of all) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, mmm, dd, desc, valueStr, balanceStr] = m;
    const mm = MONTH[mmm.toLowerCase()] ?? "01";
    raws.push({
      date: `${year}-${mm}-${dd.padStart(2, "0")}`,
      description: desc.replace(/\s+/g, " ").trim(),
      value: Math.abs(num(valueStr)),
      balance: num(balanceStr),
    });
  }

  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Nequi: "DD/MM/YYYY DESCRIPCIÓN $VALOR(±) $SALDO" ─────────────────────
// Las filas vienen de la más reciente a la más antigua.
function parseNequi(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  const findMoney = (rx: RegExp): number | null => {
    for (const l of all) { const m = l.match(rx); if (m) return num(m[1]); }
    return null;
  };
  const opening = findMoney(/Saldo anterior\s+\$(-?[\d,]*\.\d{2})/i);
  const credits = findMoney(/Total abonos\s+\$(-?[\d,]*\.\d{2})/i);
  const debits = findMoney(/Total cargos\s+\$(-?[\d,]*\.\d{2})/i);
  const closing = findMoney(/Saldo actual\s+\$(-?[\d,]*\.\d{2})/i);

  const rowRx = /^(\d{2})\/(\d{2})\/(\d{4})\s+(.+?)\s+\$(-?[\d,]*\.\d{2})\s+\$(-?[\d,]*\.\d{2})$/;
  const raws: RawMov[] = [];
  for (const line of all) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, dd, mm, yyyy, desc, valueStr, balanceStr] = m;
    raws.push({ date: `${yyyy}-${mm}-${dd}`, description: desc.trim(), value: Math.abs(num(valueStr)), balance: num(balanceStr) });
  }
  return { raws: raws.reverse(), opening, declared: { credits, debits }, closing };
}

// ─── Banco AV Villas: "YYYY/MM/DD DETALLE $VALOR $SALDO" ───────────────────
// El valor no trae signo: la dirección la da el cambio de saldo.
function parseAvVillas(pages: string[][]): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const all = pages.flat();
  const findMoney = (rx: RegExp): number | null => {
    for (const l of all) { const m = l.match(rx); if (m) return num(m[1]); }
    return null;
  };
  const opening = findMoney(/Saldo Inicial\s+\$\s*(-?[\d,]*\.\d{2})/i);
  const credits = findMoney(/Movimiento cr[eé]dito:?\s+\$\s*([\d,]*\.\d{2})/i);
  const debits = findMoney(/Movimiento d[eé]bito:?\s+\$\s*([\d,]*\.\d{2})/i);
  const closing = findMoney(/Saldo final per[ií]odo\s+\$\s*(-?[\d,]*\.\d{2})/i);

  // Sin anclar al final: el recuadro publicitario lateral puede caer en la misma línea.
  const rowRx = /(?:^|\s)(\d{4})\/(\d{2})\/(\d{2})\s+(.+?)\s+\$([\d,]*\.\d{2})\s+\$(-?[\d,]*\.\d{2})/;
  const raws: RawMov[] = [];
  for (const line of all) {
    const m = line.match(rowRx);
    if (!m) continue;
    const [, yyyy, mm, dd, desc, valueStr, balanceStr] = m;
    raws.push({ date: `${yyyy}-${mm}-${dd}`, description: desc.trim(), value: num(valueStr), balance: num(balanceStr) });
  }
  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Clasificación + motor de cuadre ─────────────────────────────────────
function classifyAndReconcile(
  raws: RawMov[],
  opening: number | null,
  declared: { credits: number | null; debits: number | null },
  closing: number | null
): { movements: BankMovement[]; reconciliation: Reconciliation } {
  const movements: BankMovement[] = [];
  const issues: string[] = [];
  let prev = opening;
  let credits = 0, debits = 0;
  let chainOk = true;

  raws.forEach((r, i) => {
    const delta = prev == null ? null : r.balance - prev;
    const direction: "in" | "out" = delta == null ? "out" : delta >= 0 ? "in" : "out";
    // Verificación de continuidad: el valor debe igualar |delta|.
    if (delta != null && Math.abs(Math.abs(delta) - r.value) > TOL) {
      chainOk = false;
      issues.push(
        `Fila ${i + 1} (${r.date} ${r.description.slice(0, 30)}): el valor ${r.value} no cuadra con el cambio de saldo ${Math.abs(delta).toFixed(2)}.`
      );
    }
    const kind: MovKind = FEE_RX.test(r.description) ? "bank_fee" : direction === "in" ? "ingreso" : "egreso";
    // Redondear al acumular para evitar drift de punto flotante en extractos con
    // muchos movimientos de centavos (ej. intereses diarios de ahorros).
    if (!r.excludeFromTotals) {
      if (direction === "in") credits = Math.round((credits + r.value) * 100) / 100;
      else debits = Math.round((debits + r.value) * 100) / 100;
    }
    movements.push({ date: r.date, description: r.description, value: r.value, balance: r.balance, kind, direction });
    prev = r.balance;
  });

  // Cuadre contra totales de control declarados.
  let totalsOk = true;
  if (declared.credits != null && Math.abs(declared.credits - credits) > TOL) {
    totalsOk = false;
    issues.push(`Total abonos no cuadra: extracto $${declared.credits.toLocaleString()} vs. parseado $${credits.toLocaleString()}.`);
  }
  if (declared.debits != null && Math.abs(declared.debits - debits) > TOL) {
    totalsOk = false;
    issues.push(`Total cargos no cuadra: extracto $${declared.debits.toLocaleString()} vs. parseado $${debits.toLocaleString()}.`);
  }
  // Cuadre del saldo final (si se conoce).
  if (closing != null && prev != null && Math.abs(closing - prev) > TOL) {
    issues.push(`Saldo final no cuadra: extracto $${closing.toLocaleString()} vs. calculado $${prev.toLocaleString()}.`);
    totalsOk = false;
  }
  if (raws.length === 0) issues.push("No se detectaron movimientos en el extracto.");

  return {
    movements,
    reconciliation: {
      ok: chainOk && totalsOk && raws.length > 0,
      balanceChainOk: chainOk,
      totalsOk,
      openingBalance: opening,
      closingBalance: prev,
      declared,
      parsed: { credits, debits, count: raws.length },
      issues,
    },
  };
}

/** Parsea un extracto bancario en PDF y devuelve movimientos + cuadre. */
export async function parseBankPdf(buffer: Buffer, password?: string): Promise<ParsedStatement> {
  // extractLines entrega el buffer a pdf.js, que lo puede vaciar: se guarda una copia.
  const copia = Buffer.from(buffer);
  const pages = await extractLines(buffer, password);
  const bank = detectBank(pages);
  if (bank === "desconocido") {
    throw new StatementError(
      "No reconozco el banco de este extracto (por ahora: Bancolombia, Itaú, Occidente, Banco de Bogotá, Davivienda, BBVA, Banco Caja Social, Nequi, AV Villas). Sube el Excel de movimientos.",
      422,
      "bank_unsupported"
    );
  }
  const allFlat = pages.flat().join(" ");
  // "SUCURSAL PARALELO 108" aparece también en extractos estándar como nombre de
  // sucursal. El Portal Empresarial se distingue por "Saldo Efectivo Actual:" en
  // el encabezado y fechas YYYY/MM/DD — el extracto estándar no tiene ese texto.
  const isPortalEmpresarial = /saldo efectivo actual/i.test(allFlat);
  const isSucursalVirtual   = /sucursal\s+virtual\s+personas/i.test(allFlat);
  const parsed =
    bank === "bancolombia" && isPortalEmpresarial ? parseBancolombiaPortalEmpresarial(pages)
    : bank === "bancolombia" && isSucursalVirtual ? parseBancolombiaVirtual(pages)
    : bank === "bancolombia" ? parseBancolombia(pages)
    : bank === "occidente" ? parseOccidente(pages)
    : bank === "bancobogota" ? parseBancoBogota(pages)
    : bank === "davivienda" ? parseDavivienda(pages)
    : bank === "bbva" ? parseBBVA(pages)
    : bank === "cajasocial" ? parseBancoCajaSocial(pages)
    : bank === "nequi" ? parseNequi(pages)
    // AV Villas desfasa las columnas de una misma fila: se relee con tolerancia.
    : bank === "avvillas" ? parseAvVillas(await extractLines(copia, password, 2))
    : parseItau(pages);
  const { movements, reconciliation } = classifyAndReconcile(parsed.raws, parsed.opening, parsed.declared, parsed.closing);
  return { bank, movements, reconciliation };
}

// ─── Bancolombia: extracto en Excel (export "Estado de cuenta") ───────────
// Layout: bloques "Información Cliente:" / "Información General:" (DESDE/HASTA)
// / "Resumen:" (SALDO ANTERIOR, TOTAL ABONOS, TOTAL CARGOS, SALDO ACTUAL) /
// "Movimientos:" con encabezado FECHA|DESCRIPCIÓN|SUCURSAL|DCTO.|VALOR|SALDO.
// FECHA viene como "D/MM" sin año (se infiere del rango DESDE/HASTA). Termina
// con la fila "FIN ESTADO DE CUENTA".
function cellStr(ws: ExcelJS.Worksheet, row: number, col: number): string {
  const v = ws.getRow(row).getCell(col).value;
  if (v == null) return "";
  if (typeof v === "object" && "text" in (v as any)) return String((v as any).text ?? "");
  if (typeof v === "object" && "result" in (v as any)) return String((v as any).result ?? "");
  return String(v).trim();
}

function findRow(ws: ExcelJS.Worksheet, col: number, predicate: (v: string) => boolean, maxRow?: number): number | null {
  const limit = maxRow ?? ws.rowCount;
  for (let r = 1; r <= limit; r++) {
    if (predicate(cellStr(ws, r, col))) return r;
  }
  return null;
}

function parseBancolombiaExcel(ws: ExcelJS.Worksheet): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } {
  const desdeRow = findRow(ws, 1, (v) => /^DESDE$/i.test(v));
  if (desdeRow == null) {
    throw new StatementError("No reconozco el formato de este Excel de extracto bancario.", 422, "excel_unsupported");
  }
  const desde = cellStr(ws, desdeRow + 1, 1); // "2026/06/30"
  const hasta = cellStr(ws, desdeRow + 1, 2); // "2026/07/31"
  const desdeMonth = desde.match(/^\d{4}\/(\d{2})/)?.[1] ?? "";
  const desdeYear = desde.match(/^(\d{4})/)?.[1] ?? "";
  const hastaMonth = hasta.match(/^\d{4}\/(\d{2})/)?.[1] ?? "";
  const hastaYear = hasta.match(/^(\d{4})/)?.[1] ?? new Date().getFullYear().toString();

  const resumenRow = findRow(ws, 1, (v) => /^SALDO ANTERIOR$/i.test(v));
  const opening = resumenRow != null ? num(cellStr(ws, resumenRow + 1, 1)) : null;
  const credits = resumenRow != null ? num(cellStr(ws, resumenRow + 1, 2)) : null;
  const debits = resumenRow != null ? num(cellStr(ws, resumenRow + 1, 3)) : null;
  const closing = resumenRow != null ? num(cellStr(ws, resumenRow + 1, 4)) : null;

  const movLabelRow = findRow(ws, 1, (v) => /^Movimientos:$/i.test(v));
  if (movLabelRow == null) {
    throw new StatementError("No encontré la tabla de movimientos en el Excel del extracto.", 422, "excel_unsupported");
  }
  const dataStart = movLabelRow + 2; // +1 = fila de encabezados de columna

  const raws: RawMov[] = [];
  for (let r = dataStart; r <= ws.rowCount; r++) {
    const desc = cellStr(ws, r, 2);
    if (/FIN ESTADO DE CUENTA/i.test(desc)) break;
    const dateStr = cellStr(ws, r, 1);
    const m = dateStr.match(/^(\d{1,2})\/(\d{2})$/);
    if (!m) continue;
    const [, dd, mm] = m;
    const year = mm === desdeMonth ? desdeYear : mm === hastaMonth ? hastaYear : hastaYear;
    const valueStr = cellStr(ws, r, 5);
    const balanceStr = cellStr(ws, r, 6);
    if (!valueStr || !balanceStr) continue;
    raws.push({
      date: `${year}-${mm}-${dd.padStart(2, "0")}`,
      description: desc.trim(),
      value: Math.abs(num(valueStr)),
      balance: num(balanceStr),
    });
  }

  return { raws, opening, declared: { credits, debits }, closing };
}

// ─── Bancolombia: export "CSV" en Excel (CUENTA | FECHA | VALOR | OBSERVACION) ─
// Layout plano tipo CSV-en-Excel (nombre de archivo típico "CSV_<cuenta>_...xlsx"):
// una fila de encabezados sueltos en columnas no contiguas (CUENTA, FECHA, VALOR,
// OBSERVACION) y filas de movimiento con FECHA como entero yyyymmdd y VALOR
// firmado en texto (ej. " -4000.00" = egreso, " 5000000.00" = ingreso). No trae
// saldo corriente ni totales de control declarados; el saldo se sintetiza
// acumulando el propio valor firmado (igual que parseBancolombiaVirtual).
function parseBancolombiaCsvExcel(ws: ExcelJS.Worksheet): { raws: RawMov[]; opening: number | null; declared: { credits: number | null; debits: number | null }; closing: number | null } | null {
  let headerRow: number | null = null;
  let cols: { fecha?: number; valor?: number; obs?: number } = {};
  for (let r = 1; r <= Math.min(ws.rowCount, 5); r++) {
    const row = ws.getRow(r);
    const found: typeof cols = {};
    row.eachCell({ includeEmpty: false }, (_cell, col) => {
      const v = cellStr(ws, r, col).toUpperCase();
      if (v === "FECHA") found.fecha = col;
      else if (v === "VALOR") found.valor = col;
      else if (/^OBSERVACION/.test(v)) found.obs = col;
    });
    if (found.fecha && found.valor && found.obs) {
      headerRow = r;
      cols = found;
      break;
    }
  }
  if (headerRow == null) return null;

  type Unsorted = { date: string; description: string; signed: number };
  const rows: Unsorted[] = [];
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    const dateStr = cellStr(ws, r, cols.fecha!);
    const valueStr = cellStr(ws, r, cols.valor!);
    const desc = cellStr(ws, r, cols.obs!);
    if (!dateStr || !valueStr) continue;
    const m = dateStr.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (!m) continue;
    const [, y, mo, d] = m;
    rows.push({ date: `${y}-${mo}-${d}`, description: desc.trim(), signed: num(valueStr) });
  }
  // El export trae las filas más recientes primero; se ordena ascendente para
  // que el saldo sintetizado se acumule en orden cronológico.
  rows.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));

  let runBal = 0;
  const raws: RawMov[] = rows.map((r) => {
    runBal += r.signed;
    return { date: r.date, description: r.description, value: Math.abs(r.signed), balance: Math.round(runBal * 100) / 100 };
  });

  return { raws, opening: 0, declared: { credits: null, debits: null }, closing: null };
}

/** Parsea un extracto bancario en Excel y devuelve movimientos + cuadre. */
export async function parseBankExcel(buffer: Buffer): Promise<ParsedStatement> {
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(buffer as unknown as ArrayBuffer);
  } catch {
    throw new StatementError("No se pudo leer el Excel (¿archivo dañado?).", 422, "excel_invalido");
  }
  const ws = wb.worksheets[0];
  if (!ws) {
    throw new StatementError("El Excel del extracto está vacío.", 422, "excel_invalido");
  }
  // Se intenta primero el layout "CSV" plano (CUENTA/FECHA/VALOR/OBSERVACION);
  // si no matchea, se cae al export "Estado de cuenta" de Bancolombia.
  const csvParsed = parseBancolombiaCsvExcel(ws);
  const parsed = csvParsed ?? parseBancolombiaExcel(ws);
  const { movements, reconciliation } = classifyAndReconcile(parsed.raws, parsed.opening, parsed.declared, parsed.closing);
  return { bank: "bancolombia", movements, reconciliation };
}
