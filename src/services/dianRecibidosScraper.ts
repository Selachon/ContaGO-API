/**
 * Descarga documentos recibidos desde gratis-vpfe.dian.gov.co.
 *
 * Flujo:
 *  1. Abrir TOKEN_URL (catalogo-vpfe) → esperar redirect → copiar cookies.
 *  2. Nueva página endurecida → copiar cookies → /User/RedirectToBiller.
 *  3. /Document/Received → llenar fechas → Buscar.
 *  4. Llamada AJAX directa a /Document/GetReceivedDocuments → obtener total.
 *  5. Segunda llamada AJAX con length=total → lista completa.
 *  6. Por cada documento: GET XML (y opcionalmente PDF) con fetch + cookies.
 */

import { type Browser, type Page } from "puppeteer";
import { resolveExecutablePath, closeBrowserSafely, launchBrowserWithRetry } from "./dianScraper.js";

const UA =
  "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36";

export interface RecibidoDocument {
  transactionId: string;
  docNumber: string;
  docType: string;
  issueDate: string;
  senderName: string;
  total: string;
}

export interface DownloadedFile {
  name: string;
  buffer: Buffer;
  mimeType: string;
}

export interface DownloadProgress {
  step: string;
  current?: number;
  total?: number;
  pct?: number;
}

export type ProgressCallback = (p: DownloadProgress) => void;

function delay(ms: number): Promise<void> {
  return new Promise((r) => setTimeout(r, ms));
}

async function hardenPage(page: Page): Promise<void> {
  await page.setUserAgent(UA);
  await page.setExtraHTTPHeaders({ "Accept-Language": "es-CO,es;q=0.9" });
  await page.evaluateOnNewDocument(() => {
    try {
      Object.defineProperty(navigator, "webdriver", { get: () => undefined });
    } catch {}
  });
}

/** Construye body de DataTables para GetReceivedDocuments o GetSentDocuments */
function buildDtParams(start: number, length: number, draw: number, direction: "received" | "sent" = "received"): string {
  const cols = direction === "sent"
    ? ["rowCheck", "docTypeName", "docNumber", "issueDate", "receiverCode", "receiverName", "total", "paymentMeans", "eventStatus", "actions"]
    : ["rowCheck", "docTypeName", "docNumber", "issueDate", "senderCode", "senderName", "total", "paymentMeans", "eventStatus", "actions"];
  const p = new URLSearchParams();
  p.set("draw", String(draw));
  cols.forEach((col, i) => {
    p.set(`columns[${i}][data]`, col);
    p.set(`columns[${i}][name]`, "");
    p.set(`columns[${i}][searchable]`, "true");
    p.set(`columns[${i}][orderable]`, "false");
    p.set(`columns[${i}][search][value]`, "");
    p.set(`columns[${i}][search][regex]`, "false");
  });
  p.set("order[0][column]", "3");
  p.set("order[0][dir]", "desc");
  p.set("start", String(start));
  p.set("length", String(length));
  p.set("search[value]", "");
  p.set("search[regex]", "false");
  return p.toString();
}

/**
 * Lanza Chromium por el lanzador compartido de dianScraper.ts: mismo cupo
 * (`MAX_CONCURRENT_BROWSERS`), mismos args y, sobre todo, los mismos
 * reintentos con espera ante EAGAIN/ENOMEM. Antes este scraper hacía su propio
 * `puppeteer.launch` de un solo intento, y cualquier fallo transitorio del
 * arranque llegaba al usuario como "Failed to launch the browser process!".
 */
async function launchBrowser(progress: ProgressCallback): Promise<Browser> {
  return launchBrowserWithRetry(resolveExecutablePath(), (d) => {
    if (d.step) progress({ step: d.step });
  });
}

/** Limita a max 20 descargas por minuto de forma global por instancia. */
class RateLimiter {
  private count = 0;
  private windowStart = Date.now();
  constructor(private readonly max: number) {}
  async throttle(): Promise<void> {
    const now = Date.now();
    if (now - this.windowStart >= 60_000) {
      this.count = 0;
      this.windowStart = now;
    }
    if (this.count >= this.max) {
      const wait = 60_000 - (now - this.windowStart);
      if (wait > 0) await delay(wait);
      this.count = 0;
      this.windowStart = Date.now();
    }
    this.count++;
  }
}

/**
 * Autentica vía tokenUrl y devuelve la página de gratis-vpfe lista para
 * interactuar (ya posicionada en /Document/Received o /Document/Sent con el filtro aplicado).
 */
/**
 * Llena From/To y hace clic en "Buscar" en la página YA autenticada de
 * gratis-vpfe (Document/Received o /Sent). Reutilizable para re-consultar
 * sub-rangos de fecha dentro de la MISMA sesión (sin reabrir el token), porque
 * `GetReceivedDocuments`/`GetSentDocuments` no pagina de verdad más allá de 150
 * filas — la única forma de traer más de 150 documentos es acotar el rango.
 */
/** La página navegó mientras se ejecutaba código en ella (el contexto de Puppeteer ya no existe). */
export const esContextoDestruido = (err: unknown) => /Execution context was destroyed|detached Frame|Cannot find context/i.test(err instanceof Error ? err.message : String(err));

export async function applyReceivedDateFilter(page: Page, from: string, to: string): Promise<void> {
  await page.evaluate((f: string, t: string) => {
    const $ = (window as any).$;
    const fromEl = document.getElementById("From") as HTMLInputElement | null;
    const toEl = document.getElementById("To") as HTMLInputElement | null;
    const rangeEl = document.getElementById("idDateRange") as HTMLInputElement | null;
    if (fromEl) { fromEl.value = f; if ($) $(fromEl).trigger("change"); }
    if (toEl) { toEl.value = t; if ($) $(toEl).trigger("change"); }
    if (rangeEl) { rangeEl.value = `${f} a ${t}`; }
  }, from, to);
  await delay(300);
  const navDone = page.waitForNavigation({ waitUntil: "networkidle2", timeout: 20_000 }).catch(() => null);
  // El clic en «Buscar» navega la página: si la navegación arranca antes de que evaluate devuelva, Puppeteer lanza
  // «Execution context was destroyed». Eso significa que el clic funcionó, no que falló.
  await page.evaluate(() => {
    const btn = Array.from(document.querySelectorAll("button")).find(
      (b) => (b.textContent || "").trim().toLowerCase().includes("buscar")
    );
    if (btn) btn.click();
  }).catch((err) => { if (!esContextoDestruido(err)) throw err; });
  await navDone;
  await delay(1500);
}

export async function authenticateAndNavigate(
  tokenUrl: string,
  from: string,
  to: string,
  progress: ProgressCallback,
  direction: "received" | "sent" = "received"
): Promise<{ browser: Browser; page: Page }> {
  progress({ step: "Iniciando navegador..." });
  const browser = await launchBrowser(progress);

  try {
    // ── Página de autenticación (catalogo-vpfe) ──────────────────────────
    // Con 1 solo intento, un crash puntual de Chromium justo tras el redirect
    // (sesión CDP cerrada -> "Protocol error Network.getCookies: Session
    // closed") tumbaba el job entero. El resto del scraper reintenta
    // (navigateWithRetry, launchBrowserWithRetry); este paso no lo hacía.
    let cookies: Awaited<ReturnType<Page["cookies"]>> = [];
    let lastAuthErr: Error | null = null;
    for (let attempt = 1; attempt <= 2; attempt++) {
      if (!browser.isConnected()) {
        throw lastAuthErr || new Error("El navegador se cerró inesperadamente antes de autenticar.");
      }
      let authPage: Page | null = null;
      try {
        authPage = await browser.newPage();
        await hardenPage(authPage);
        authPage.setDefaultTimeout(60_000);

        progress({ step: attempt === 1 ? "Autenticando con DIAN..." : `Reintentando autenticación (${attempt}/2)...` });
        await authPage.goto(tokenUrl, { waitUntil: "domcontentloaded" });

        // Esperar que el AuthToken redirija (hasta 45s: en Railway el redirect de
        // DIAN a veces tarda más que en local).
        const ts = Date.now();
        // Si la DIAN devuelve la pantalla de "Iniciar sesión / Selecciona una opción"
        // (token vencido, ya usado o de otra IP) y sigue igual varios segundos, no tiene
        // caso esperar los 45 s completos: cada segundo de espera retiene un cupo de
        // navegador (máx. 2) y hace esperar a los demás usuarios ("En cola...").
        let loginScreenSince = 0;
        while (Date.now() - ts < 45_000) {
          if (!/\/User\/AuthToken/i.test(authPage.url())) break;
          const onLoginScreen = await authPage.evaluate(() => {
            const t = (document.body ? document.body.innerText : "").toLowerCase();
            return t.includes("selecciona una opción para continuar") && (t.includes("representante legal") || t.includes("usuario autorizado"));
          }).catch(() => false);
          if (onLoginScreen) {
            if (!loginScreenSince) loginScreenSince = Date.now();
            if (Date.now() - loginScreenSince >= 10_000) break;
          } else {
            loginScreenSince = 0;
          }
          await delay(1000);
        }
        if (/\/User\/AuthToken/i.test(authPage.url())) {
          // Capturar qué devolvió realmente DIAN — clave para distinguir token
          // expirado / IP distinta / captcha / mantenimiento desde los logs.
          let diag = "";
          try {
            const title = await authPage.title();
            const bodyText = (await authPage.evaluate(
              () => (document.body ? document.body.innerText : "").replace(/\s+/g, " ").trim().slice(0, 400),
            )) || "";
            diag = ` [url=${authPage.url()} title="${title}" body="${bodyText}"]`;
          } catch { /* página ya cerrada / navegando */ }
          console.warn(`[dianRecibidos] AuthToken no redirigió.${diag}`);
          // Token vencido/inválido no mejora reintentando: se rompe el loop ya.
          throw Object.assign(new Error(`El token no redirigió — puede estar expirado, ya usado o generado desde otra IP.${diag}`), { noRetry: true });
        }
        await delay(2000);
        cookies = await authPage.cookies();
        lastAuthErr = null;
        break;
      } catch (err) {
        lastAuthErr = err as Error;
        try { await authPage?.close(); } catch { /* ya cerrada */ }
        if ((err as { noRetry?: boolean })?.noRetry || attempt >= 2) throw lastAuthErr;
        console.warn(`[dianRecibidos] Falló autenticación (intento ${attempt}/2): ${lastAuthErr.message}. Reintentando con página nueva.`);
        await delay(2000);
      }
    }

    // ── Página endurecida para gratis-vpfe ──────────────────────────────
    const page = await browser.newPage();
    await hardenPage(page);
    page.setDefaultTimeout(60_000);
    page.setDefaultNavigationTimeout(60_000);
    await page.setViewport({ width: 1440, height: 900 });
    if (cookies.length) await page.setCookie(...(cookies as Parameters<typeof page.setCookie>));

    progress({ step: "Navegando al portal DIAN..." });
    await page.goto("https://catalogo-vpfe.dian.gov.co/User/RedirectToBiller", {
      waitUntil: "networkidle2",
      timeout: 30_000,
    }).catch(() => {});
    await delay(2000);

    // ── Formulario de documentos recibidos / emitidos ────────────────────
    const docPath = direction === "sent" ? "Sent" : "Received";
    progress({ step: direction === "sent" ? "Abriendo Documentos Emitidos..." : "Abriendo Documentos Recibidos..." });
    await page.goto(`https://gratis-vpfe.dian.gov.co/Document/${docPath}`, {
      waitUntil: "networkidle2",
      timeout: 30_000,
    }).catch(() => {});
    await delay(2000);

    progress({ step: "Buscando documentos..." });
    await applyReceivedDateFilter(page, from, to);

    return { browser, page };
  } catch (err) {
    await closeBrowserSafely(browser).catch(() => undefined);
    throw err;
  }
}

/** Llama al endpoint DataTables paginando hasta obtener todos los registros */
export async function fetchDocumentList(page: Page, direction: "received" | "sent" = "received"): Promise<RecibidoDocument[]> {
  const endpoint = direction === "sent" ? "/Document/GetSentDocuments" : "/Document/GetReceivedDocuments";
  const PAGE_SIZE = 150; // límite real del servidor DIAN

  const fetchPage = async (start: number, length: number, draw: number): Promise<{ data: any[]; recordsTotal: number; recordsFiltered: number }> => {
    // Si la página aún estaba navegando (tras filtrar por fechas), se espera a que asiente y se reintenta
    for (let intento = 1; ; intento++) {
      try { return await fetchPageUna(start, length, draw); }
      catch (err) { if (!esContextoDestruido(err) || intento >= 3) throw err; await delay(2500); }
    }
  };
  const fetchPageUna = async (start: number, length: number, draw: number): Promise<{ data: any[]; recordsTotal: number; recordsFiltered: number }> => {
    return page.evaluate(async (params: string, url: string) => {
      const resp = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
          "X-Requested-With": "XMLHttpRequest",
        },
        body: params,
      });
      const json = await resp.json();
      return { data: json.data as any[], recordsTotal: json.recordsTotal as number, recordsFiltered: json.recordsFiltered as number };
    }, buildDtParams(start, length, draw, direction), endpoint);
  };

  // Primera página: primeros registros. NO confiamos en recordsFiltered/recordsTotal
  // para decidir cuándo parar: el servidor DIAN los reporta mal cuando hay más de
  // PAGE_SIZE documentos en el rango, lo que truncaba silenciosamente meses con
  // >150 documentos (se perdían los más antiguos del rango, al final del orden
  // DESC por fecha). Pero TAMPOCO podemos confiar en "la página vino llena
  // (==PAGE_SIZE) → sigo pidiendo": si el servidor ignora `start` y siempre
  // devuelve la MISMA primera página, eso deja el loop girando indefinidamente
  // con páginas idénticas. Criterio robusto: seguir mientras la página traiga
  // AL MENOS UNA fila nueva (por id, `DT_RowId`); si una página no aporta nada
  // nuevo, el servidor no está paginando de verdad y hay que parar ahí.
  const rowId = (row: any): string => row?.DT_RowId || row?.DT_RowData?.pkey || "";
  const first = await fetchPage(0, PAGE_SIZE, 1);
  const allRows: any[] = [];
  const seenIds = new Set<string>();
  for (const r of first.data || []) {
    const id = rowId(r);
    if (id && seenIds.has(id)) continue;
    if (id) seenIds.add(id);
    allRows.push(r);
  }
  console.log(`[dianRecibidos] página 1: ${allRows.length} fila(s)`);
  if (allRows.length === 0) return [];

  let draw = 2;
  let start = PAGE_SIZE;
  let lastPageFull = (first.data || []).length === PAGE_SIZE;
  const MAX_PAGES = 30; // salvaguarda: 30 * 150 = 4,500 documentos por mes
  while (lastPageFull && draw <= MAX_PAGES) {
    await new Promise<void>((r) => setTimeout(r, 400)); // pausa entre páginas
    const page_ = await fetchPage(start, PAGE_SIZE, draw);
    const batch = page_.data || [];
    lastPageFull = batch.length === PAGE_SIZE;
    let newCount = 0;
    for (const r of batch) {
      const id = rowId(r);
      if (id && seenIds.has(id)) continue;
      if (id) seenIds.add(id);
      allRows.push(r);
      newCount++;
    }
    console.log(`[dianRecibidos] página ${draw} (start=${start}): ${batch.length} fila(s), ${newCount} nueva(s)`);
    draw++;
    if (newCount === 0) break; // el servidor repitió la página: no pagina de verdad, paramos
    start += PAGE_SIZE;
  }

  const parseRow = (row: any): RecibidoDocument => {
    const txId: string = row.DT_RowId || row.DT_RowData?.pkey || "";
    const dateM = (row.docDate || "").match(/>([\d/]+)</);
    const senderM = (row.docReceiverName || row.docSenderName || "").match(/>([^<]+)</);
    const totalM = (row.docTotalAmount || "").match(/>([\s\S]+?)</);
    return {
      transactionId: txId,
      docNumber: row.docNumber || row.DT_RowSerie || "",
      docType: row.docTypeName || "",
      issueDate: dateM ? dateM[1] : (row.DT_RowDate || ""),
      senderName: senderM ? senderM[1].trim() : "",
      total: totalM ? totalM[1].trim() : "",
    };
  };

  return allRows.map(parseRow);
}

/** Descarga un XML y opcionalmente el PDF para un transactionId dado */
/** Total que la tabla dice tener ("… de 1.172 registros"); 0 si no lo muestra. */
async function catalogTotal(page: Page): Promise<number> {
  const text = await page.evaluate(() => document.querySelector("#tableDocuments_info, .dt-info, .dataTables_info")?.textContent || "");
  const m = text.match(/\s(?:de|of)\s+([\d.,]+)/i);
  return m ? Number(m[1].replace(/[.,]/g, "")) : 0;
}

/**
 * Recorre todas las páginas de la tabla del catálogo. Falla si no logra leer tantos documentos como
 * anuncia la tabla: una lista parcial pasaría por un mes completo sin que nadie lo note.
 */
export async function collectCatalogRows(page: Page, pageTimeoutMs = 30_000): Promise<Map<string, RecibidoDocument>> {
  // Menos páginas que recorrer (100 por página si la tabla lo permite).
  const select = await page.$("select[name='tableDocuments_length'], #tableDocuments_length select, .dt-length select");
  if (select) {
    await select.select("100");
    await delay(800);
    await page.waitForNetworkIdle({ idleTime: 1000, timeout: pageTimeoutMs }).catch(() => {});
  }

  const docs = new Map<string, RecibidoDocument>();
  for (let pageNum = 1; pageNum <= 500; pageNum++) {
    const rows = await page.evaluate(() => {
      const headers = Array.from(document.querySelectorAll("#tableDocuments thead th")).map((th) => (th as HTMLElement).innerText.trim().toLowerCase());
      // Sin funciones con nombre aquí dentro: con tsx (desarrollo) fallan en el navegador.
      const [date, prefix, number, type, sender, total] = [/^fecha$/, /prefijo/, /documento/, /^tipo/, /^emisor$/, /total/]
        .map((re) => headers.findIndex((h) => re.test(h)));
      return Array.from(document.querySelectorAll("#tableDocuments tbody tr")).map((tr) => {
        const cells = Array.from(tr.querySelectorAll("td")).map((td) => (td as HTMLElement).innerText.trim());
        return {
          transactionId: tr.querySelector(".download-document")?.getAttribute("data-id") || "",
          docNumber: cells[number] || "", // ya incluye el prefijo
          docType: cells[type] || "",
          issueDate: (cells[date] || "").replace(/-/g, "/"),
          senderName: cells[sender] || "",
          total: cells[total] || "",
        };
      });
    });
    for (const r of rows) if (r.transactionId) docs.set(r.transactionId, r);

    const hasNext = await page.evaluate(() => {
      const next = document.querySelector<HTMLElement>('button.dt-paging-button.next[aria-controls="tableDocuments"]');
      if (!next || next.classList.contains("disabled")) return false;
      next.click();
      return true;
    });
    if (!hasNext) break;
    // La página siguiente llega por AJAX: se espera a que aparezcan filas distintas, no un tiempo fijo.
    const changed = await page.waitForFunction(
      (seen: string[]) => Array.from(document.querySelectorAll("#tableDocuments tbody .download-document"))
        .some((el) => !seen.includes(el.getAttribute("data-id") || "")),
      { timeout: pageTimeoutMs },
      [...docs.keys()],
    ).then(() => true).catch(() => false);
    if (!changed) break;
  }

  const total = await catalogTotal(page);
  console.log(`[Catálogo DIAN] ${docs.size} de ${total || "?"} documento(s) leídos`);
  if (total > docs.size) {
    throw new Error(`La DIAN anuncia ${total} documentos y solo se pudieron leer ${docs.size}. Intenta de nuevo o usa el modo con listado.`);
  }
  return docs;
}

/**
 * Lista los recibidos desde el catálogo (catalogo-vpfe). Respaldo para las empresas cuyo listado de
 * gratis-vpfe sale vacío aunque sí tienen documentos; el `transactionId` es el CUFE, así que la
 * descarga sigue igual. Usa una página aparte para no sacar a `page` de gratis-vpfe.
 */
export async function fetchCatalogReceivedDocuments(page: Page, fromISO: string, toISO: string): Promise<RecibidoDocument[]> {
  const catalog = await page.browser().newPage();
  try {
    await hardenPage(catalog);
    catalog.setDefaultTimeout(60_000);
    await catalog.goto("https://catalogo-vpfe.dian.gov.co/Document/Received", { waitUntil: "networkidle2", timeout: 45_000 });
    await catalog.waitForSelector("#tableDocuments");

    // Escribir en el campo no aplica el rango: hay que fijarlo en el daterangepicker.
    const navDone = catalog.waitForNavigation({ waitUntil: "networkidle2", timeout: 20_000 }).catch(() => null);
    await catalog.evaluate((from: string, to: string) => {
      const $ = (window as any).jQuery;
      const input = $("#dashboard-report-range");
      const picker = input.data("daterangepicker");
      if (!picker) throw new Error("El catálogo de la DIAN no mostró el filtro de fechas.");
      picker.setStartDate(from);
      picker.setEndDate(to);
      input.trigger("apply.daterangepicker", picker);
      picker.callback?.(picker.startDate, picker.endDate);
      const btn = Array.from(document.querySelectorAll("button")).find((b) => /buscar/i.test(b.innerText));
      if (!btn) throw new Error("El catálogo de la DIAN no mostró el botón Buscar.");
      btn.click();
    }, fromISO.replace(/-/g, "/"), toISO.replace(/-/g, "/")).catch((err) => { if (!esContextoDestruido(err)) throw err; });
    await navDone;
    // La tabla se llena por AJAX después de cargar la página: se esperan las filas (si no llegan, el rango está vacío).
    await catalog.waitForSelector("#tableDocuments .download-document", { timeout: 30_000 }).catch(() => {});

    const docs = await collectCatalogRows(catalog);
    return [...docs.values()].filter((d) => !/application response|n[oó]mina/i.test(d.docType));
  } finally {
    await catalog.close().catch(() => {});
  }
}

export async function downloadXmlFile(
  page: Page,
  txId: string,
  docNumber: string,
  includePdf: boolean
): Promise<DownloadedFile[]> {
  const cookies = await page.cookies();
  const cookieHeader = cookies.map((c) => `${c.name}=${c.value}`).join("; ");
  const base = "https://gratis-vpfe.dian.gov.co";

  const xmlUrl = `${base}/Document/DownloadXml?transactionId=${txId}&type=2`;
  const safeName = docNumber.replace(/[^a-zA-Z0-9_\-]/g, "_");

  const xmlResp = await fetch(xmlUrl, {
    headers: { "User-Agent": UA, Cookie: cookieHeader },
  });
  if (!xmlResp.ok) {
    throw new Error(`XML ${docNumber}: HTTP ${xmlResp.status}`);
  }
  const xmlBuf = Buffer.from(await xmlResp.arrayBuffer());
  const files: DownloadedFile[] = [
    { name: `${safeName}.xml`, buffer: xmlBuf, mimeType: "application/xml" },
  ];

  if (includePdf) {
    const pdfUrl = `${base}/IoFacturo/Print/PrintStoragePdf?transactionId=${txId}&viewMode=attachment`;
    const pdfResp = await fetch(pdfUrl, {
      headers: { "User-Agent": UA, Cookie: cookieHeader },
    });
    if (pdfResp.ok) {
      const pdfBuf = Buffer.from(await pdfResp.arrayBuffer());
      if (pdfBuf[0] === 0x25 && pdfBuf[1] === 0x50) {
        files.push({ name: `${safeName}.pdf`, buffer: pdfBuf, mimeType: "application/pdf" });
      }
    }
  }

  return files;
}

/** Punto de entrada principal */
export async function downloadReceivedDocuments(opts: {
  tokenUrl: string;
  from: string;   // dd/mm/yyyy
  to: string;     // dd/mm/yyyy
  includePdf?: boolean;
  concurrency?: number;
  rateLimit?: number;  // max docs/min (default: 20)
  documentDirection?: "received" | "sent";
  progress?: ProgressCallback;
  isCancelled?: () => boolean;
}): Promise<{ files: DownloadedFile[]; docs: RecibidoDocument[] }> {
  const {
    tokenUrl,
    from,
    to,
    includePdf = false,
    concurrency = 3,
    rateLimit: maxPerMin = 20,
    progress = () => {},
    isCancelled = () => false,
  } = opts;

  let browser: Browser | null = null;
  try {
    const dir = opts.documentDirection ?? "received";
    const { browser: b, page } = await authenticateAndNavigate(tokenUrl, from, to, progress, dir);
    browser = b;

    progress({ step: "Listando documentos..." });
    const docs = await fetchDocumentList(page, dir);

    if (docs.length === 0) {
      return { files: [], docs: [] };
    }

    progress({ step: `Descargando ${docs.length} documentos...`, current: 0, total: docs.length, pct: 0 });

    const allFiles: DownloadedFile[] = [];
    let done = 0;
    const limiter = new RateLimiter(maxPerMin);

    // Descargas con concurrencia limitada y rate limiting
    const queue = [...docs];
    const workers = Array.from({ length: Math.min(concurrency, docs.length) }, async () => {
      while (queue.length > 0) {
        if (isCancelled()) return;
        const doc = queue.shift();
        if (!doc) break;
        if (!doc.transactionId) { done++; continue; }
        await limiter.throttle();
        if (isCancelled()) return;
        try {
          const downloaded = await downloadXmlFile(page, doc.transactionId, doc.docNumber, includePdf ?? false);
          allFiles.push(...downloaded);
        } catch (err) {
          console.warn(`[dianRecibidos] Error descargando ${doc.docNumber}:`, err);
        }
        done++;
        const pct = Math.round((done / docs.length) * 100);
        progress({ step: `Descargando... (${done}/${docs.length})`, current: done, total: docs.length, pct });
      }
    });
    await Promise.all(workers);

    return { files: allFiles, docs };
  } finally {
    if (browser) await closeBrowserSafely(browser).catch(() => undefined);
  }
}
