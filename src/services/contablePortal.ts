/** Cliente de ContaGO Contable para facturar las ventas del portal (clave de servicio propia; el navegador nunca habla con Contable). */
export class ContableError extends Error { constructor(m: string, public status = 502, public codigo?: string) { super(m); } }

async function llamar<T>(path: string, init: { method?: string; body?: unknown } = {}): Promise<T> {
  const key = process.env.CONTABLE_PORTAL_KEY;
  const base = (process.env.CONTABLE_API_URL || "").replace(/\/+$/, "");
  if (!key || !base) throw new ContableError("La facturación de ventas no está configurada.", 503);
  let res: Response;
  try {
    res = await fetch(`${base}/api/servicio/portal${path}`, {
      method: init.method || "GET",
      headers: { "x-service-key": key, ...(init.body !== undefined ? { "content-type": "application/json" } : {}) },
      body: init.body !== undefined ? JSON.stringify(init.body) : undefined,
      signal: AbortSignal.timeout(150_000),
    });
  } catch {
    throw new ContableError("No se pudo conectar con el software contable. La venta queda pendiente de facturar.", 502);
  }
  const data: any = await res.json().catch(() => ({}));
  if (!res.ok || data.ok === false) throw new ContableError(data.message || "Error del software contable", res.status >= 400 ? res.status : 502, data.codigo);
  return data as T;
}

export type VentaRef = { userId: string; toolId: string; paymentId: string };
export const ventaKey = (t: VentaRef) => `${t.userId}|${t.toolId}|${t.paymentId}`;
/** Una o varias ventas de un mismo cliente: un paquete se factura en una sola factura, una línea por herramienta. */
const ventasKey = (t: VentaRef | VentaRef[]) => (Array.isArray(t) ? t : [t]).map(ventaKey).join(",");
export const prepararVentaContable = (t: VentaRef | VentaRef[], doc?: { docType?: string; document?: string }) =>
  llamar<any>(`/preparar?venta=${encodeURIComponent(ventasKey(t))}${doc?.document ? `&docType=${encodeURIComponent(doc.docType || "")}&document=${encodeURIComponent(doc.document)}` : ""}`);
export const facturarVentaContable = (t: VentaRef | VentaRef[], cliente: unknown) => llamar<any>("/facturar", { method: "POST", body: { venta: ventasKey(t), cliente } });
/** Cuenta del cliente en el facturador (app.contago.com.co): se crea o actualiza con cada venta o renovación del paquete. */
export const habilitarFacturadorContable = (body: { email: string; nombre: string; venceEl: string | null; maxEmpresas: number; maxDocumentos: number | null; desde: string | null; empresas: { nit: string; nombre: string }[]; nuevoEnlace?: boolean }) =>
  llamar<{ ok: boolean; creado: boolean; vence: string | null; maxEmpresas: number | null; enlace?: string; empresas?: { nit: string; id?: number; nombre?: string; estado: string; motivo?: string }[] }>("/facturador", { method: "POST", body });
export const lugaresContable = () => llamar<any>("/lugares");

/** PDF de la factura de una venta (binario). */
export async function pdfContable(docId: string): Promise<{ data: Buffer; tipo: string }> {
  const key = process.env.CONTABLE_PORTAL_KEY;
  const base = (process.env.CONTABLE_API_URL || "").replace(/\/+$/, "");
  if (!key || !base) throw new ContableError("La facturación de ventas no está configurada.", 503);
  let res: Response;
  try { res = await fetch(`${base}/api/servicio/portal/pdf?doc=${encodeURIComponent(docId)}`, { headers: { "x-service-key": key }, signal: AbortSignal.timeout(60_000) }); }
  catch { throw new ContableError("No se pudo conectar con el software contable.", 502); }
  if (!res.ok) { const d: any = await res.json().catch(() => ({})); throw new ContableError(d.message || "No se pudo descargar el PDF.", res.status); }
  return { data: Buffer.from(await res.arrayBuffer()), tipo: res.headers.get("content-type") || "application/pdf" };
}
