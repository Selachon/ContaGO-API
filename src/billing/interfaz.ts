import { ObjectId } from "mongodb";
import { getDb } from "../services/database.js";
import { createEmpresa, getEmpresaNit, getTabla, importarTabla, setTabla } from "../services/contabilizacionEmpresasService.js";
import { processXmlBatch } from "../services/siigoAccountingService.js";
import { ensureCi2Indexes, guardarFacturasTraidas, setComprobantesSiigo, tablaImpuestosDeSiigo, type Ci2Tipo } from "../services/ci2Store.js";
import { fetchSiigoParametrizacion, SiigoWebError } from "../services/siigoWebSyncService.js";
import { getCompany, isSandbox, type Actor } from "./companies.js";
import { getDocFile } from "./invoices.js";
import { getSupportDocFile } from "./supportDocuments.js";

/**
 * Interfaz contable del Facturador. Los documentos emitidos (facturas, notas crédito y documentos soporte) se llevan al mismo
 * modelo de Interfaces 2.0 («ci2») sin que la persona suba ningún XML: el XML sale de lo ya guardado de cada emisión.
 * Los documentos emitidos quedan para siempre; lo que se genera aquí (ci2Interfaces) caduca (ver DIAS_INTERFAZ_FACTURADOR).
 */

export const SERVICIO_CI2 = "contable-service";
const EMPRESAS = "contabilizacionEmpresas";
const docs = () => getDb().collection<any>("billingDocs");

/** Empresa de Interfaces ligada a una empresa del Facturador; se crea la primera vez (Siigo, sin sistema contable que elegir). */
export async function empresaInterfaz(a: Actor, companyId: string): Promise<string> {
  const c = await getCompany(a, companyId);
  const col = getDb().collection<any>(EMPRESAS);
  const hay = await col.findOne({ billingCompanyId: companyId }, { projection: { _id: 1 } });
  if (hay) return String(hay._id);
  const e = await createEmpresa(String(c.legalName || c.name || c.razonSocial || c.nit), String(c.nit), "error", SERVICIO_CI2, undefined, false, "siigo", undefined, "facturador");
  await col.updateOne({ _id: new ObjectId(e.id) }, { $set: { billingCompanyId: companyId } });
  return e.id;
}

const TIPO: Record<string, Ci2Tipo> = { invoice: "venta", creditNote: "venta", supportDocument: "soporte" };

/**
 * Lleva a Interfaces los documentos emitidos y aceptados que aún no están. Idempotente (por CUFE). En producción solo entran
 * los emitidos en producción; en el entorno de pruebas entran todos.
 */
export async function sincronizarEmisiones(a: Actor, companyId: string): Promise<{ empresaId: string; nuevos: number; revisados: number; sinArchivo: number }> {
  const empresaId = await empresaInterfaz(a, companyId);
  await ensureCi2Indexes();
  const filtro: any = { companyId, status: "emitida", "emission.accepted": true, type: { $in: Object.keys(TIPO) } };
  if (!isSandbox()) filtro.$or = [{ ambiente: "produccion" }, { ambiente: { $exists: false } }];
  const lista = await docs().find(filtro, { projection: { type: 1, "emission.fullNumber": 1 } }).sort({ createdAt: 1 }).toArray();
  let nuevos = 0, sinArchivo = 0;
  for (const d of lista) {
    const id = String(d._id), tipo = TIPO[d.type];
    const traer = d.type === "supportDocument" ? getSupportDocFile : getDocFile;
    const [xml, pdf] = await Promise.all([traer(a, companyId, id, "xml").catch(() => null), traer(a, companyId, id, "pdf").catch(() => null)]);
    if (!xml) { sinArchivo++; continue; }
    const nombre = String(d.emission?.fullNumber || id);
    const items = await processXmlBatch([{ name: `${nombre}.xml`, buffer: xml.data }, ...(pdf ? [{ name: `${nombre}.pdf`, buffer: pdf.data }] : [])]);
    nuevos += await guardarFacturasTraidas(empresaId, items.filter(i => i.ok && i.xml), tipo);
  }
  return { empresaId, nuevos, revisados: lista.length, sinArchivo };
}

/** Tabla de impuestos de la empresa (código de Siigo, tarifa y cuenta de cada impuesto): la lee y la guarda el módulo de interfaz. */
export async function leerImpuestos(a: Actor, companyId: string) {
  return getTabla(await empresaInterfaz(a, companyId), "impuestos");
}
export async function guardarImpuestos(a: Actor, companyId: string, tabla: unknown) {
  return setTabla(await empresaInterfaz(a, companyId), "impuestos", tabla);
}

/** Impuestos desde el Excel que se exporta de Siigo (hoja «Impuestos»), igual que en Interfaces 2.0. */
export async function importarImpuestosExcel(a: Actor, companyId: string, base64: string) {
  const data = String(base64 ?? "").replace(/^data:[^,]*,/, "");
  if (!data) throw new Error("Selecciona el Excel de impuestos de Siigo.");
  const buf = Buffer.from(data, "base64");
  if (!buf.length || buf.length > 8 * 1024 * 1024) throw new Error("El archivo está vacío o pesa demasiado.");
  try { return await importarTabla(await empresaInterfaz(a, companyId), "impuestos", buf); }
  catch (e: any) { throw new Error(`No se pudo leer el Excel: ${e?.message || "formato inválido"}`); }
}

/**
 * Impuestos y tipos de comprobante leídos directamente de Siigo con el correo y la contraseña de la persona. Se usan una sola
 * vez para iniciar sesión: no se guardan ni se registran.
 */
export async function traerParametrosSiigo(a: Actor, companyId: string, email: string, password: string) {
  if (!email || !password) throw new Error("Escribe el correo y la contraseña de Siigo.");
  const empresaId = await empresaInterfaz(a, companyId);
  let par;
  try { par = await fetchSiigoParametrizacion(email, password, { nit: await getEmpresaNit(empresaId) }); }
  catch (e) { throw new Error(e instanceof SiigoWebError ? e.message : "No se pudo consultar Siigo. Intenta de nuevo."); }
  const resultado: { impuestos?: number; comprobantes?: number; errores: string[] } = { errores: [] };
  if (par.impuestos) {
    try { resultado.impuestos = (await setTabla(empresaId, "impuestos", tablaImpuestosDeSiigo(par.impuestos))).rows.length; }
    catch (e: any) { resultado.errores.push(`Impuestos: ${e?.message || "error"}`); }
  } else if (par.impuestosError) resultado.errores.push(`Impuestos: ${par.impuestosError}`);
  if (par.comprobantes) resultado.comprobantes = (await setComprobantesSiigo(empresaId, par.comprobantes)).length;
  else if (par.comprobantesError) resultado.errores.push(`Tipos de comprobante: ${par.comprobantesError}`);
  return resultado;
}
