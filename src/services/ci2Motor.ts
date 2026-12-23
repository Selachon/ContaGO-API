/**
 * Motor de la herramienta "Causación Interfaces 2.0" (admin).
 *
 * A diferencia del motor Python/TS de `causacionInterfaces` (que parte de los
 * Excel de la DIAN + parametrización), éste parte de las facturas ya leídas del
 * XML y de las cuentas/retenciones que el usuario asignó a cada una. La lógica
 * de líneas (gasto, IVA, INC, otros, obsequios, retenciones, cuadre contra la
 * cuenta por pagar), el redondeo y el formato del archivo son los mismos que
 * `script_compras.py` para que la interfaz sea importable igual en Siigo.
 *
 * Modo "venta" (facturas emitidas): el tercero es el cliente, ingresos e IVA van
 * al crédito, las retenciones que nos practican al débito, y la contrapartida es
 * la cuenta por cobrar. El comprobante sale del prefijo de la factura (el
 * consecutivo es su número), no de un contador.
 */
import type { XmlCausacionItem } from "./siigoAccountingService.js";
import { COLUMNAS_SIIGO, COLUMNAS_INFORME, type FilaSiigo, type FilaInforme, type CeldaValor } from "./causacionInterfaces/types.js";
import { dividirEnPartes } from "./causacionInterfaces/compras.js";
import { extraerPrefijoConsecutivo } from "./causacionInterfaces/ventas.js";
import { separarNumeroExterno, type WoDocumento } from "./causacionInterfaces/worldOfficeWriter.js";
import { partirComprobantePyme } from "./causacionInterfaces/siigoPymeWriter.js";
import { abreviarTipoDocumento, limpiarCuenta, redondear, redondear4, toNumero } from "./causacionInterfaces/normalize.js";

/** Cuentas y retenciones efectivas de una factura (sugeridas + ediciones del usuario). */
export interface Ci2Asignacion {
  cuentaGasto: string;
  cuentaPorPagar: string;
  cuentaIngresoObsequios: string;
  cuentaOtrosImpuestos: string;
  cuentaDescuento: string;
  cuentaRecargo: string;
  /** Ventas: cuenta de cada impuesto extra (Bolsas, ICUI…) por nombre, y del INC sin fila en la tabla ("INC 8%"). */
  cuentasImpuestos?: Record<string, string>;
  centroCostos: string;
  tarifaRetefuente: number;
  tarifaReteica: number; // por mil
  tarifaReteiva: number;
  baseMinimaReteicaEspecial: number;
  /** Retenciones puestas a mano en la factura: se causan aunque la base no alcance la base mínima. */
  retForzadas?: string[];
  /** Cuenta de gasto por ítem (índice en `items`) cuando difiere de `cuentaGasto`. */
  cuentasItems?: Record<string, string>;
  /** Centro de costo por ítem (índice en `items`) cuando difiere de `centroCostos`. */
  centrosItems?: Record<string, string>;
  /** Retenciones por ítem (índice en `items`): lo que traiga un ítem reemplaza las de la factura (0 = sin esa retención). */
  retItems?: Record<string, Ci2RetencionItem>;
  /** World Office: contado/crédito y vencimiento (dd/mm/yyyy o yyyy-mm-dd) puestos a mano, y prefijo/número del documento del proveedor. */
  formaPago?: string;
  fechaVencimiento?: string;
  prefijoExterno?: string;
  numeroExterno?: string;
  /** Siigo Pyme: código de la forma de pago (catálogo de la empresa) y comprobante de la factura ("P-1") cuando no es el de su clase. */
  formaPagoCodigo?: string;
  comprobante?: string;
  /** Siigo Pyme: cómo se trata el IVA de la factura (descontable de compras, de servicios, asumido como gasto, o mayor valor en la cuenta que se elija). */
  tratamientoIva?: "compras" | "servicios" | "asumido" | "mayor";
  /** Siigo Pyme, IVA mayor valor esporádico: cuenta que el usuario elige en la factura para el IVA, sin depender de un impuesto creado. */
  cuentaIvaMayorValor?: string;
  /** Siigo Pyme: concepto que va a Siigo en cada línea (descripción de la secuencia); si falta se usa el sugerido. */
  concepto?: string;
  /** Siigo Pyme: cuenta de retención elegida (varias cuentas comparten tarifa). */
  cuentaRetefuente?: string;
  cuentaReteica?: string;
  cuentaReteiva?: string;
  /** Empresas que clasifican las compras: a dónde va la factura (decisión manual de cada una). */
  destino?: "inventario" | "gasto";
  /** Inventario: cuenta elegida para la base de cada tarifa de IVA ("0", "5", "19") cuando hay varias posibles. */
  cuentasInventario?: Record<string, string>;
  /** IVA mayor valor por rama: cuenta de IVA elegida a mano para una cuenta de gasto (código del gasto → código del IVA). */
  cuentasIvaRama?: Record<string, string>;
  /** Impoconsumo: cuenta elegida por tarifa ("8") cuando la tabla de impuestos trae varias con la misma tarifa. */
  cuentasInc?: Record<string, string>;
  /** Inventario: cuenta de IVA mayor valor elegida por tarifa ("5", "19") cuando hay varias posibles. */
  cuentasIvaMayor?: Record<string, string>;
}

export interface Ci2RetencionItem {
  tarifaRetefuente?: number;
  tarifaReteica?: number;
  tarifaReteiva?: number;
  cuentaRetefuente?: string;
  cuentaReteica?: string;
  cuentaReteiva?: string;
}

export interface Ci2FacturaInput {
  id: string;
  /** dd/mm/yyyy, como la espera Siigo. */
  fecha: string;
  documentType: string;
  isCreditNote: boolean;
  docNumber: string;
  nit: string;
  proveedor: string;
  items: XmlCausacionItem[];
  totalIva: number;
  /** Lo que traía el XML: "contado" | "credito" | "" y vencimiento yyyy-mm-dd. */
  formaPago?: string;
  fechaVencimiento?: string;
  asignacion: Ci2Asignacion;
}

export interface Ci2Impuesto {
  codigo: CeldaValor;
  cuenta: string;
  baseMinima: number;
}

/** Fila de la tabla maestra de impuestos tal como se guarda en la empresa. */
type FilaImpuesto = Record<string, unknown>;

import { categoriaDocumento } from "./tipoDocumento.js";
export { categoriaDocumento, type Ci2Categoria } from "./tipoDocumento.js";

/** Empresas cuyo IVA va siempre como mayor valor del gasto, en la cuenta de IVA de la misma rama de la cuenta de gasto elegida; el impoconsumo va a una cuenta fija. */
export interface Ci2IvaRama {
  cuentas: string[];
  inc: string;
}

/**
 * Cuenta de IVA mayor valor para una cuenta de gasto: ella misma si está en la lista; si no, la de la lista que comparte
 * sus 6 primeros dígitos (la rama: 51056301 Capacitación → 51056302 IVA Capacitación). Si hay varias, la de código más cercano.
 */
export function cuentaIvaDeRama(gasto: string, cuentas: string[]): string {
  const g = limpiarCuenta(gasto);
  if (!g) return "";
  if (cuentas.includes(g)) return g;
  const rama = cuentas.filter((c) => c.startsWith(g.slice(0, 6)));
  const dist = (c: string) => Math.abs(Number(c.padEnd(12, "0")) - Number(g.padEnd(12, "0")));
  return rama.sort((a, b) => dist(a) - dist(b))[0] ?? "";
}

/** Ventas (Siigo): la línea de ingreso lleva producto, acción y cantidad; todas las líneas el centro de costos; la cuenta por cobrar se cruza con la factura. */
export interface Ci2VentasDetalle {
  producto: string;
  accion: string;
  centro: string;
  cruce: boolean;
}

export interface Ci2Opciones {
  modo?: "compra" | "venta";
  /** Compras (documento soporte del Facturador): el consecutivo del comprobante es el número del propio documento, no un contador. */
  consecutivoDelDocumento?: boolean;
  ventasDetalle?: Ci2VentasDetalle;
  /** La descripción de cada línea es el concepto de la factura (FC<número> <qué se compró>, editable), con la etiqueta (RF, RTEICA, IVA19…) delante. */
  descripcionConcepto?: boolean;
  /** Cuentas que manejan vencimientos (cruce): su línea de cuenta por pagar/cobrar lleva prefijo, consecutivo, cuota y vencimiento del documento. */
  vencimientos?: Record<string, "proveedores" | "cartera">;
  ivaRama?: Ci2IvaRama;
  /** Siigo Pyme (compras): todas las facturas del mismo tipo de comprobante se causan en un solo comprobante (mismo consecutivo) en vez de uno por factura. */
  unSoloComprobante?: boolean;
  /** Compras para World Office: en vez de líneas contables se arma el contenido de sus dos archivos (producto + IVA + valor). */
  worldoffice?: boolean;
  /** Siigo Pyme (compras): el modelo general de movimiento contable; las líneas llevan los datos auxiliares que pide. */
  pyme?: { diasVencimiento: number; cuentaIvaAsumido: string; formasPago: { codigo: number; terceroNit?: string }[] };
  /** World Office (ventas): Tipo Documento fijo de la empresa; el consecutivo es el número de la factura. */
  tipoVentasWo?: string;
  /** World Office: producto de otros impuestos (impoconsumo y demás) de la empresa para el modo que se genera. */
  productosEspecialesWo?: { otros?: string; descuento?: string; recargo?: string };
  /** World Office: maestro de productos; cada ítem toma el de su tarifa de IVA. */
  productosWo?: { codigo: string; iva: number }[];
  /** Compras que se clasifican como inventario o gasto; en ambos casos el IVA es mayor valor (no hay IVA descontable). */
  inventario?: { base: Record<string, string[]>; ivaMayorValor: Record<string, string[]>; impuestos: Record<string, string> };
  /** Tipo de comprobante por clase de documento (FE, NC, DS, DEPOS…); FE y NC caen a los de la empresa si faltan. */
  tipoPorDocumento?: Record<string, string>;
  /** Ventas: autorretención sobre la base antes de impuestos de facturas y notas crédito. */
  autorretencion?: { habilitada: boolean; porcentaje: number; cuentaActivo: string; cuentaPasivo: string; codigoImpuesto?: string };
  impuestos: FilaImpuesto[];
  tipoCompras: string;
  tipoComprasNc: string;
  /** Consecutivo inicial por tipo de comprobante. */
  consecutivoInicial: Record<string, number>;
  /** Ventas: tipo de comprobante por prefijo de la factura (la nota crédito cae al de factura si no tiene el suyo). */
  tipoPorPrefijo?: { factura: Record<string, string>; notaCredito: Record<string, string> };
  /** Compras: cuentas que exigen Código producto y Cantidad producto en la interfaz Siigo (p. ej. DS con cuenta de inventario). Clave = código de cuenta (sin ceros iniciales), valor = { producto, cantidad, accion? }. */
  cuentasConProducto?: Record<string, { producto: string; cantidad: number; accion?: string }>;
}

export interface Ci2Resultado {
  salida: FilaSiigo[];
  partes: FilaSiigo[][];
  informe: FilaInforme[];
  /** World Office: documentos para los archivos de encabezados y movimientos. */
  wo?: WoDocumento[];
  advertencias: string[];
  /** Facturas que no se pudieron armar (no consumen consecutivo). */
  errores: { id: string; docNumber: string; proveedor: string; mensaje: string }[];
  /** Comprobante asignado a cada factura generada. */
  asignados: { id: string; tipo: string; consecutivo: number }[];
  /** Siguiente consecutivo por tipo, para recordar en la empresa. */
  siguientes: Record<string, number>;
  resumen: { documentos: number; notasCredito: number; lineas: number; partes: number };
}

class Ci2Error extends Error {}

/** Cuenta de inventario de la base de una tarifa: la elegida en la factura, o la única posible. "" si falta elegir. */
export function cuentaBaseInventario(as: Pick<Ci2Asignacion, "cuentasInventario">, posibles: string[], tarifa: string): string {
  const elegida = limpiarCuenta(as.cuentasInventario?.[tarifa] ?? "");
  if (elegida && (!posibles.length || posibles.includes(elegida))) return elegida;
  return posibles.length === 1 ? posibles[0] : "";
}

/** Cuenta de IVA mayor valor de una tarifa: la elegida, la única posible, o la de la misma rama que la cuenta de la base (mayor prefijo común, mínimo 4 dígitos y sin empate). */
export function cuentaIvaMayor(as: Pick<Ci2Asignacion, "cuentasIvaMayor">, posibles: string[], tarifa: string, cuentaBase: string): string {
  const elegida = limpiarCuenta(as.cuentasIvaMayor?.[tarifa] ?? "");
  if (elegida && (!posibles.length || posibles.includes(elegida))) return elegida;
  if (posibles.length === 1) return posibles[0];
  const base = limpiarCuenta(cuentaBase);
  if (!base) return "";
  const comun = (c: string) => { let n = 0; while (n < c.length && n < base.length && c[n] === base[n]) n++; return n; };
  const puntajes = posibles.map((c) => ({ c, n: comun(limpiarCuenta(c)) })).sort((x, y) => y.n - x.n);
  return puntajes.length > 1 && puntajes[0].n >= 4 && puntajes[0].n > puntajes[1].n ? puntajes[0].c : "";
}

const texto = (v: unknown) => (v === null || v === undefined ? "" : String(v));

/** Cuentas de IVA descontable de Siigo Pyme: 240802/240803 (plan estándar) o 240810, 240835 (compras) y 240815 (servicios) en planes con otra numeración. */
const PREFIJOS_IVA_COMPRAS = ["240802", "240810", "240835"];
const PREFIJOS_IVA_SERVICIOS = ["240803", "240815"];
/** `cuentaElegida`: Siigo Pyme tiene varias cuentas por tarifa; se usa la fila de la cuenta que se escogió en la factura. `prefijoCuenta`: solo filas cuya cuenta empiece así (IVA de compras o de servicios). */
function buscarImpuesto(impuestos: FilaImpuesto[], tipo: string, tarifa: number, columna = "Compras", cuentaElegida = "", prefijoCuenta: string | string[] = ""): Ci2Impuesto {
  const tipoU = tipo.toUpperCase().trim();
  const objetivo = redondear4(tarifa);
  const elegida = limpiarCuenta(cuentaElegida);
  const fila = impuestos.find((r) => {
    if (redondear4(toNumero(r["Tarifa"])) !== objetivo) return false;
    if (elegida && limpiarCuenta(r[columna]) !== elegida) return false;
    if (prefijoCuenta.length && ![prefijoCuenta].flat().some((p) => limpiarCuenta(r[columna]).startsWith(p))) return false;
    if (tipoU === "INC") return texto(r["Nombre"]).toUpperCase().includes("IMPOCONSUMO");
    return texto(r["Tipo de impuesto"]).toUpperCase().includes(tipoU);
  });
  if (!fila) throw new Ci2Error(`No se encontró el impuesto ${tipoU} con tarifa ${tarifa} en la tabla de impuestos de la empresa.`);
  // En ventas las notas crédito usan la columna de devoluciones si la tabla la tiene y la fila la llena.
  const cuenta = limpiarCuenta(fila[columna]) || (columna === "Devolución ventas" ? limpiarCuenta(fila["Ventas"]) : "");
  return { codigo: (fila["Código"] ?? "") as CeldaValor, cuenta, baseMinima: toNumero(fila["Base"]) };
}

function exigirCuenta(valor: string, campo: string, motivo: string): string {
  const c = limpiarCuenta(valor);
  if (c === "" || c === "0") throw new Ci2Error(`${motivo} Falta asignar "${campo}".`);
  return c;
}

/** Siigo Pyme: la etiqueta de una línea de retención se escribe completa en el concepto (RF → Rte Fte, RICA → Rte ICA, RIVA → Rte IVA). */
const etiquetaRetencion = (etiqueta: string) => etiqueta.replace(/^RF\b/, "Rte Fte").replace(/^RICA\b/, "Rte ICA").replace(/^RIVA\b/, "Rte IVA");
/** Clave estable del nombre de un impuesto (sirve como llave en Mongo). */
export const claveImpuesto = (nombre: string) => String(nombre ?? "").replace(/[.$]/g, "").trim();
const sumarNombre = (m: Map<string, number>, nombre: string, v: number) => m.set(claveImpuesto(nombre), (m.get(claveImpuesto(nombre)) ?? 0) + v);
/**
 * Descuento a nivel documento que realmente se causa. En las facturas con obsequios el descuento que trae
 * la DIAN es el IVA de los obsequios (el comprador no lo paga) y ya queda neteado con la línea de OBSEQUIO:
 * causarlo otra vez duplicaría ese valor.
 */
export function descuentoNeto(items: XmlCausacionItem[]): number {
  const ag = agregar(items);
  const obsequios = [...ag.obsequios.values()].reduce((x, y) => x + y, 0);
  const neto = ag.descuento - (obsequios > 0 ? obsequios : 0);
  return Math.abs(neto) <= 1 ? 0 : Math.max(neto, 0);
}

/** Nombres de los impuestos extra de la factura (sin el INC ya modelado por tarifa). */
export function nombresImpuestosExtra(items: XmlCausacionItem[]): string[] {
  return [...agregar(items).otros.keys()];
}

const sumar = (m: Map<number, number>, k: number, v: number) => m.set(k, (m.get(k) ?? 0) + v);

interface Agregados {
  baseGasto: number;
  /** Base por ítem (índice) para repartir el gasto entre cuentas. */
  basesItem: Map<number, number>;
  iva: Map<number, number>;
  inc: Map<number, number>;
  /** Impuestos extra por nombre (en compras se causan juntos en una sola cuenta). */
  otros: Map<string, number>;
  obsequios: Map<number, number>;
  descuento: number;
  recargo: number;
}

function agregar(items: XmlCausacionItem[]): Agregados {
  const a: Agregados = { baseGasto: 0, basesItem: new Map(), iva: new Map(), inc: new Map(), otros: new Map(), obsequios: new Map(), descuento: 0, recargo: 0 };
  for (const [idx, it] of items.entries()) {
    const extras = it.extraTaxes || [];
    if (it.isSurcharge) {
      for (const e of extras) {
        if (e.taxName === "Descuento") a.descuento += -e.amount;
        else if (e.taxName === "Recargo") a.recargo += e.amount;
      }
      continue;
    }
    if (it.isGift) {
      for (const e of extras) {
        if (e.taxName === "IVA Obsequio") sumar(a.obsequios, redondear4(e.percent), e.amount);
        else sumarNombre(a.otros, e.taxName, e.amount);
      }
      continue;
    }
    a.baseGasto += it.base;
    a.basesItem.set(idx, it.base);
    if (it.ivaPercent > 0) sumar(a.iva, redondear4(it.ivaPercent), (it.base * it.ivaPercent) / 100);
    if (it.incPercent > 0) sumar(a.inc, redondear4(it.incPercent), (it.base * it.incPercent) / 100);
    for (const e of extras) if (!(e.taxName === "INC" && it.incPercent > 0)) sumarNombre(a.otros, e.taxName, e.amount);
  }
  return a;
}

/** Arma las líneas e informe de UNA factura; lanza Ci2Error si falta algo. */
function armarFactura(f: Ci2FacturaInput, tipo: string, consecutivo: number, opts: Ci2Opciones) {
  const as = f.asignacion;
  const ag = agregar(f.items);
  const esNc = f.isCreditNote;
  const venta = opts.modo === "venta";
  const natBase: "D" | "C" = venta ? "C" : "D";
  // Retenciones: en compras las practicamos (pasivo, crédito); en ventas nos las practican (activo, débito).
  const natRet: "D" | "C" = venta ? "D" : "C";
  const contra = (n: "D" | "C"): "D" | "C" => (n === "D" ? "C" : "D");
  const colCuenta = venta ? (esNc && opts.impuestos.some((r) => "Devolución ventas" in r) ? "Devolución ventas" : "Ventas") : "Compras";
  const impuesto = (tipoImp: string, tarifa: number) => buscarImpuesto(opts.impuestos, tipoImp, tarifa, colCuenta);
  const tipoDocAbrev = esNc ? "NC" : abreviarTipoDocumento(f.documentType);
  const descripcion = `${tipoDocAbrev} ${f.docNumber} ${f.proveedor}`;
  const lineas: FilaSiigo[] = [];

  const pyme = !!opts.pyme && !venta;
  const numProveedor = Math.trunc(Number(separarNumeroExterno(f.docNumber).numero)) || 0;
  const ventaDet = venta ? opts.ventasDetalle : undefined;
  const crear = (cuenta: unknown, debito: number, credito: number, desc: string, codImp: CeldaValor = "", centro = "", baseRet?: number, meta?: FilaSiigo) => {
    // Siigo Pyme: la descripción siempre empieza por FC + número de la factura del proveedor, con la etiqueta (IVA19, RF…) si la hay.
    if (pyme) {
      // El concepto es el de la factura (editable); a las líneas de impuestos se les agrega la etiqueta (IVA19, RF…) tras el «FC<número>».
      const etiqueta = etiquetaRetencion(desc.replace(descripcion, "").trim());
      const concepto = (as.concepto || "").trim() || conceptoSugeridoPyme(f.docNumber, f.items, f.proveedor);
      const m = /^(FC\d+)\s*(.*)$/i.exec(concepto);
      desc = etiqueta ? (m ? `${m[1]} ${etiqueta} ${m[2]}` : `${etiqueta} ${concepto}`) : concepto;
    }
    if (opts.descripcionConcepto && !pyme) {
      const etiqueta = desc.replace(descripcion, "").trim().replace(/^RICA\b/, "RTEICA");
      const concepto = (as.concepto || "").trim() || conceptoSugeridoPyme(f.docNumber, f.items, f.proveedor);
      desc = etiqueta ? `${etiqueta} ${concepto}` : concepto;
    }
    const l: FilaSiigo = {};
    for (const c of COLUMNAS_SIIGO) l[c] = "";
    l["Tipo de comprobante"] = tipo;
    l["Consecutivo comprobante"] = consecutivo;
    l["Fecha de elaboración"] = f.fecha;
    l["Código cuenta contable"] = limpiarCuenta(cuenta);
    l["Identificación tercero"] = f.nit;
    l["Código impuesto"] = codImp;
    l["Descripción"] = desc.trim().slice(0, 50);
    l["Código centro/subcentro de costos"] = centro || ventaDet?.centro || "";
    l["Débito"] = debito;
    l["Crédito"] = credito;
    // Base de la retención: no es columna de Siigo, la usan los formatos que la piden (Syscafe).
    if (baseRet !== undefined) l["Base retención"] = redondear(baseRet);
    if (meta) Object.assign(l, meta);
    lineas.push(l);
  };
  const agregarLinea = (cuenta: unknown, valor: number, nat: "D" | "C", desc: string, codImp: CeldaValor = "", centro = "", baseRet?: number, meta?: FilaSiigo) => {
    const v = redondear(valor);
    if (v === 0) return;
    const debito = nat === "D" ? (esNc ? 0 : v) : esNc ? v : 0;
    const credito = nat === "D" ? (esNc ? v : 0) : esNc ? 0 : v;
    crear(cuenta, debito, credito, desc, codImp, centro, baseRet, meta);
  };

  // Cuenta que maneja vencimientos: su línea se cruza con el documento (prefijo y número de la factura, cuota 1 y fecha de vencimiento).
  const cruce = (cuenta: unknown): FilaSiigo | undefined => {
    if (!ventaDet?.cruce && !opts.vencimientos?.[limpiarCuenta(cuenta)]) return undefined;
    const doc = venta ? (() => { const x = extraerPrefijoConsecutivo(f.docNumber); return { prefijo: x.prefijo, numero: x.consecutivo }; })() : (() => { const x = separarNumeroExterno(f.docNumber); return { prefijo: x.prefijo, numero: x.numero }; })();
    return { "Prefijo": doc.prefijo, "Consecutivo": doc.numero, "No. cuota": 1, "Fecha vencimiento": aDdMmYyyy(as.fechaVencimiento || f.fechaVencimiento || "") || f.fecha };
  };

  const baseGasto = ag.baseGasto;
  const tarifasIva = [...ag.iva.keys()].sort((x, y) => y - x);
  const ivaTotal = tarifasIva.reduce((s, t) => s + redondear(ag.iva.get(t)!), 0);

  const clasifica = !venta && !esNc && !!opts.inventario;
  if (clasifica && as.destino !== "inventario" && as.destino !== "gasto") throw new Ci2Error("Marca si la factura va a inventario o a gasto.");
  const inventario = clasifica && as.destino === "inventario" ? opts.inventario! : null;
  const ivaMayorGasto = clasifica && as.destino === "gasto";
  const rama = !venta && !inventario && opts.ivaRama?.cuentas.length ? opts.ivaRama : null;
  const ivaDeRama = new Map<string, number>();
  const cuentaInv = (mapa: Record<string, string>, clave: string, que: string) => {
    // El nombre del impuesto llega como lo escribe el XML ("IC Porcentual"); se compara sin mayúsculas ni acentos.
    const norm = (x: string) => x.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toUpperCase();
    const k = Object.keys(mapa).find((x) => x === clave) ?? Object.keys(mapa).find((x) => norm(x) === norm(clave));
    const c = limpiarCuenta(k ? mapa[k] : "");
    if (!c || c === "0") throw new Ci2Error(`Falta la cuenta de inventario para ${que}. Configúrala en Parámetros → Inventario y gasto.`);
    return c;
  };

  const cuentasBase = new Map<string, string>();
  if (baseGasto > 0 && inventario) {
    // Inventario: la base va a la cuenta 14 de su tarifa de IVA.
    const porTarifa = new Map<number, number>();
    for (const [idx, base] of ag.basesItem) {
      const t = redondear4(f.items[idx].ivaPercent);
      porTarifa.set(t, (porTarifa.get(t) ?? 0) + base);
    }
    for (const [t, base] of [...porTarifa].sort((x, y) => y[0] - x[0])) {
      const clave = String(t > 0 ? t : 0);
      const que = t > 0 ? `la base con IVA ${t}%` : "la base no gravada";
      const posibles = inventario.base[clave] || [];
      const cuenta = cuentaBaseInventario(as, posibles, clave);
      cuentasBase.set(clave, cuenta);
      if (!cuenta) throw new Ci2Error(posibles.length ? `Elige la cuenta de inventario para ${que}.` : `Falta la cuenta de inventario para ${que}. Configúrala en Parámetros → Inventario y gasto.`);
      agregarLinea(cuenta, base, natBase, descripcion, "", as.centroCostos);
    }
  } else if (baseGasto > 0) {
    // Un renglón de gasto por cuenta distinta (en orden de aparición); los ítems sin cuenta propia van a la del proveedor.
    // Con IVA mayor valor, el IVA de cada ítem se suma a la cuenta de su gasto.
    const centroDe = (idx: number) => String(as.centrosItems?.[String(idx)] ?? "").trim() || as.centroCostos;
    const porCuenta = new Map<string, number>();
    // Siigo Pyme: cada línea de base lleva el IVA de sus ítems (porcentaje de la tarifa con más base y valor total).
    const ivaCuenta = new Map<string, { valor: number; tarifas: Map<number, number> }>();
    for (const [idx, base] of ag.basesItem) {
      const propia = limpiarCuenta(as.cuentasItems?.[String(idx)] ?? "");
      const cuenta = exigirCuenta(propia || as.cuentaGasto, venta ? "Cuenta de ingreso" : "Cuenta de gasto", venta ? "Hay base de ingreso." : "Hay base de gasto.");
      const iva = ivaMayorGasto ? (base * f.items[idx].ivaPercent) / 100 : 0;
      // Cada cuenta con cada centro de costo es un renglón aparte.
      const llave = `${cuenta}|${centroDe(idx)}`;
      porCuenta.set(llave, (porCuenta.get(llave) ?? 0) + base + iva);
      const g = ivaCuenta.get(llave) ?? { valor: 0, tarifas: new Map<number, number>() };
      g.valor += (base * f.items[idx].ivaPercent) / 100;
      g.tarifas.set(redondear4(f.items[idx].ivaPercent), (g.tarifas.get(redondear4(f.items[idx].ivaPercent)) ?? 0) + base);
      ivaCuenta.set(llave, g);
    }
    for (const [llave, base] of porCuenta) {
      const g = ivaCuenta.get(llave)!;
      const [cuenta, centroLinea] = llave.split("|");
      const pct = [...g.tarifas.entries()].filter(([t]) => t > 0).sort((x, y) => y[1] - x[1])[0]?.[0] ?? 0;
      // Siigo Pyme valida el IVA por ítem contra la cuenta de IVA del comprobante: los gastos van con el IVA de servicios (240803)
      // y el inventario con el de compras (240802). Si el tratamiento elegido no coincide, el IVA va solo en su línea, sin detalle por ítem.
      const esInventario = limpiarCuenta(cuenta).startsWith("14");
      const detalleIva = (as.tratamientoIva === "servicios" && !esInventario) || (as.tratamientoIva === "compras" && esInventario);
      // Ventas con producto: el ingreso sale con su producto, la acción (la nota crédito la invierte) y la cantidad.
      const accionVenta = esNc ? (ventaDet?.accion === "-" ? "+" : "-") : ventaDet?.accion;
      const productoForzado = opts.cuentasConProducto?.[limpiarCuenta(cuenta)];
      const meta: FilaSiigo | undefined = pyme ? { "Rol": "base", "IVA %": detalleIva ? pct : 0, "IVA valor": detalleIva ? redondear(g.valor) : 0, "Gravada": g.valor > 0 ? "S" : "N" } : ventaDet?.producto ? { "Código producto": ventaDet.producto, "Acción": accionVenta ?? "", "Cantidad producto": 1 } : productoForzado ? { "Código producto": productoForzado.producto, ...(productoForzado.accion != null ? { "Acción": productoForzado.accion } : {}), "Cantidad producto": productoForzado.cantidad } : undefined;
      agregarLinea(cuenta, base, natBase, descripcion, "", centroLinea, undefined, meta);
      if (rama && g.valor > 0) {
        const cuentaIva = limpiarCuenta(as.cuentasIvaRama?.[limpiarCuenta(cuenta)] ?? "") || cuentaIvaDeRama(cuenta, rama.cuentas);
        if (!cuentaIva) throw new Ci2Error(`No hay una cuenta de IVA mayor valor para la cuenta de gasto ${cuenta}: elige otra cuenta de gasto o agrega la de IVA en Parámetros.`);
        ivaDeRama.set(cuentaIva, (ivaDeRama.get(cuentaIva) ?? 0) + g.valor);
      }
    }
  }
  // El IVA va como mayor valor del gasto: una línea por cuenta de IVA de la rama de cada gasto.
  for (const [cuentaIva, valor] of ivaDeRama) agregarLinea(cuentaIva, valor, natBase, `IVA ${descripcion}`, "", as.centroCostos);
  for (const t of tarifasIva) {
    if (t <= 0 || ivaMayorGasto || rama) continue;
    if (inventario) {
      const posibles = inventario.ivaMayorValor[String(t)] || [];
      const cuenta = cuentaIvaMayor(as, posibles, String(t), cuentasBase.get(String(t)) ?? "");
      if (!cuenta) throw new Ci2Error(posibles.length ? `Elige la cuenta de IVA mayor valor al ${t}%.` : `Falta la cuenta de IVA mayor valor al ${t}%. Configúrala en Parámetros → Inventario y gasto.`);
      agregarLinea(cuenta, ag.iva.get(t)!, natBase, `IVA${t} ${descripcion}`);
      continue;
    }
    // Siigo Pyme: la base del IVA es la base de los ítems de esa tarifa, y la cuenta depende de cómo se trate el IVA de la factura.
    const baseTarifa = f.items.reduce((x, it, idx) => (redondear4(it.ivaPercent) === redondear4(t) ? x + (ag.basesItem.get(idx) ?? 0) : x), 0);
    if (pyme) {
      const trat = as.tratamientoIva;
      if (trat !== "compras" && trat !== "servicios" && trat !== "asumido" && trat !== "mayor") throw new Ci2Error("Elige cómo se trata el IVA de la factura (compras, servicios, asumido o mayor valor).");
      if (trat === "mayor") {
        agregarLinea(exigirCuenta(as.cuentaIvaMayorValor ?? "", "Cuenta de IVA mayor valor", "El IVA va como mayor valor."), ag.iva.get(t)!, natBase, `IVA${t} MAYOR VALOR ${descripcion}`, "", "", baseTarifa, { "Rol": "iva" });
        continue;
      }
      if (trat === "asumido") {
        agregarLinea(exigirCuenta(opts.pyme!.cuentaIvaAsumido, "Cuenta de IVA asumido", "El IVA va como asumido."), ag.iva.get(t)!, natBase, `IVA${t} ASUMIDO ${descripcion}`, "", "", baseTarifa, { "Rol": "iva" });
        continue;
      }
      const impP = buscarImpuesto(opts.impuestos, "IVA", t, colCuenta, "", trat === "compras" ? PREFIJOS_IVA_COMPRAS : PREFIJOS_IVA_SERVICIOS);
      agregarLinea(impP.cuenta, ag.iva.get(t)!, natBase, `IVA${t} ${descripcion}`, impP.codigo, "", baseTarifa, { "Rol": "iva" });
      continue;
    }
    const imp = impuesto("IVA", t);
    agregarLinea(imp.cuenta, ag.iva.get(t)!, natBase, `IVA${t} ${descripcion}`, imp.codigo);
  }
  for (const t of [...ag.inc.keys()].sort((x, y) => y - x)) {
    if (inventario) {
      agregarLinea(cuentaInv(inventario.impuestos, "INC", "el impoconsumo"), ag.inc.get(t)!, natBase, `IMPOCONSUMO ${descripcion}`);
      continue;
    }
    // Si la tabla no tiene el impoconsumo de esa tarifa, se pide su cuenta aparte ("INC 8%").
    const cuentaAparte = limpiarCuenta(as.cuentasImpuestos?.[`INC ${t}%`] ?? "");
    // Con varias cuentas de impoconsumo para la misma tarifa en la tabla, se usa la elegida en la factura (si ya no existe en la tabla, la primera).
    const elegidaInc = limpiarCuenta(as.cuentasInc?.[String(redondear4(t))] ?? "");
    const conElegida = () => { if (!elegidaInc) return null; try { return buscarImpuesto(opts.impuestos, "INC", t, colCuenta, elegidaInc); } catch { return null; } };
    const fija = rama ? limpiarCuenta(rama.inc) : "";
    const imp = cuentaAparte ? { cuenta: cuentaAparte, codigo: "" as CeldaValor, baseMinima: 0 } : fija ? { cuenta: fija, codigo: "" as CeldaValor, baseMinima: 0 } : conElegida() ?? impuesto("INC", t);
    agregarLinea(imp.cuenta, ag.inc.get(t)!, natBase, `IMPOCONSUMO ${descripcion}`, imp.codigo);
  }
  if (venta) {
    // Cada impuesto se declara en un formulario distinto: una línea y una cuenta por impuesto.
    for (const [nombre, valor] of ag.otros) {
      if (redondear(valor) === 0) continue;
      const cuenta = exigirCuenta(as.cuentasImpuestos?.[nombre] ?? "", `Cuenta de ${nombre}`, `Hay ${nombre}.`);
      agregarLinea(cuenta, valor, natBase, `${nombre} ${descripcion}`);
    }
  } else if (inventario) {
    // Inventario: cada impuesto (IBUA, ICUI…) a su propia cuenta 14.
    for (const [nombre, valor] of ag.otros) {
      if (redondear(valor) === 0) continue;
      agregarLinea(cuentaInv(inventario.impuestos, nombre, `el impuesto ${nombre}`), valor, natBase, `${nombre} ${descripcion}`);
    }
  } else {
    // Cada impuesto va a su cuenta si la empresa la fijó (se decide en la factura); los demás se juntan en la cuenta general de otros impuestos.
    let sinCuentaPropia = 0;
    for (const [nombre, valor] of ag.otros) {
      if (redondear(valor) === 0) continue;
      const propia = limpiarCuenta(as.cuentasImpuestos?.[nombre] ?? "");
      if (propia) agregarLinea(propia, valor, natBase, `${nombre} ${descripcion}`);
      else sinCuentaPropia += valor;
    }
    if (redondear(sinCuentaPropia) !== 0) {
      agregarLinea(exigirCuenta(as.cuentaOtrosImpuestos, "Cuenta de otros impuestos", "Hay otros impuestos."), sinCuentaPropia, natBase, `OTROS IMP ${descripcion}`);
    }
  }
  let ivaObsequios = 0;
  for (const t of [...ag.obsequios.keys()].sort((x, y) => y - x)) {
    const v = ag.obsequios.get(t)!;
    ivaObsequios += v;
    const imp = impuesto("IVA", t);
    agregarLinea(imp.cuenta, v, natBase, `IVA${t} OBSEQUIO ${descripcion}`, imp.codigo);
  }
  if (redondear(ivaObsequios) > 0) {
    agregarLinea(exigirCuenta(as.cuentaIngresoObsequios, "Cuenta de ingreso por obsequios", "Hay obsequios."), ivaObsequios, contra(natBase), `OBSEQUIO ${descripcion}`);
  }
  // Descuento y recargo son un ítem más de la factura: su cuenta se elige en el ítem (cuentasItems); si no, la general de la empresa.
  const cuentaSurcharge = (tipo: "Descuento" | "Recargo") => {
    for (const [idx, it] of f.items.entries()) {
      if (!it.isSurcharge || !(it.extraTaxes || []).some((e) => e.taxName === tipo && e.amount !== 0)) continue;
      const c = limpiarCuenta(as.cuentasItems?.[String(idx)] ?? "");
      if (c) return c;
    }
    return "";
  };
  if (redondear(ag.recargo) > 0) {
    agregarLinea(exigirCuenta(cuentaSurcharge("Recargo") || as.cuentaRecargo, "Cuenta de recargo", "Hay recargo a nivel documento."), ag.recargo, natBase, `RECARGO ${descripcion}`);
  }
  const descuento = descuentoNeto(f.items);
  if (redondear(descuento) > 0) {
    agregarLinea(exigirCuenta(cuentaSurcharge("Descuento") || as.cuentaDescuento, "Cuenta de descuento", "Hay descuento a nivel documento."), descuento, contra(natBase), `DESCUENTO ${descripcion}`);
  }

  // Retenciones (misma base y fórmulas que el motor actual).
  const forzada = (k: string) => !!as.retForzadas?.includes(k);
  let baseMinRf = 0, baseMinRica = 0, baseMinRiva = 0, rf = 0, rica = 0, riva = 0;
  const hayRetItems = Object.keys(as.retItems || {}).length > 0;
  if (hayRetItems) {
    // Retenciones por ítem: los ítems con la misma tarifa y cuenta de retención forman un grupo, y cada grupo es una línea.
    type Grupo = { tarifa: number; cuenta: string; base: number; iva: number; forzada: boolean };
    const grupos: Record<"rf" | "rica" | "riva", Map<string, Grupo>> = { rf: new Map(), rica: new Map(), riva: new Map() };
    const CAMPOS = { rf: ["tarifaRetefuente", "cuentaRetefuente"], rica: ["tarifaReteica", "cuentaReteica"], riva: ["tarifaReteiva", "cuentaReteiva"] } as const;
    for (const [idx, base] of ag.basesItem) {
      const propia = as.retItems?.[String(idx)] || {};
      const ivaItem = (base * f.items[idx].ivaPercent) / 100;
      for (const k of ["rf", "rica", "riva"] as const) {
        const [campoTarifa, campoCuenta] = CAMPOS[k];
        const deItem = (propia as any)[campoTarifa] !== undefined;
        const tarifa = Number(deItem ? (propia as any)[campoTarifa] : (as as any)[campoTarifa]) || 0;
        if (!(tarifa > 0)) continue;
        const cuenta = String((deItem ? (propia as any)[campoCuenta] : (as as any)[campoCuenta]) ?? "");
        const llave = `${tarifa}|${cuenta}`;
        const g = grupos[k].get(llave) ?? { tarifa, cuenta, base: 0, iva: 0, forzada: false };
        g.base += base;
        g.iva += ivaItem;
        g.forzada = g.forzada || deItem || forzada(campoTarifa);
        grupos[k].set(llave, g);
      }
    }
    for (const g of grupos.rf.values()) {
      const imp = buscarImpuesto(opts.impuestos, "RETEFUENTE", g.tarifa, colCuenta, pyme ? g.cuenta : "");
      baseMinRf = imp.baseMinima;
      if (g.forzada || g.base >= imp.baseMinima) {
        const v = (g.base * g.tarifa) / 100;
        rf += v;
        agregarLinea(imp.cuenta, v, natRet, `RF ${descripcion}`, imp.codigo, "", g.base);
      }
    }
    for (const g of grupos.rica.values()) {
      const imp = buscarImpuesto(opts.impuestos, "RETEICA", g.tarifa, colCuenta, pyme ? g.cuenta : "");
      baseMinRica = as.baseMinimaReteicaEspecial || imp.baseMinima;
      if (g.forzada || g.base >= baseMinRica) {
        const v = (g.base * g.tarifa) / 1000;
        rica += v;
        agregarLinea(imp.cuenta, v, natRet, `RICA ${descripcion}`, imp.codigo, "", g.base);
      }
    }
    for (const g of grupos.riva.values()) {
      if (!(g.iva > 0)) continue;
      const imp = buscarImpuesto(opts.impuestos, "RETEIVA", g.tarifa, colCuenta, pyme ? g.cuenta : "");
      baseMinRiva = imp.baseMinima;
      if (g.forzada || g.iva >= imp.baseMinima) {
        const v = (g.iva * g.tarifa) / 100;
        riva += v;
        agregarLinea(imp.cuenta, v, natRet, `RIVA ${descripcion}`, imp.codigo, "", g.iva, pyme ? { "Base ReteIVA": redondear(g.iva) } : undefined);
      }
    }
  } else {
  if (as.tarifaRetefuente > 0) {
    const imp = buscarImpuesto(opts.impuestos, "RETEFUENTE", as.tarifaRetefuente, colCuenta, pyme ? as.cuentaRetefuente ?? "" : "");
    baseMinRf = imp.baseMinima;
    if (forzada("tarifaRetefuente") || baseGasto >= baseMinRf) {
      rf = (baseGasto * as.tarifaRetefuente) / 100;
      agregarLinea(imp.cuenta, rf, natRet, `RF ${descripcion}`, imp.codigo, "", baseGasto);
    }
  }
  if (as.tarifaReteica > 0) {
    const imp = buscarImpuesto(opts.impuestos, "RETEICA", as.tarifaReteica, colCuenta, pyme ? as.cuentaReteica ?? "" : "");
    baseMinRica = as.baseMinimaReteicaEspecial || imp.baseMinima;
    if (forzada("tarifaReteica") || baseGasto >= baseMinRica) {
      rica = (baseGasto * as.tarifaReteica) / 1000;
      agregarLinea(imp.cuenta, rica, natRet, `RICA ${descripcion}`, imp.codigo, "", baseGasto);
    }
  }
  if (as.tarifaReteiva > 0 && ivaTotal > 0) {
    const imp = buscarImpuesto(opts.impuestos, "RETEIVA", as.tarifaReteiva, colCuenta, pyme ? as.cuentaReteiva ?? "" : "");
    baseMinRiva = imp.baseMinima;
    if (forzada("tarifaReteiva") || ivaTotal >= baseMinRiva) {
      riva = (ivaTotal * as.tarifaReteiva) / 100;
      agregarLinea(imp.cuenta, riva, natRet, `RIVA ${descripcion}`, imp.codigo, "", ivaTotal, pyme ? { "Base ReteIVA": redondear(ivaTotal) } : undefined);
    }
  }
  }

  // Autorretención (solo ventas, facturas y notas crédito): activo 1355 al débito y pasivo 2365 al crédito; la nota crédito invierte ambos.
  const auto = opts.autorretencion;
  const catDoc = categoriaDocumento(f.documentType, f.isCreditNote).clave;
  if (venta && auto?.habilitada && auto.porcentaje > 0 && (catDoc === "FE" || catDoc === "NC")) {
    const valor = redondear((baseGasto * auto.porcentaje) / 100);
    if (valor !== 0) {
      agregarLinea(exigirCuenta(auto.cuentaActivo, "Cuenta de activo de la autorretención", "Hay autorretención."), valor, "D", `AUTORRET ${descripcion}`, auto.codigoImpuesto || "");
      agregarLinea(exigirCuenta(auto.cuentaPasivo, "Cuenta de pasivo de la autorretención", "Hay autorretención."), valor, "C", `AUTORRET ${descripcion}`, auto.codigoImpuesto || "");
    }
  }

  // Cuadre contra la cuenta por pagar (forma de pago).
  let deb = 0, cre = 0;
  for (const l of lineas) { deb += toNumero(l["Débito"]); cre += toNumero(l["Crédito"]); }
  const dif = deb - cre;
  if (venta) {
    // Las líneas ya llevan el sentido de la nota crédito: la cuenta por cobrar es lo que falta para cuadrar.
    const cuenta = exigirCuenta(as.cuentaPorPagar, "Cuenta por cobrar", "Falta la contrapartida.");
    const v = redondear(Math.abs(dif));
    if (v !== 0) crear(cuenta, dif < 0 ? v : 0, dif < 0 ? 0 : v, descripcion, "", "", undefined, cruce(cuenta));
  } else {
    agregarLinea(exigirCuenta(as.cuentaPorPagar, "Cuenta por pagar / forma de pago", "Falta la contrapartida."), esNc ? dif * -1 : dif, "C", descripcion, "", pyme ? as.centroCostos : "", undefined, pyme ? { "Rol": "cxp" } : cruce(as.cuentaPorPagar));
  }

  const inf: FilaInforme = {};
  for (const c of COLUMNAS_INFORME) inf[c] = "";
  inf["Tipo documento"] = tipoDocAbrev;
  inf["Número factura"] = f.docNumber;
  inf["Fecha"] = f.fecha;
  inf["NIT proveedor"] = f.nit;
  inf["Proveedor"] = f.proveedor;
  inf["Base gasto"] = redondear(baseGasto);
  inf["IVA 19"] = redondear(ag.iva.get(19) ?? 0);
  inf["IVA 5"] = redondear(ag.iva.get(5) ?? 0);
  inf["IVA obsequios"] = redondear(ivaObsequios);
  inf["IVA total base ReteIVA"] = redondear(ivaTotal);
  inf["Tarifa retefuente"] = as.tarifaRetefuente;
  inf["Base mínima retefuente"] = redondear(baseMinRf);
  inf["Base usada retefuente"] = redondear(baseGasto);
  inf["Retefuente aplicada"] = redondear(rf);
  inf["Tarifa ReteICA"] = as.tarifaReteica;
  inf["Base mínima ReteICA"] = redondear(baseMinRica);
  inf["Base usada ReteICA"] = redondear(baseGasto);
  inf["ReteICA aplicada"] = redondear(rica);
  inf["Tarifa ReteIVA"] = as.tarifaReteiva;
  inf["Base mínima ReteIVA"] = redondear(baseMinRiva);
  inf["Base usada ReteIVA"] = redondear(ivaTotal);
  inf["ReteIVA aplicada"] = redondear(riva);
  inf["Total retenciones"] = redondear(rf) + redondear(rica) + redondear(riva);
  inf["Tipo comprobante Siigo"] = tipo;
  inf["Consecutivo Siigo"] = consecutivo;

  const aviso = Math.abs(ivaTotal + redondear(ivaObsequios) - f.totalIva) > 1
    ? `${descripcion}: IVA calculado ${ivaTotal + redondear(ivaObsequios)} difiere del IVA del documento ${f.totalIva}.`
    : "";
  return { lineas, inf, aviso };
}

const aDdMmYyyy = (v: string) => {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v || "");
  return m ? `${m[3]}/${m[2]}/${m[1]}` : v || "";
};

/** dd/mm/yyyy + días → dd/mm/yyyy. */
/** Siigo Pyme: concepto sugerido de la factura, «FC<número del proveedor> <qué se compró>». Máximo 50 caracteres. */
export function conceptoSugeridoPyme(docNumber: string, items: { description?: string; isGift?: boolean }[], proveedor: string): string {
  const numero = Math.trunc(Number(separarNumeroExterno(docNumber).numero)) || 0;
  const que = (items.find((i) => !i.isGift && String(i.description ?? "").trim())?.description || proveedor || "").replace(/\s+/g, " ").trim().toUpperCase();
  return `FC${numero} ${que}`.trim().slice(0, 50);
}

function sumarDias(ddmmyyyy: string, dias: number): string {
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(ddmmyyyy || "");
  if (!m) return ddmmyyyy;
  const d = new Date(Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]) + dias));
  return `${String(d.getUTCDate()).padStart(2, "0")}/${String(d.getUTCMonth() + 1).padStart(2, "0")}/${d.getUTCFullYear()}`;
}

/** World Office (compras): un renglón por producto y tarifa de IVA, con la base como valor; los impuestos los calcula el programa. */
function armarFacturaWo(f: Ci2FacturaInput, tipo: string, consecutivo: number, productos: { codigo: string; iva: number }[], venta?: { prefijo: string }, especiales: { otros?: string; descuento?: string; recargo?: string } = {}): { doc: WoDocumento; avisos: string[] } {
  const as = f.asignacion;
  const descripcion = `${abreviarTipoDocumento(f.documentType)} ${f.docNumber} ${f.proveedor}`;
  const grupos = new Map<string, { producto: string; iva: number; valor: number }>();
  for (const [idx, it] of f.items.entries()) {
    if (it.isGift || it.isSurcharge || !(it.base > 0)) continue;
    const iva = redondear4(it.ivaPercent / 100);
    // El producto sale de la tarifa de IVA del ítem, salvo que se haya fijado uno a mano.
    const producto = limpiarCuenta(as.cuentasItems?.[String(idx)] ?? "") || productos.find((p) => redondear4(p.iva) === iva)?.codigo || "";
    if (!producto) throw new Ci2Error(`No hay un producto de World Office para IVA ${redondear4(iva * 100)}% en el maestro de productos de ${venta ? "ventas" : "compras"}.`);
    const k = `${producto}|${iva}`;
    const g = grupos.get(k) ?? { producto, iva, valor: 0 };
    g.valor += it.base;
    grupos.set(k, g);
  }
  if (!grupos.size) throw new Ci2Error("La factura no tiene ítems con base para causar.");
  const avisos: string[] = [];
  const ag = agregar(f.items);
  // Impoconsumo y demás impuestos distintos al IVA, recargo y descuento a nivel documento: un renglón de su producto (IVA 0); el descuento va en negativo.
  const otros = redondear([...ag.inc.values(), ...ag.otros.values()].reduce((x, v) => x + v, 0));
  if (otros !== 0 && especiales.otros) grupos.set(`${especiales.otros}|0|otros`, { producto: especiales.otros, iva: 0, valor: otros });
  else if (ag.inc.size || ag.otros.size) avisos.push(`${descripcion}: trae impoconsumo u otros impuestos; configura el producto de otros impuestos en World Office o revísalos en el documento.`);
  const recargo = redondear(ag.recargo);
  if (recargo > 0 && especiales.recargo) grupos.set(`${especiales.recargo}|0|recargo`, { producto: especiales.recargo, iva: 0, valor: recargo });
  else if (recargo > 0) avisos.push(`${descripcion}: trae recargo a nivel documento; configura el producto de recargo en World Office o revísalo en el documento.`);
  const descuento = redondear(descuentoNeto(f.items));
  if (descuento > 0 && especiales.descuento) grupos.set(`${especiales.descuento}|0|descuento`, { producto: especiales.descuento, iva: 0, valor: -descuento });
  else if (descuento > 0) avisos.push(`${descripcion}: trae descuento a nivel documento; configura el producto de descuento en World Office o revísalo en el documento.`);
  // Los obsequios no se causan: su IVA queda neteado con el descuento que trae la DIAN (descuentoNeto), así que no cambian el total.
  const forma = String(as.formaPago || f.formaPago || "").toLowerCase();
  // Ventas: siempre de contado (World Office rechaza las de crédito al importar).
  const credito = !venta && forma === "credito";
  const emision = f.fecha;
  const venc = aDdMmYyyy(as.fechaVencimiento || f.fechaVencimiento || "");
  const ext = separarNumeroExterno(f.docNumber);
  const prefijoExterno = as.prefijoExterno !== undefined && as.prefijoExterno !== "" ? as.prefijoExterno : ext.prefijo;
  const numeroExterno = as.numeroExterno || ext.numero;
  return {
    avisos,
    doc: {
      encabezado: {
        tipo, numero: consecutivo, fecha: emision, terceroExterno: f.nit, prefijoExterno: venta ? "" : prefijoExterno, numeroExterno: venta ? "" : numeroExterno,
        ...(venta ? { prefijo: venta.prefijo } : {}),
        nota: descripcion.slice(0, 50), formaPago: credito ? "Credito" : "Contado",
      },
      // Contado, o crédito sin fecha de vencimiento legible: vence el mismo día de la emisión.
      vencimiento: credito && venc ? venc : emision,
      renglones: [...grupos.values()].map((g) => ({ producto: g.producto, iva: g.iva, valor: redondear(g.valor), centroCostos: as.centroCostos || "" })),
    },
  };
}

/** Genera la interfaz Siigo + informe de retenciones para las facturas indicadas, en el orden dado. */
export function generarInterfaz(facturas: Ci2FacturaInput[], opts: Ci2Opciones): Ci2Resultado {
  const salida: FilaSiigo[] = [];
  const informe: FilaInforme[] = [];
  const advertencias: string[] = [];
  const errores: Ci2Resultado["errores"] = [];
  const asignados: Ci2Resultado["asignados"] = [];
  const contador: Record<string, number> = { ...opts.consecutivoInicial };
  // Un solo comprobante: el consecutivo con el que se abrió cada tipo de comprobante.
  const unico = new Map<string, number>();
  const wo: WoDocumento[] = [];
  let notasCredito = 0;

  const venta = opts.modo === "venta";
  for (const f of facturas) {
    let tipo: string;
    let consecutivo: number;
    const cat = categoriaDocumento(f.documentType, f.isCreditNote);
    const porDocumento = (opts.tipoPorDocumento || {})[cat.clave] || "";
    if (venta) {
      // El comprobante sale del prefijo de la factura (o, en otros documentos, de su clase) y su consecutivo es el número del documento.
      const { prefijo, consecutivo: num } = extraerPrefijoConsecutivo(f.docNumber);
      const mapas = opts.tipoPorPrefijo || { factura: {}, notaCredito: {} };
      const esFacturaONc = cat.clave === "FE" || cat.clave === "NC";
      tipo = opts.worldoffice ? opts.tipoVentasWo || "" : (esFacturaONc ? (f.isCreditNote ? mapas.notaCredito[prefijo] : "") || mapas.factura[prefijo] : "") || porDocumento;
      consecutivo = num;
      if (!tipo) {
        errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: esFacturaONc ? `No hay tipo de comprobante para el prefijo "${prefijo}".` : `No hay tipo de comprobante para «${cat.etiqueta}».` });
        continue;
      }
      if (!(consecutivo > 0)) {
        errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: "No se pudo sacar el consecutivo del número de la factura." });
        continue;
      }
    } else {
      tipo = (opts.pyme && f.asignacion.comprobante?.trim().toUpperCase()) || porDocumento || (cat.clave === "NC" ? opts.tipoComprasNc : cat.clave === "FE" ? opts.tipoCompras : "");
      if (!tipo) {
        errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: `No hay tipo de comprobante para «${cat.etiqueta}».` });
        continue;
      }
      if (opts.pyme && !partirComprobantePyme(tipo)) {
        errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: `El comprobante «${tipo}» no sirve para Siigo Pyme: usa la letra y el código, por ejemplo P-1.` });
        continue;
      }
      consecutivo = opts.consecutivoDelDocumento ? extraerPrefijoConsecutivo(f.docNumber).consecutivo : opts.unSoloComprobante && unico.has(tipo) ? unico.get(tipo)! : contador[tipo] ?? 1;
      if (opts.consecutivoDelDocumento && !(consecutivo > 0)) {
        errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: "No se pudo sacar el consecutivo del número del documento." });
        continue;
      }
    }
    try {
      if (opts.worldoffice) {
        if (cat.clave !== "FE") throw new Ci2Error(`World Office solo admite facturas electrónicas por ahora («${cat.etiqueta}» no).`);
        const r = armarFacturaWo(f, tipo, consecutivo, opts.productosWo || [], venta ? { prefijo: extraerPrefijoConsecutivo(f.docNumber).prefijo } : undefined, opts.productosEspecialesWo);
        wo.push(r.doc);
        advertencias.push(...r.avisos);
        asignados.push({ id: f.id, tipo, consecutivo });
        if (!venta) contador[tipo] = consecutivo + 1;
        continue;
      }
      const r = armarFactura(f, tipo, consecutivo, opts);
      if (opts.pyme && !venta) {
        const codigo = String(f.asignacion.formaPagoCodigo ?? "").trim();
        if (!/^\d+$/.test(codigo)) throw new Ci2Error("Elige la forma de pago de la factura (catálogo de Siigo Pyme en Parámetros).");
        if (!/^\d+(\D+\d+)?$/.test(String(f.asignacion.centroCostos ?? "").trim())) throw new Ci2Error("Elige el centro de costo de la factura.");
        const doc = Math.trunc(Number(separarNumeroExterno(f.docNumber).numero)) || 0;
        const vence = sumarDias(f.fecha, opts.pyme.diasVencimiento);
        for (const l of r.lineas) Object.assign(l, { "Doc proveedor": doc, "Fecha doc proveedor": f.fecha, "Forma pago Pyme": Number(codigo), "Vence": vence, "Factura id": f.id });
        // Forma de pago con banco como tercero (tarjeta de crédito…): la deuda es con el banco, así que la línea por pagar va a su NIT.
        const terceroBanco = opts.pyme.formasPago.find((x) => String(x.codigo) === codigo)?.terceroNit;
        if (terceroBanco) for (const l of r.lineas) if (l["Rol"] === "cxp") l["Identificación tercero"] = terceroBanco;
      }
      salida.push(...r.lineas);
      informe.push(r.inf);
      if (r.aviso) advertencias.push(r.aviso);
      asignados.push({ id: f.id, tipo, consecutivo });
      if (!venta) { contador[tipo] = consecutivo + 1; if (opts.unSoloComprobante) unico.set(tipo, consecutivo); }
      if (f.isCreditNote) notasCredito += 1;
    } catch (e) {
      if (!(e instanceof Ci2Error)) throw e;
      errores.push({ id: f.id, docNumber: f.docNumber, proveedor: f.proveedor, mensaje: e.message });
    }
  }

  if (opts.worldoffice) {
    const siguientesWo: Record<string, number> = {};
    if (!venta) for (const a of asignados) siguientesWo[a.tipo] = contador[a.tipo];
    return {
      salida: [], partes: [], informe: [], wo, advertencias, errores, asignados, siguientes: siguientesWo,
      resumen: { documentos: asignados.length, notasCredito: 0, lineas: wo.reduce((n, d) => n + d.renglones.length, 0), partes: 1 },
    };
  }

  const balances = new Map<string, number>();
  for (const l of salida) {
    const k = `${l["Tipo de comprobante"]}-${l["Consecutivo comprobante"]}`;
    balances.set(k, (balances.get(k) ?? 0) + toNumero(l["Débito"]) - toNumero(l["Crédito"]));
  }
  const descuadrados = [...balances.entries()].filter(([, d]) => d !== 0);
  if (descuadrados.length) {
    advertencias.push(`Hay ${descuadrados.length} comprobante(s) descuadrado(s): ${descuadrados.slice(0, 10).map(([k, d]) => `${k} (dif. ${d})`).join(", ")}. Revisa antes de importar a Siigo.`);
  }

  const partes = dividirEnPartes(salida);
  const siguientes: Record<string, number> = {};
  if (!venta) for (const a of asignados) siguientes[a.tipo] = contador[a.tipo];
  return {
    salida, partes, informe, advertencias, errores, asignados, siguientes,
    resumen: { documentos: asignados.length, notasCredito, lineas: salida.length, partes: partes.length },
  };
}
