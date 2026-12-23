/**
 * Almacén multiempresa (tenant) para la herramienta de Contabilización DIAN→Siigo.
 *
 * La parametrización de cada empresa (su contenido difiere por empresa y NUNCA
 * se comparte ni se hardcodea) se IMPORTA UNA VEZ desde Excel a nuestra base de
 * datos y a partir de ahí se EDITA en el portal (sin volver a cargar archivos):
 *   - Parametrización Compras  → tabla (hoja "Proveedores")
 *   - Parametrización Ventas   → tabla (hoja "Proveedores")
 *   - Tabla maestro impuestos  → tabla (primera hoja; mapea el plan de cuentas)
 *
 * La plantilla de terceros (.xlsm con macros/geografía) SÍ sigue por archivo,
 * porque no es una tabla editable.
 *
 * Al correr el motor, `materializarConfig` reconstruye .xlsx idénticos desde las
 * tablas de la BD para pasárselos al motor sin alterar su lógica.
 *
 * Metadatos y tablas viven en Mongo (`contabilizacionEmpresas`); la plantilla en
 * disco bajo CONTAGO_DATA_DIR/contabilizacion/empresas/<empresaId>/.
 */
import * as XLSX from "xlsx";
import { ObjectId } from "mongodb";
import JSZip from "jszip";
import fs from "fs";
import path from "path";
import { getDb } from "./database.js";
import { leerHoja, leerHojaConEncabezadoDinamico, escribirTabla, sanearTabla, type Tabla } from "./contabilizacionTablasIO.js";
import { limpiarNit } from "./contabilizacionDianTerceros.js";

const EMPRESAS = "contabilizacionEmpresas";

export type ObsequiosMode = "error" | "contabilizar";
/** Tablas de parametrización editables (viven en la BD). */
export type TablaSlot = "paramCompras" | "paramVentas" | "impuestos";

/** Hoja que debe leerse al importar / escribirse al materializar cada tabla. */
const SHEET_REQUERIDA: Record<TablaSlot, string | undefined> = {
  paramCompras: "Proveedores",
  paramVentas: "Proveedores",
  impuestos: undefined, // primera hoja (como pandas sheet_name=0)
};

const PLANTILLA_FILENAME = "Plantilla_Terceros_Siigo.xlsm";
const TABLA_SLOTS: TablaSlot[] = ["paramCompras", "paramVentas", "impuestos"];

/**
 * Columnas "de fábrica" para arrancar una empresa nueva sin necesidad de subir
 * un Excel primero, y para el botón de descarga de plantilla. Son exactamente
 * los nombres que el motor espera (o sus alias crudos que ya renombra solo:
 * en ventas, p.ej., "Cuenta_ingreso"/"Cuenta_por_cobrar"/"Cuenta_devolucion_ingreso").
 * Las columnas opcionales de diferenciación de IVA (ver COLUMNAS_TARIFA_IVA)
 * NO van aquí: son opt-in y solo se agregan al activar `cuentaGastoPorTarifaIva`.
 */
const PLANTILLA_COLUMNAS: Record<TablaSlot, string[]> = {
  paramCompras: [
    "NIT Emisor",
    "Proveedor",
    "Cuenta_gasto",
    "Cuenta_por_pagar",
    "Cuenta_otros_impuestos",
    "Cuenta_ingreso_obsequios",
    "Tarifa_retefuente",
    "Tarifa_reteica",
    "Tarifa_reteiva",
    "Base_minima_reteica_especial",
  ],
  paramVentas: [
    "NIT Receptor",
    "Proveedor",
    "Cuenta_ingreso",
    "Cuenta_por_cobrar",
    "Cuenta_otros_impuestos",
    "Cuenta_devolucion_ingreso",
    "Tarifa_retefuente",
    "Tarifa_reteica",
    "Tarifa_reteiva",
    "Base_minima_reteica_especial",
  ],
  impuestos: ["Código", "Tarifa", "Tipo de impuesto", "Nombre", "Compras", "Ventas", "Base"],
};

/** Tabla vacía (0 filas) con las columnas de fábrica del slot indicado. */
export function tablaPlantilla(slot: TablaSlot): Tabla {
  return {
    sheetName: SHEET_REQUERIDA[slot] || (slot === "impuestos" ? "Impuestos" : "Proveedores"),
    columns: [...PLANTILLA_COLUMNAS[slot]],
    rows: [],
  };
}

/**
 * Columnas opcionales de diferenciación de gasto por tarifa de IVA. El nombre
 * "de pantalla" (lo que ve y edita el usuario) es distinto del nombre técnico
 * que espera el motor (Cuenta_gasto_exenta/_5/_19/_otros): script_compras.py
 * las renombra al vuelo (mismo patrón que ya usa ventas con Cuenta_ingreso→
 * Cuenta_gasto). Van agrupadas justo después de "Cuenta_gasto" para que no se
 * confundan con ella ni queden sueltas al final de la tabla.
 */
const COLUMNAS_TARIFA_IVA = [
  "Cuenta Gasto Base Exenta",
  "Cuenta Gasto Base 5%",
  "Cuenta Gasto Base 19%",
  "Cuenta Gasto Base Otros Conceptos",
];

/**
 * Nombres usados antes de este cambio de UX (sep 2026): se migran solos.
 * Incluye tanto los nombres técnicos originales (Cuenta_gasto_19, etc.) como
 * el nombre intermedio "Cuenta Gasto Otros Impuestos" (se cambió porque se
 * confundía visualmente con la columna ya existente "Cuenta_otros_impuestos",
 * que es la cuenta del IMPUESTO de impoconsumo/bolsas, no la del gasto).
 */
const COLUMNAS_TARIFA_IVA_LEGACY: Record<string, string> = {
  Cuenta_gasto_exenta: "Cuenta Gasto Base Exenta",
  Cuenta_gasto_5: "Cuenta Gasto Base 5%",
  Cuenta_gasto_19: "Cuenta Gasto Base 19%",
  Cuenta_gasto_otros: "Cuenta Gasto Base Otros Conceptos",
  "Cuenta Gasto Otros Impuestos": "Cuenta Gasto Base Otros Conceptos",
};

/**
 * Agrega las 4 columnas de diferenciación de IVA a `tabla` (paramCompras) si
 * no las tiene ya, agrupadas justo después de "Cuenta_gasto", sin tocar el
 * resto de filas/valores. No son "libres": es el único punto donde se crean,
 * ligado a activar `cuentaGastoPorTarifaIva`. También migra en el sitio los
 * nombres técnicos antiguos (Cuenta_gasto_19, etc.) a los nuevos "de pantalla",
 * preservando lo que ya se haya diligenciado.
 */
function conColumnasTarifaIva(tabla: Tabla | undefined): Tabla {
  let base = tabla && tabla.columns?.length ? tabla : tablaPlantilla("paramCompras");

  // 1) Migra nombres técnicos antiguos a los nuevos "de pantalla" (preserva valores).
  const legacyPresente = Object.keys(COLUMNAS_TARIFA_IVA_LEGACY).some((c) => base.columns.includes(c));
  if (legacyPresente) {
    const columns = base.columns.map((c) => COLUMNAS_TARIFA_IVA_LEGACY[c] || c);
    const rows = base.rows.map((r) => {
      const nuevo: typeof r = {};
      for (const c of base.columns) nuevo[COLUMNAS_TARIFA_IVA_LEGACY[c] || c] = r[c];
      return nuevo;
    });
    base = { ...base, columns, rows };
  }

  // 2) Agrega en blanco las que todavía no existan.
  const faltantes = COLUMNAS_TARIFA_IVA.filter((c) => !base.columns.includes(c));
  const rows = faltantes.length
    ? base.rows.map((r) => {
        const nuevo = { ...r };
        for (const c of faltantes) if (!(c in nuevo)) nuevo[c] = "";
        return nuevo;
      })
    : base.rows;

  // 3) Reagrupa las 4 columnas justo después de "Cuenta_gasto" (en su orden
  //    canónico), sin importar dónde hayan quedado antes (p. ej. al final,
  //    si venían de una parametrización creada antes de este reordenamiento).
  const resto = base.columns.filter((c) => !COLUMNAS_TARIFA_IVA.includes(c));
  const idxGasto = resto.indexOf("Cuenta_gasto");
  const insertAt = idxGasto >= 0 ? idxGasto + 1 : resto.length;
  const columns = [...resto.slice(0, insertAt), ...COLUMNAS_TARIFA_IVA, ...resto.slice(insertAt)];

  return { ...base, columns, rows };
}

/**
 * Siembra la tabla de fábrica (en blanco) para una empresa que todavía no
 * tiene esa tabla (creada antes de que las empresas nuevas arrancaran con
 * columnas por defecto). Si la tabla ya existe (tiene columnas), no la toca.
 */
export async function iniciarTablaConPlantilla(empresaId: string, slot: TablaSlot): Promise<Tabla> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid });
  if (!doc) throw new Error("Empresa no encontrada.");
  const existente = doc.tables?.[slot] as Tabla | undefined;
  if (existente?.columns?.length) return existente;
  const tabla = tablaPlantilla(slot);
  await getDb()
    .collection<any>(EMPRESAS)
    .updateOne({ _id: oid }, { $set: { [`tables.${slot}`]: tabla, updatedAt: new Date() } });
  return tabla;
}

/** Tipos de comprobante de compras (parámetro inicial, normalmente estable). */
export interface Comprobantes {
  /** Tipo de comprobante para facturas de compra (p.ej. "CCOMP"). */
  tipoCompras: string;
  /** Tipo de comprobante para notas crédito de compra (p.ej. "NCOMP"). */
  tipoComprasNc: string;
}

/** Siguiente consecutivo recordado por tipo de comprobante (memoria). */
export type Consecutivos = Record<string, number>;

export interface CuentaPuc {
  codigo: string;
  nombre: string;
  /** Siigo Pyme: porcentaje de retención/impuesto que trae la cuenta en su plan de cuentas (%RETENCION). */
  tarifa?: number;
  /** Siigo Pyme: la cuenta exige centro de costo (columna C.COSTO del plan de cuentas). */
  centro?: boolean;
  /** Siigo: la cuenta maneja vencimientos (columna «Maneja vencimientos»): en proveedores o en cartera. Sus líneas llevan cruce. */
  venc?: "proveedores" | "cartera";
}

export interface PucResumen {
  cargado: boolean;
  cuentas: number;
}

export type SistemaContable = "siigo" | "syscafe" | "worldoffice" | "siigopyme";
const normSistema = (v: unknown): SistemaContable => (v === "syscafe" || v === "worldoffice" || v === "siigopyme" ? v : "siigo");

/** Parámetros de la empresa en World Office (solo si su sistema contable es World Office). */
export interface ConfigWorldOffice {
  /** Nombre de la empresa tal como está creada en World Office. */
  empresa: string;
  /** NIT de quien genera el documento dentro de la empresa (Tercero Interno). */
  terceroInterno: string;
  bodega: string;
  /** Tipo Documento de las facturas de venta (ej. FV). */
  tipoVentas: string;
  /** Código del producto al que va el impoconsumo y los demás impuestos distintos al IVA, en compras y en ventas. */
  productoOtrosImpuestos: string;
  productoOtrosImpuestosVentas: string;
  /** Productos del descuento y del recargo a nivel documento (el descuento va como renglón en negativo). */
  productoDescuento: string;
  productoDescuentoVentas: string;
  productoRecargo: string;
  productoRecargoVentas: string;
}
/** Parámetros de la empresa para la interfaz de Siigo Pyme (movimiento contable, modelo general). */
/** `terceroNit`: formas de pago en que la deuda queda con el banco (tarjeta de crédito…): la línea por pagar va a ese tercero y no al proveedor. */
export interface FormaPagoPyme { nombre: string; codigo: number; cuenta: string; terceroNit?: string }

export interface ConfigSiigoPyme {
  /** Código del vendedor que va en cada línea (0 si no se usa). */
  vendedor: number;
  /** Días entre la emisión y el vencimiento de la cuenta por pagar. */
  diasVencimiento: number;
  /** Catálogo de formas de pago: el usuario las elige por nombre; a la interfaz va el código y la cuenta por pagar es la que Siigo Pyme relaciona con cada una. */
  formasPago: FormaPagoPyme[];
  /** Cuenta del IVA que la empresa asume como gasto (no descontable). */
  cuentaIvaAsumido: string;
  /** Listado de centros de costo (y subcentro) para asignar a cada factura. */
  centros: { centro: number; subcentro: number; nombre: string }[];
  /** Comprobantes (letra-código, ej. "P-1", "L-8") entre los que se elige al causar; vacío = solo el de la empresa. */
  comprobantes: string[];
  /** Forma de pago (código) y centro ("centro/subcentro") que se asignan solos a toda factura que no traiga los suyos. */
  formaPagoDefecto?: number;
  centroDefecto?: string;
}
const entero = (v: unknown, def = 0) => {
  const n = Math.trunc(Number(String(v ?? "").replace(/\D/g, "")));
  return Number.isFinite(n) ? n : def;
};
const normPyme = (v: any): ConfigSiigoPyme => {
  const vistos = new Set<number>();
  const formasPago = (Array.isArray(v?.formasPago) ? v.formasPago : [])
    .map((f: any) => {
      const terceroNit = String(f?.terceroNit ?? "").replace(/\D/g, "");
      return { nombre: String(f?.nombre ?? "").trim(), codigo: entero(f?.codigo, -1), cuenta: String(f?.cuenta ?? "").replace(/\D/g, ""), ...(terceroNit ? { terceroNit } : {}) };
    })
    .filter((f: { nombre: string; codigo: number }) => f.nombre && f.codigo >= 0 && !vistos.has(f.codigo) && vistos.add(f.codigo));
  const comprobantes = [...new Set((Array.isArray(v?.comprobantes) ? v.comprobantes : String(v?.comprobantes ?? "").split(/[,\s;]+/)).map((c: unknown) => String(c ?? "").trim().toUpperCase()).filter((c: string) => /^[A-Z]-\d+$/.test(c)))] as string[];
  const fp = entero(v?.formaPagoDefecto, -1);
  const formaPagoDefecto = formasPago.some((f: { codigo: number }) => f.codigo === fp) ? fp : undefined;
  const centroDefecto = /^\d+\/\d+$/.test(String(v?.centroDefecto ?? "").trim()) ? String(v.centroDefecto).trim() : "";
  const centros = (Array.isArray(v?.centros) ? v.centros : [])
    .map((c: any) => ({ centro: entero(c?.centro), subcentro: entero(c?.subcentro), nombre: String(c?.nombre ?? "").trim() }))
    .filter((c: { centro: number }) => c.centro > 0);
  return { vendedor: entero(v?.vendedor), diasVencimiento: v?.diasVencimiento === undefined ? 30 : entero(v.diasVencimiento, 30), formasPago, cuentaIvaAsumido: String(v?.cuentaIvaAsumido ?? "521570").replace(/\D/g, ""), centros, comprobantes, ...(formaPagoDefecto !== undefined ? { formaPagoDefecto } : {}), ...(centroDefecto ? { centroDefecto } : {}) };
};

const normWo = (v: any): ConfigWorldOffice => ({
  empresa: String(v?.empresa ?? "").trim(),
  terceroInterno: String(v?.terceroInterno ?? "").replace(/\D/g, ""),
  bodega: String(v?.bodega ?? "").trim(),
  tipoVentas: String(v?.tipoVentas ?? "").trim(),
  productoOtrosImpuestos: String(v?.productoOtrosImpuestos ?? "").trim(),
  productoOtrosImpuestosVentas: String(v?.productoOtrosImpuestosVentas ?? "").trim(),
  productoDescuento: String(v?.productoDescuento ?? "").trim(),
  productoDescuentoVentas: String(v?.productoDescuentoVentas ?? "").trim(),
  productoRecargo: String(v?.productoRecargo ?? "").trim(),
  productoRecargoVentas: String(v?.productoRecargoVentas ?? "").trim(),
});

export interface EmpresaPublic {
  id: string;
  nombre: string;
  nit: string;
  obsequiosMode: ObsequiosMode;
  /**
   * Flag explícito por empresa (NO se infiere de columnas de la tabla): activa,
   * en compras, la diferenciación de cuenta de gasto por tarifa de IVA
   * (Cuenta_gasto_exenta/_5/_19/_otros) y el "mayor valor del gasto" cuando la
   * cuenta resuelta es de clase 5. Default false para no afectar a nadie más.
   */
  cuentaGastoPorTarifaIva: boolean;
  /** Programa contable al que va dirigida la interfaz que genera Causación Interfaces 2.0. */
  sistemaContable: SistemaContable;
  worldOffice: ConfigWorldOffice;
  siigoPyme: ConfigSiigoPyme;
  /** Compras clasificadas como inventario o gasto por factura (ver ConfigInventario). */
  clasificarCompras: boolean;
  /** Último balance de prueba por tercero aplicado a los proveedores (fecha y cuántos proveedores traía), o null. */
  balanceTercero: { fecha: string; proveedores: number } | null;
  comprobantes: Comprobantes;
  /** Siguiente consecutivo recordado por tipo de comprobante. */
  consecutivos: Consecutivos;
  /** Qué tablas ya fueron importadas, con su conteo de filas. */
  tablas: Record<TablaSlot, { cargada: boolean; filas: number; columnas: number }>;
  /** True si la plantilla de terceros (.xlsm) está cargada. */
  plantillaTerceros: boolean;
  /** PUC propio de la empresa para ayudar a seleccionar cuentas. */
  puc: PucResumen;
  /** True si tiene las 3 tablas mínimas para compras/ventas. */
  listaParaContabilizar: boolean;
  /** El consecutivo del comprobante sale del número del documento (DS); no se le pide al usuario. */
  consecutivoDelDocumento: boolean;
}

export interface ConfigEmpresa {
  id: string;
  nombre: string;
  nit: string;
  obsequiosMode: ObsequiosMode;
  cuentaGastoPorTarifaIva: boolean;
  comprobantes: Comprobantes;
  consecutivos: Consecutivos;
  /** Rutas absolutas a .xlsx materializados / archivo de plantilla. */
  paramCompras?: string;
  paramVentas?: string;
  impuestos?: string;
  plantillaTerceros?: string;
}

function normComprobantes(c: any): Comprobantes {
  return {
    tipoCompras: String(c?.tipoCompras ?? "").trim(),
    tipoComprasNc: String(c?.tipoComprasNc ?? "").trim(),
  };
}

/** Raíz de datos persistentes. En Railway conviene montar un volumen aquí. */
export function dataRoot(): string {
  return process.env.CONTAGO_DATA_DIR || path.join(process.cwd(), "data");
}

function empresaDir(empresaId: string): string {
  return path.join(dataRoot(), "contabilizacion", "empresas", empresaId);
}

function normalizeNit(value: unknown): string {
  return String(value ?? "").split("-")[0].replace(/\D/g, "");
}

function toObjectId(id: string): ObjectId | null {
  try {
    return new ObjectId(id);
  } catch {
    return null;
  }
}

function resumenTablas(doc: any): EmpresaPublic["tablas"] {
  const t = doc.tables || {};
  const uno = (slot: TablaSlot) => {
    const tab = t[slot] as Tabla | undefined;
    return {
      // "cargada" = tiene datos usables (filas), no solo columnas: las tablas
      // ahora arrancan con columnas de fábrica pero 0 filas (ver tablaPlantilla),
      // y eso NO debe leerse como "parametrización completa".
      cargada: !!tab && Array.isArray(tab.rows) && tab.rows.length > 0,
      filas: tab?.rows?.length || 0,
      columnas: tab?.columns?.length || 0,
    };
  };
  return { paramCompras: uno("paramCompras"), paramVentas: uno("paramVentas"), impuestos: uno("impuestos") };
}

function toPublic(doc: any): EmpresaPublic {
  const tablas = resumenTablas(doc);
  return {
    id: doc._id.toString(),
    nombre: doc.nombre,
    nit: doc.nit || "",
    obsequiosMode: doc.obsequiosMode === "contabilizar" ? "contabilizar" : "error",
    cuentaGastoPorTarifaIva: !!doc.cuentaGastoPorTarifaIva,
    sistemaContable: normSistema(doc.sistemaContable),
    worldOffice: normWo(doc.worldOffice),
    siigoPyme: normPyme(doc.siigoPyme),
    clasificarCompras: !!doc.inventario?.activo,
    balanceTercero: doc.ci2BalanceTercero?.fecha ? { fecha: String(doc.ci2BalanceTercero.fecha), proveedores: Number(doc.ci2BalanceTercero.proveedores) || 0 } : null,
    comprobantes: normComprobantes(doc.comprobantes),
    consecutivos: (doc.consecutivos && typeof doc.consecutivos === "object" ? doc.consecutivos : {}) as Consecutivos,
    tablas,
    plantillaTerceros: !!doc.files?.plantillaTerceros,
    puc: {
      cargado: Array.isArray(doc.puc?.cuentas) && doc.puc.cuentas.length > 0,
      cuentas: Array.isArray(doc.puc?.cuentas) ? doc.puc.cuentas.length : 0,
    },
    listaParaContabilizar: tablas.paramCompras.cargada && tablas.paramVentas.cargada && tablas.impuestos.cargada,
    consecutivoDelDocumento: !!doc.ci2ConsecutivoDelDocumento,
  };
}

/** Empresas visibles para un usuario (las que posee o le comparten). Admin ve todas. */
// Cada usuario ve solo sus empresas (propias o compartidas), también el administrador.
// `herramienta`: un id = solo las empresas propias de esa herramienta (ej. Interfaces Integral Odonto); null = solo las de uso general (sin herramienta); sin indicar = todas.
export async function listEmpresasForUser(userId: string, _isAdmin?: boolean, herramienta?: string | null): Promise<EmpresaPublic[]> {
  const filter: any = { $or: [{ ownerUserId: userId }, { sharedWith: userId }] };
  if (typeof herramienta === "string") filter.herramienta = herramienta;
  else if (herramienta === null) filter.herramienta = { $exists: false };
  const docs = await getDb().collection<any>(EMPRESAS).find(filter).sort({ nombre: 1 }).toArray();
  return docs.map(toPublic);
}

/** NIT normalizado (solo dígitos) de la empresa. "" si no existe. */
export async function getSistemaContable(empresaId: string): Promise<SistemaContable> {
  const oid = toObjectId(empresaId);
  if (!oid) return "siigo";
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { sistemaContable: 1 } });
  return normSistema(doc?.sistemaContable);
}

/**
 * Compras clasificadas por factura como inventario o gasto (Siigo): el inventario va a cuentas 14 según la tarifa de IVA,
 * el IVA va como mayor valor (de la cuenta 14 de IVA, o de la misma cuenta del gasto).
 */
export interface ConfigInventario {
  activo: boolean;
  /** Cuentas de inventario que admite cada tarifa de IVA de la base: "0" (no gravado), "5", "19". Puede haber varias por tarifa. */
  base: Record<string, string[]>;
  /** Cuentas de IVA mayor valor del inventario que admite cada tarifa: "5", "19". Puede haber varias por tarifa. */
  ivaMayorValor: Record<string, string[]>;
  /** Cuenta de inventario de los otros impuestos por nombre (IBUA, ICUI, INC…). */
  impuestos: Record<string, string>;
}
const mapaCuentas = (v: any): Record<string, string> => {
  const out: Record<string, string> = {};
  for (const [k, c] of Object.entries(v && typeof v === "object" ? v : {})) {
    const clave = String(k).replace(/[.$]/g, "").trim();
    const cuenta = String(c ?? "").trim();
    if (clave && cuenta) out[clave] = cuenta;
  }
  return out;
};
const listasCuentas = (v: any): Record<string, string[]> => {
  const out: Record<string, string[]> = {};
  for (const [k, c] of Object.entries(v && typeof v === "object" ? v : {})) {
    const lista = [...new Set((Array.isArray(c) ? c : [c]).map((x) => String(x ?? "").trim()).filter(Boolean))];
    const clave = String(k).replace(/[.$]/g, "").trim();
    if (clave && lista.length) out[clave] = lista;
  }
  return out;
};
const normInventario = (v: any): ConfigInventario => ({
  activo: !!v?.activo,
  base: listasCuentas(v?.base),
  ivaMayorValor: listasCuentas(v?.ivaMayorValor),
  impuestos: mapaCuentas(v?.impuestos),
});

export async function getConfigInventario(empresaId: string): Promise<ConfigInventario> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { inventario: 1 } }) : null;
  return normInventario(doc?.inventario);
}

export async function setConfigInventario(empresaId: string, cfg: unknown): Promise<ConfigInventario> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const limpio = normInventario(cfg);
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { inventario: limpio, updatedAt: new Date() } });
  return limpio;
}

/** Producto del maestro de World Office: su descripción debe coincidir con la creada en el programa. */
export interface ProductoWo {
  codigo: string;
  descripcion: string;
  /** Tarifa de IVA en fracción (0, 0.05, 0.19) a la que se asigna automáticamente. */
  iva: number;
}

/** Maestro con el que arranca toda empresa de World Office. */
export const PRODUCTOS_WO_BASE: ProductoWo[] = [
  { codigo: "62", descripcion: "COMPRAS NO GRAVADAS", iva: 0 },
  { codigo: "620501", descripcion: "COMPRAS GRAVADAS AL 19%", iva: 0.19 },
  { codigo: "0018", descripcion: "COMPRAS GRAVADAS AL 5%", iva: 0.05 },
];

/** Compras y ventas tienen maestros independientes: los productos de ventas arrancan vacíos (los códigos los define cada empresa). */
const campoProductosWo = (modo: "compras" | "ventas") => (modo === "ventas" ? "productosWoVentas" : "productosWo");

export async function getProductosWo(empresaId: string, modo: "compras" | "ventas" = "compras"): Promise<ProductoWo[]> {
  const oid = toObjectId(empresaId);
  const campo = campoProductosWo(modo);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { [campo]: 1 } }) : null;
  return Array.isArray(doc?.[campo]) ? doc[campo] : modo === "ventas" ? [] : PRODUCTOS_WO_BASE;
}

export async function setProductosWo(empresaId: string, productos: unknown, modo: "compras" | "ventas" = "compras"): Promise<ProductoWo[]> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  if (!Array.isArray(productos)) throw new Error("Lista de productos inválida.");
  const limpio: ProductoWo[] = [];
  for (const p of productos as any[]) {
    const codigo = String(p?.codigo ?? "").trim();
    const descripcion = String(p?.descripcion ?? "").trim();
    if (!codigo && !descripcion) continue;
    if (!codigo || !descripcion) throw new Error("Cada producto necesita código y descripción.");
    const iva = Number(String(p?.iva ?? 0).replace(",", "."));
    if (!Number.isFinite(iva) || iva < 0 || iva >= 1) throw new Error(`IVA inválido en el producto ${codigo}: use una fracción (0, 0.05, 0.19).`);
    if (limpio.some((x) => x.codigo === codigo)) throw new Error(`El producto ${codigo} está repetido.`);
    limpio.push({ codigo, descripcion, iva: Math.round(iva * 10000) / 10000 });
  }
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { [campoProductosWo(modo)]: limpio, updatedAt: new Date() } });
  return limpio;
}

/**
 * Lee el reporte «Formas de pago» que se baja de Siigo Pyme (código, nombre y cuenta de cada una) y lo guarda como catálogo
 * de la empresa. Reemplaza el catálogo anterior.
 */
export async function importarFormasPagoPyme(empresaId: string, buffer: Buffer): Promise<ConfigSiigoPyme> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const wb = XLSX.read(buffer, { type: "buffer" });
  const filas: unknown[][] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: true });
  const norm = (v: unknown) => String(v ?? "").trim().toLowerCase();
  const h = filas.findIndex((r) => r.some((c) => /^forma\s*pago/.test(norm(c))) && r.some((c) => norm(c) === "nombre") && r.some((c) => norm(c) === "cuenta"));
  if (h < 0) throw new Error("No encontré los encabezados «FORMA PAGO», «NOMBRE» y «CUENTA». Sube el reporte de formas de pago tal como lo baja Siigo Pyme.");
  const iCod = filas[h].findIndex((c) => /^forma\s*pago/.test(norm(c)));
  const iNom = filas[h].findIndex((c) => norm(c) === "nombre");
  const iCta = filas[h].findIndex((c) => norm(c) === "cuenta");
  const formasPago: FormaPagoPyme[] = [];
  for (const r of filas.slice(h + 1)) {
    const codigo = String(r[iCod] ?? "").trim();
    const nombre = String(r[iNom] ?? "").trim();
    if (!/^\d+$/.test(codigo) || !nombre) continue;
    formasPago.push({ nombre, codigo: Number(codigo), cuenta: String(r[iCta] ?? "").replace(/\D/g, "") });
  }
  if (!formasPago.length) throw new Error("El archivo no trae formas de pago.");
  const actual = await getConfigSiigoPyme(empresaId);
  // Al reimportar el catálogo se conserva el tercero (banco) que el usuario ya había asignado a cada forma de pago.
  for (const f of formasPago) {
    const previo = actual.formasPago.find((x) => x.codigo === f.codigo);
    if (previo?.terceroNit) f.terceroNit = previo.terceroNit;
  }
  const nueva = normPyme({ ...actual, formasPago });
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { siigoPyme: nueva, updatedAt: new Date() } });
  return nueva;
}

/**
 * Lee el reporte «Parámetros tabla centros de costos» de Siigo Pyme (centro, nombre, subcentro, nombre) y lo guarda como
 * listado de centros de la empresa. La fila de un centro sin subcentro se guarda con subcentro 0. Reemplaza el listado anterior.
 */
export async function importarCentrosPyme(empresaId: string, buffer: Buffer): Promise<ConfigSiigoPyme> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const wb = XLSX.read(buffer, { type: "buffer" });
  const filas: unknown[][] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: true });
  const norm = (v: unknown) => String(v ?? "").trim().toLowerCase();
  const h = filas.findIndex((r) => r.some((c) => /^centro/.test(norm(c))) && r.some((c) => /^subcentro/.test(norm(c))));
  if (h < 0) throw new Error("No encontré los encabezados «CENTRO COS» y «SUBCENTRO». Sube el reporte de centros de costo tal como lo baja Siigo Pyme.");
  const iCentro = filas[h].findIndex((c) => /^centro/.test(norm(c)));
  const iSub = filas[h].findIndex((c) => /^subcentro/.test(norm(c)));
  const nombres = filas[h].map((c, i) => (norm(c) === "nombre" ? i : -1)).filter((i) => i >= 0);
  const iNomCentro = nombres.find((i) => i > iCentro && i < iSub) ?? -1;
  const iNomSub = nombres.find((i) => i > iSub) ?? -1;
  const vistos = new Set<string>();
  const centros: { centro: number; subcentro: number; nombre: string }[] = [];
  for (const r of filas.slice(h + 1)) {
    const centro = String(r[iCentro] ?? "").trim();
    if (!/^\d+$/.test(centro) || Number(centro) <= 0) continue;
    const sub = String(r[iSub] ?? "").trim();
    const nCentro = iNomCentro >= 0 ? String(r[iNomCentro] ?? "").trim() : "";
    const nSub = iNomSub >= 0 ? String(r[iNomSub] ?? "").trim() : "";
    const llave = `${Number(centro)}/${Number(sub || 0)}`;
    if (vistos.has(llave)) continue;
    vistos.add(llave);
    centros.push({ centro: Number(centro), subcentro: Number(sub || 0), nombre: [nCentro, nSub].filter(Boolean).join(" - ") });
  }
  if (!centros.length) throw new Error("El archivo no trae centros de costo.");
  const nueva = normPyme({ ...(await getConfigSiigoPyme(empresaId)), centros });
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { siigoPyme: nueva, updatedAt: new Date() } });
  return nueva;
}

export async function getConfigSiigoPyme(empresaId: string): Promise<ConfigSiigoPyme> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { siigoPyme: 1 } }) : null;
  return normPyme(doc?.siigoPyme);
}

/** IVA mayor valor por rama de gasto (Integral Odonto): cuentas de IVA mayor valor del costo y cuenta fija del impoconsumo. */
export interface ConfigIvaRama { cuentas: string[]; inc: string }
const normIvaRama = (v: any): ConfigIvaRama => ({
  cuentas: [...new Set((Array.isArray(v?.cuentas) ? v.cuentas : []).map((c: unknown) => String(c ?? "").replace(/\D/g, "")).filter(Boolean))] as string[],
  inc: String(v?.inc ?? "").replace(/\D/g, ""),
});
export async function getConfigIvaRama(empresaId: string): Promise<ConfigIvaRama> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2IvaRama: 1 } }) : null;
  return normIvaRama(doc?.ci2IvaRama);
}
export async function setConfigIvaRama(empresaId: string, cfg: unknown): Promise<ConfigIvaRama> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const limpio = normIvaRama(cfg);
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { ci2IvaRama: limpio, updatedAt: new Date() } });
  return limpio;
}

/** Ventas en Siigo con producto: código de producto del ingreso, acción (- salida / + entrada), centro de costos de todas las líneas y cruce de la cuenta por cobrar. */
export interface ConfigVentasDetalle { producto: string; accion: string; centro: string; cruce: boolean }
const normVentasDetalle = (v: any): ConfigVentasDetalle => ({
  producto: String(v?.producto ?? "").trim(),
  accion: String(v?.accion ?? "-").trim() === "+" ? "+" : "-",
  centro: String(v?.centro ?? "").trim(),
  cruce: v?.cruce === undefined ? true : !!v.cruce,
});
export async function getCi2ConsecutivoDelDocumento(empresaId: string): Promise<boolean> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2ConsecutivoDelDocumento: 1 } }) : null;
  return !!doc?.ci2ConsecutivoDelDocumento;
}

export async function getCi2Vencimientos(empresaId: string): Promise<Record<string, "proveedores" | "cartera">> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2Vencimientos: 1 } }) : null;
  const raw = doc?.ci2Vencimientos;
  return raw && typeof raw === "object" ? raw : {};
}

export async function getCuentasConProducto(empresaId: string): Promise<Record<string, { producto: string; cantidad: number; accion?: string }>> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2CuentasConProducto: 1 } }) : null;
  const raw = doc?.ci2CuentasConProducto;
  return raw && typeof raw === "object" ? raw : {};
}

export async function getConfigVentasDetalle(empresaId: string): Promise<ConfigVentasDetalle> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2VentasDetalle: 1 } }) : null;
  return normVentasDetalle(doc?.ci2VentasDetalle);
}
export async function setConfigVentasDetalle(empresaId: string, cfg: unknown): Promise<ConfigVentasDetalle> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const limpio = normVentasDetalle(cfg);
  if (limpio.centro && !/^\d+(\D+\d+)?$/.test(limpio.centro)) throw new Error("El centro de costos va como en Siigo, por ejemplo 1-1.");
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { ci2VentasDetalle: limpio, updatedAt: new Date() } });
  return limpio;
}

/** Formas de pago por tipo (la cuenta por pagar o por cobrar de cada una, con el nombre que ve el usuario) y la cuenta única de ingreso de ventas. */
export interface FormaPagoCuenta { nombre: string; cuenta: string }
export interface ConfigPagos { compras: FormaPagoCuenta[]; ventas: FormaPagoCuenta[]; cuentaIngreso: string; defectoVentas: string }
const normFormas = (v: any): FormaPagoCuenta[] => {
  const vistos = new Set<string>();
  return (Array.isArray(v) ? v : [])
    .map((f: any) => ({ nombre: String(f?.nombre ?? "").trim(), cuenta: String(f?.cuenta ?? "").replace(/\D/g, "") }))
    .filter((f: FormaPagoCuenta) => f.nombre && !vistos.has(f.nombre) && vistos.add(f.nombre));
};
const normPagos = (v: any): ConfigPagos => ({ compras: normFormas(v?.compras), ventas: normFormas(v?.ventas), cuentaIngreso: String(v?.cuentaIngreso ?? "").replace(/\D/g, ""), defectoVentas: String(v?.defectoVentas ?? "").trim() });
export async function getConfigPagos(empresaId: string): Promise<ConfigPagos> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { ci2Pagos: 1 } }) : null;
  return normPagos(doc?.ci2Pagos);
}
export async function setConfigPagos(empresaId: string, cfg: unknown): Promise<ConfigPagos> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const limpio = normPagos(cfg);
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { ci2Pagos: limpio, updatedAt: new Date() } });
  return limpio;
}
/** Códigos de las cuentas activas y transaccionales del PUC cargado (vacío si no hay PUC). */
export async function getCodigosPuc(empresaId: string): Promise<Set<string>> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { "puc.cuentas.codigo": 1 } }) : null;
  return new Set((Array.isArray(doc?.puc?.cuentas) ? doc.puc.cuentas : []).map((c: any) => String(c.codigo)));
}

/** Cuentas del PUC que manejan vencimientos (cruce): código → proveedores | cartera. */
export async function getCuentasConVencimiento(empresaId: string): Promise<Record<string, "proveedores" | "cartera">> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { "puc.cuentas": 1 } }) : null;
  const out: Record<string, "proveedores" | "cartera"> = {};
  for (const c of Array.isArray(doc?.puc?.cuentas) ? doc.puc.cuentas : []) if (c?.venc) out[String(c.codigo)] = c.venc;
  return out;
}

/** Sistema contable, parámetros de Siigo Pyme e inventario de la empresa en una sola lectura (las pantallas de Interfaces 2.0 los usan juntos). */
export async function getContextoCi2(empresaId: string): Promise<{ sistema: SistemaContable; pyme: ConfigSiigoPyme | null; inventario: ConfigInventario; ivaRama: ConfigIvaRama; pagos: ConfigPagos; cuentasConProducto: Record<string, { producto: string; cantidad: number }> }> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { sistemaContable: 1, siigoPyme: 1, inventario: 1, ci2IvaRama: 1, ci2Pagos: 1, ci2CuentasConProducto: 1 } }) : null;
  const sistema = normSistema(doc?.sistemaContable);
  const cuentasConProducto: Record<string, { producto: string; cantidad: number; accion?: string }> = doc?.ci2CuentasConProducto && typeof doc.ci2CuentasConProducto === "object" ? doc.ci2CuentasConProducto : {};
  return { sistema, pyme: sistema === "siigopyme" ? normPyme(doc?.siigoPyme) : null, inventario: normInventario(doc?.inventario), ivaRama: normIvaRama(doc?.ci2IvaRama), pagos: normPagos(doc?.ci2Pagos), cuentasConProducto };
}

export async function getConfigWorldOffice(empresaId: string): Promise<ConfigWorldOffice> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { worldOffice: 1 } }) : null;
  return normWo(doc?.worldOffice);
}

export async function getEmpresaNit(empresaId: string): Promise<string> {
  const oid = toObjectId(empresaId);
  if (!oid) return "";
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { nit: 1 } });
  return normalizeNit(doc?.nit);
}

/** Siigo Pyme: identificaciones de los terceros que ya existen en el programa (para no volver a crearlos). Se guardan aparte de la configuración pública. */
export async function getTercerosExistentesPyme(empresaId: string): Promise<{ nits: Set<string>; total: number; actualizado: string | null; archivo: string }> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { tercerosPyme: 1 } }) : null;
  const t = doc?.tercerosPyme;
  const nits: string[] = Array.isArray(t?.nits) ? t.nits : [];
  return { nits: new Set(nits), total: nits.length, actualizado: t?.actualizado ? new Date(t.actualizado).toISOString() : null, archivo: String(t?.archivo ?? "") };
}

export async function setTercerosExistentesPyme(empresaId: string, nits: string[], archivo: string): Promise<void> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const r = await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { tercerosPyme: { nits, archivo: archivo.slice(0, 120), actualizado: new Date() }, updatedAt: new Date() } });
  if (r.matchedCount === 0) throw new Error("Empresa no encontrada.");
}

export async function getEmpresaNombre(empresaId: string): Promise<string> {
  const oid = toObjectId(empresaId);
  if (!oid) return "";
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { nombre: 1 } });
  return String(doc?.nombre ?? "");
}

/** True si el usuario puede usar la empresa (dueño o compartida); el administrador no es excepción. */
export async function userCanAccessEmpresa(empresaId: string, userId: string, _isAdmin?: boolean): Promise<boolean> {
  const oid = toObjectId(empresaId);
  if (!oid) return false;
  const doc = await getDb()
    .collection<any>(EMPRESAS)
    .findOne({ _id: oid, $or: [{ ownerUserId: userId }, { sharedWith: userId }] }, { projection: { _id: 1 } });
  return !!doc;
}

/** Crea una empresa para el tenant indicado. */
export async function createEmpresa(
  nombre: string,
  nit: string,
  obsequiosMode: ObsequiosMode,
  ownerUserId: string,
  comprobantes?: Partial<Comprobantes>,
  cuentaGastoPorTarifaIva?: boolean,
  sistemaContable?: string,
  worldOffice?: Partial<ConfigWorldOffice>,
  herramienta?: string
): Promise<EmpresaPublic> {
  const cleanNombre = String(nombre || "").trim();
  if (!cleanNombre) throw new Error("El nombre de la empresa es obligatorio.");
  const mode: ObsequiosMode = obsequiosMode === "contabilizar" ? "contabilizar" : "error";

  const db = getDb();
  const now = new Date();
  const res = await db.collection<any>(EMPRESAS).insertOne({
    nombre: cleanNombre,
    nit: normalizeNit(nit),
    obsequiosMode: mode,
    cuentaGastoPorTarifaIva: !!cuentaGastoPorTarifaIva,
    sistemaContable: normSistema(sistemaContable),
    worldOffice: normWo(worldOffice),
    comprobantes: normComprobantes(comprobantes),
    consecutivos: {},
    ownerUserId,
    ...(herramienta ? { herramienta } : {}),
    sharedWith: [],
    // Arranca con las 3 tablas vacías pero con columnas ya listas, para que la
    // empresa funcione de una vez en el portal sin obligar a subir un Excel
    // primero. El usuario puede llenarlas a mano o reemplazarlas importando.
    tables: {
      paramCompras: cuentaGastoPorTarifaIva
        ? conColumnasTarifaIva(tablaPlantilla("paramCompras"))
        : tablaPlantilla("paramCompras"),
      paramVentas: tablaPlantilla("paramVentas"),
      impuestos: tablaPlantilla("impuestos"),
    },
    files: {},
    createdAt: now,
    updatedAt: now,
  });
  const doc = await db.collection<any>(EMPRESAS).findOne({ _id: res.insertedId });
  return toPublic(doc);
}

/** Actualiza nombre / NIT / obsequiosMode / tipos de comprobante / consecutivos. */
export async function updateEmpresa(
  empresaId: string,
  patch: {
    nombre?: string;
    nit?: string;
    obsequiosMode?: ObsequiosMode;
    cuentaGastoPorTarifaIva?: boolean;
    sistemaContable?: string;
    worldOffice?: Partial<ConfigWorldOffice>;
    siigoPyme?: Partial<ConfigSiigoPyme>;
    comprobantes?: Partial<Comprobantes>;
    consecutivos?: Consecutivos;
  }
): Promise<EmpresaPublic> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const set: any = { updatedAt: new Date() };
  if (patch.nombre !== undefined) set.nombre = String(patch.nombre).trim();
  if (patch.nit !== undefined) set.nit = normalizeNit(patch.nit);
  if (patch.obsequiosMode !== undefined) {
    set.obsequiosMode = patch.obsequiosMode === "contabilizar" ? "contabilizar" : "error";
  }
  if (patch.cuentaGastoPorTarifaIva !== undefined) {
    set.cuentaGastoPorTarifaIva = !!patch.cuentaGastoPorTarifaIva;
    if (patch.cuentaGastoPorTarifaIva) {
      // Al activar el flag, aseguramos las 4 columnas de tarifa en paramCompras
      // de una vez (así el usuario no tiene que crearlas a mano por su cuenta).
      const actual = await getDb()
        .collection<any>(EMPRESAS)
        .findOne({ _id: oid }, { projection: { "tables.paramCompras": 1 } });
      set["tables.paramCompras"] = conColumnasTarifaIva(actual?.tables?.paramCompras);
    }
  }
  if (patch.sistemaContable !== undefined) set.sistemaContable = normSistema(patch.sistemaContable);
  if (patch.worldOffice !== undefined) set.worldOffice = normWo(patch.worldOffice);
  if (patch.siigoPyme !== undefined) {
    // Quien guarda sin indicar los comprobantes disponibles (otras pantallas) no debe borrarlos.
    const sinComprobantes = !("comprobantes" in (patch.siigoPyme as object));
    const sinDefectos = !("formaPagoDefecto" in (patch.siigoPyme as object)) && !("centroDefecto" in (patch.siigoPyme as object));
    const actualPyme = sinComprobantes || sinDefectos ? await getConfigSiigoPyme(empresaId) : null;
    set.siigoPyme = normPyme({
      ...patch.siigoPyme,
      ...(sinComprobantes ? { comprobantes: actualPyme!.comprobantes } : {}),
      ...(sinDefectos ? { formaPagoDefecto: actualPyme!.formaPagoDefecto, centroDefecto: actualPyme!.centroDefecto } : {}),
    });
  }
  if (patch.comprobantes !== undefined) set.comprobantes = normComprobantes(patch.comprobantes);
  if (patch.consecutivos !== undefined && patch.consecutivos && typeof patch.consecutivos === "object") {
    const limpio: Consecutivos = {};
    for (const [k, v] of Object.entries(patch.consecutivos)) {
      const n = Number(v);
      if (k && Number.isFinite(n)) limpio[k] = Math.trunc(n);
    }
    set.consecutivos = limpio;
  }
  const db = getDb();
  const res = await db.collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: set });
  if (res.matchedCount === 0) throw new Error("Empresa no encontrada.");
  const doc = await db.collection<any>(EMPRESAS).findOne({ _id: oid });
  return toPublic(doc);
}

/**
 * Recuerda el siguiente consecutivo por tipo de comprobante (memoria). Solo
 * actualiza las claves provistas; conserva el resto.
 */
export async function guardarConsecutivos(empresaId: string, siguientes: Consecutivos): Promise<void> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const set: any = { updatedAt: new Date() };
  for (const [tipo, n] of Object.entries(siguientes)) {
    if (tipo && Number.isFinite(Number(n))) set[`consecutivos.${tipo}`] = Math.trunc(Number(n));
  }
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: set });
}

/**
 * Importa (primera vez o reemplazo) una tabla de parametrización desde un Excel a
 * la BD. Lee la hoja que el motor espera y guarda {sheetName, columns, rows}.
 */
export async function importarTabla(empresaId: string, slot: TablaSlot, buffer: Buffer): Promise<Tabla> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const tabla = await leerHoja(buffer, SHEET_REQUERIDA[slot]);
  await getDb()
    .collection<any>(EMPRESAS)
    .updateOne({ _id: oid }, { $set: { [`tables.${slot}`]: tabla, updatedAt: new Date() } });
  return tabla;
}

function limpiarCodigoCuenta(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "number" && Number.isFinite(value)) return String(Math.trunc(value));
  let text = String(value).trim();
  if (text.endsWith(".0")) text = text.slice(0, -2);
  return text;
}

function columnaPucCodigo(columns: string[]): string | null {
  const aliases = new Set([
    "codigo",
    "codigo cuenta",
    "codigo contable",
    "cuenta",
    "cuenta contable",
    "cod cuenta",
    "puc",
  ]);
  return columns.find((c) => aliases.has(normalizarCol(c))) || columns.find((c) => normalizarCol(c).includes("codigo")) || columns[0] || null;
}

function columnaPucNombre(columns: string[], codeCol: string | null): string | null {
  const aliases = ["nombre", "nombre cuenta", "descripcion", "descripción", "detalle", "cuenta"];
  const exact = columns.find((c) => c !== codeCol && aliases.includes(normalizarCol(c)));
  if (exact) return exact;
  return columns.find((c) => c !== codeCol && /(nombre|descripcion|descripci n|detalle|cuenta)/.test(normalizarCol(c))) || columns.find((c) => c !== codeCol) || null;
}

function columnaPucNivelAgrupacion(columns: string[]): string | null {
  return columns.find((c) => normalizarCol(c) === "nivel agrupacion") ||
    columns.find((c) => normalizarCol(c).includes("nivel") && normalizarCol(c).includes("agrupacion")) ||
    null;
}

function columnaPucActivo(columns: string[]): string | null {
  return columns.find((c) => normalizarCol(c) === "activo") ||
    columns.find((c) => normalizarCol(c).includes("activo")) ||
    null;
}

function esPucTransaccional(value: unknown): boolean {
  return normalizarCol(String(value ?? "")).includes("transaccional");
}

function esPucActivo(value: unknown): boolean {
  const n = normalizarCol(String(value ?? ""));
  return n === "si" || n === "s" || n === "true" || n === "1";
}


function decodeXmlPuc(value: string): string {
  return value
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

function colLettersToIndexPuc(letters: string): number {
  let index = 0;
  for (const ch of letters) index = index * 26 + (ch.charCodeAt(0) - 64);
  return index;
}

function parseSharedStringsPuc(xml: string): string[] {
  if (!xml) return [];
  const strings: string[] = [];
  const siMatches = xml.match(/<(?:\w+:)?si[\s\S]*?<\/(?:\w+:)?si>/g) || [];
  for (const si of siMatches) {
    const textParts = Array.from(si.matchAll(/<(?:\w+:)?t[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/g)).map((m) => decodeXmlPuc(m[1]));
    strings.push(textParts.join(""));
  }
  return strings;
}

function parseSheetRowsPuc(xml: string, sharedStrings: string[]): string[][] {
  const rows: string[][] = [];
  const rowMatches = xml.match(/<(?:\w+:)?row[^>]*>[\s\S]*?<\/(?:\w+:)?row>/g) || [];
  for (const rowXml of rowMatches) {
    const cells = Array.from(rowXml.matchAll(/<(?:\w+:)?c([^>]*)>([\s\S]*?)<\/(?:\w+:)?c>/g));
    const rowValues: string[] = [];
    let autoColIndex = 0;
    for (const cellMatch of cells) {
      const attrs = cellMatch[1];
      const body = cellMatch[2];
      const refMatch = attrs.match(/r="([A-Z]+)\d+"/);
      let colIndex: number;
      if (refMatch) {
        colIndex = colLettersToIndexPuc(refMatch[1]);
        autoColIndex = colIndex;
      } else {
        colIndex = ++autoColIndex;
      }
      while (rowValues.length < colIndex) rowValues.push("");
      const type = (attrs.match(/t="([^"]+)"/) || [])[1] || "";
      const valueMatch = body.match(/<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/);
      const inlineMatch = body.match(/<(?:\w+:)?t[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/);
      let value = "";
      if (type === "s" && valueMatch) {
        const idx = Number(valueMatch[1]);
        value = Number.isFinite(idx) && sharedStrings[idx] !== undefined ? sharedStrings[idx] : "";
      } else if (inlineMatch) {
        value = decodeXmlPuc(inlineMatch[1]);
      } else if (valueMatch) {
        value = decodeXmlPuc(valueMatch[1]);
      }
      rowValues[colIndex - 1] = value.trim();
    }
    if (rowValues.some((v) => v !== "")) rows.push(rowValues);
  }
  return rows;
}

function tablaDesdeFilasPuc(sheetName: string, rows: string[][]): Tabla {
  if (!rows.length) throw new Error("La primera hoja del PUC está vacía.");
  let headerIdx = -1;
  const limite = Math.min(30, rows.length);
  for (let i = 0; i < limite; i++) {
    const cols = rows[i].map((v) => String(v ?? "").trim()).filter(Boolean);
    const codeCol = columnaPucCodigo(cols);
    if (cols.length && codeCol && columnaPucNombre(cols, codeCol)) {
      headerIdx = i;
      break;
    }
  }
  if (headerIdx < 0) headerIdx = 0;

  const rawHeader = rows[headerIdx] || [];
  const columns: string[] = [];
  const colIndex: number[] = [];
  rawHeader.forEach((h, idx) => {
    let name = String(h ?? "").trim();
    if (!name) return;
    if (columns.includes(name)) name = `${name}_${idx + 1}`;
    columns.push(name);
    colIndex.push(idx);
  });
  if (!columns.length) throw new Error("No se encontró una fila de encabezados en el PUC.");

  const outRows: Tabla["rows"] = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const source = rows[r];
    const obj: Record<string, string> = {};
    let algo = false;
    columns.forEach((col, i) => {
      const value = String(source[colIndex[i]] ?? "").trim();
      obj[col] = value;
      if (value) algo = true;
    });
    if (algo) outRows.push(obj);
  }
  return { sheetName, columns, rows: outRows };
}

async function leerPucXlsxZip(buffer: Buffer): Promise<Tabla> {
  const zip = await JSZip.loadAsync(buffer);
  const sharedStringsXml = await zip.file("xl/sharedStrings.xml")?.async("string");
  const sheetPath = Object.keys(zip.files).find((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n) && !zip.files[n].dir);
  if (!sheetPath) throw new Error("El .xlsx no contiene hojas XML legibles.");
  const sheetXml = await zip.file(sheetPath)?.async("string");
  if (!sheetXml) throw new Error("No se pudo leer la primera hoja XML del .xlsx.");
  const sharedStrings = parseSharedStringsPuc(sharedStringsXml || "");
  const rows = parseSheetRowsPuc(sheetXml, sharedStrings);
  return tablaDesdeFilasPuc(sheetPath.replace(/^xl\/worksheets\//i, "").replace(/\.xml$/i, ""), rows);
}

/**
 * Cuentas usables de un PUC leído. Siigo trae "Nivel agrupación" y "Activo"; Syscafe no (solo CODIGO PUC, NOMBRE, NAT., TERC.…):
 * ahí se toman las cuentas que reciben movimiento = sin subcuentas (si 233595 tiene 233595001, solo se ofrece la 233595001).
 */
export function extraerCuentasPuc(tabla: Tabla): CuentaPuc[] {
  const codeCol = columnaPucCodigo(tabla.columns);
  const nameCol = columnaPucNombre(tabla.columns, codeCol);
  const nivelCol = columnaPucNivelAgrupacion(tabla.columns);
  const activoCol = columnaPucActivo(tabla.columns);
  const vencCol = tabla.columns.find((c) => /maneja\s+vencimiento/i.test(String(c)));
  if (!codeCol) throw new Error("No se encontró la columna de código de cuenta en el PUC.");

  const byCode = new Map<string, CuentaPuc>();
  if (nivelCol && activoCol) {
    for (const row of tabla.rows.filter((r) => esPucTransaccional(r[nivelCol]) && esPucActivo(r[activoCol]))) {
      const codigo = limpiarCodigoCuenta(row[codeCol]);
      if (!codigo) continue;
      const nombre = nameCol ? String(row[nameCol] ?? "").trim() : "";
      const v = vencCol ? String(row[vencCol] ?? "").toLowerCase() : "";
      const venc = /vencimiento en proveedores/.test(v) ? ("proveedores" as const) : /vencimiento en cartera/.test(v) ? ("cartera" as const) : undefined;
      if (!byCode.has(codigo)) byCode.set(codigo, { codigo, nombre, ...(venc ? { venc } : {}) });
    }
  } else {
    const todas = tabla.rows
      .map((row) => ({ codigo: limpiarCodigoCuenta(row[codeCol]), nombre: nameCol ? String(row[nameCol] ?? "").trim() : "" }))
      .filter((c) => /^\d+$/.test(c.codigo));
    const codigos = todas.map((c) => c.codigo).sort();
    // Ordenados, una cuenta tiene subcuentas si la siguiente (distinta) empieza por su código.
    const conHijas = new Set<string>();
    codigos.forEach((c, i) => { const sig = codigos.slice(i + 1).find((x) => x !== c); if (sig && sig.startsWith(c)) conHijas.add(c); });
    for (const c of todas) if (!conHijas.has(c.codigo) && !byCode.has(c.codigo)) byCode.set(c.codigo, { codigo: c.codigo, nombre: c.nombre });
  }
  const cuentas = [...byCode.values()].sort((x, y) => x.codigo.localeCompare(y.codigo, "es", { numeric: true }));
  if (!cuentas.length) throw new Error('No se encontraron cuentas utilizables en el PUC (Siigo: Nivel agrupación = "Transaccional" y Activo = "Sí").');
  return cuentas;
}

/**
 * Reporte «Plan de cuentas / numérico» de Siigo Pyme: cuentas con guiones (11-05-05), DESCRIPCION y CLASE. Reciben
 * movimiento las que traen clase (Act, Pas, Ing, Gas…); los títulos y subtítulos van sin clase. null si el archivo no es de ese formato.
 */
function cuentasDePucPyme(buffer: Buffer): CuentaPuc[] | null {
  let filas: unknown[][];
  try {
    const wb = XLSX.read(buffer, { type: "buffer" });
    filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: true });
  } catch {
    return null;
  }
  const norm = (v: unknown) => String(v ?? "").trim().toLowerCase();
  const h = filas.slice(0, 20).findIndex((r) => norm(r[0]) === "cuenta" && norm(r[1]) === "descripcion" && r.some((c) => norm(c) === "clase"));
  if (h < 0) return null;
  const iClase = filas[h].findIndex((c) => norm(c) === "clase");
  const iRet = filas[h].findIndex((c) => /^%\s*ret/.test(norm(c)));
  const iCentro = filas[h].findIndex((c) => /^c\.?\s*costo/.test(norm(c)));
  const porCodigo = new Map<string, CuentaPuc>();
  for (const r of filas.slice(h + 1)) {
    const codigo = String(r[0] ?? "").replace(/\D/g, "");
    if (!codigo || !String(r[iClase] ?? "").trim() || porCodigo.has(codigo)) continue;
    const tarifa = iRet >= 0 ? Number(String(r[iRet] ?? "").replace(",", ".")) : NaN;
    porCodigo.set(codigo, { codigo, nombre: String(r[1] ?? "").trim(), ...(Number.isFinite(tarifa) && tarifa > 0 ? { tarifa } : {}), ...(iCentro >= 0 && String(r[iCentro] ?? "").trim() ? { centro: true } : {}) });
  }
  const todas = [...porCodigo.values()].sort((x, y) => x.codigo.localeCompare(y.codigo, "es", { numeric: true }));
  // Una cuenta con subcuentas no recibe movimiento: solo se ofrecen las de más abajo en la rama.
  return todas.filter((c, i) => !todas[i + 1]?.codigo.startsWith(c.codigo));
}

/**
 * Tabla de impuestos de Siigo Pyme (compras) construida con las cuentas del plan de cuentas que traen porcentaje:
 * IVA descontable (240802 compras y 240803 servicios), retefuente (2465), ReteICA (2468, por mil) y ReteIVA (2467).
 */
export function tablaImpuestosPyme(cuentas: CuentaPuc[]): Tabla {
  const columns = ["Código", "Tarifa", "Tipo de impuesto", "Nombre", "Compras", "Ventas", "Base"];
  const rows: Tabla["rows"] = [];
  const agregar = (tipo: string, tarifa: number, c: CuentaPuc) => rows.push({ "Código": rows.length + 1, Tarifa: tarifa, "Tipo de impuesto": tipo, Nombre: c.nombre, Compras: c.codigo, Ventas: "", Base: 0 } as any);
  // Se dejan fuera las cuentas que no son de compras locales: devoluciones, régimen simple, extranjeros, nómina y CREE.
  const noAplica = /\bRS\b|\bDEV\b|DEVOLUCION|EXTRANJERO|EXTERIOR|SALARIO|EMPLD|EMPLEADOS|ASIMULAN|CREE|SIMPLIFICAD|ANTICIPO|GENERAD/i;
  // Planes con la numeración estándar (2365/2367/2368, IVA descontable 2408xx) o la de Siigo Pyme (2465/2467/2468, 240802/240803).
  const esIva = (c: CuentaPuc) => c.codigo.startsWith("240802") || c.codigo.startsWith("240803") || (c.codigo.startsWith("2408") && /D[E]?SCONTABLE|COMPRAS/i.test(c.nombre));
  // Cuentas de IVA descontable (el nombre puede traer la tarifa vieja, «DEL 16%»): 5% si el nombre lo dice, si no 19%.
  const ivaDescontable = (c: CuentaPuc) => /^2408(10|15|35)/.test(c.codigo) && /D[E]?SCONTABLE/i.test(c.nombre) && !/DEVOLUCION|SIMPLIFICADO/i.test(c.nombre);
  const tarifaIva = (c: CuentaPuc) => (/\b5\s*%/.test(c.nombre) ? 5 : 19);
  // Si la columna «% Ret» viene vacía, la tarifa se toma del nombre de la cuenta («RETENCION COMPRAS 3.5%»).
  const tarifaDe = (c: CuentaPuc) => c.tarifa && c.tarifa > 0 ? c.tarifa : Number(/([\d]+(?:[.,]\d+)?)\s*%/.exec(c.nombre)?.[1]?.replace(",", ".")) || 0;
  for (const c of cuentas) {
    if (ivaDescontable(c)) { agregar("IVA", tarifaIva(c), c); continue; }
    const tarifa = tarifaDe(c);
    if (!(tarifa > 0) || noAplica.test(c.nombre) || !/^2[34]/.test(c.codigo)) continue;
    if (esIva(c)) agregar("IVA", tarifa, c);
    else if (/^2[34]65/.test(c.codigo)) agregar("Retefuente", tarifa, c);
    else if (/^2[34]67/.test(c.codigo)) agregar("ReteIVA", tarifa, c);
    else if (/^2[34]68/.test(c.codigo)) {
      // La cuenta dice «4.14*1000», «7.66 X 1000» o «11/1000»: la tarifa de ReteICA va por mil.
      const m = /([\d.,]+)\s*(?:\*|X|\/)\s*1000/i.exec(c.nombre);
      agregar("ReteICA", m ? Number(m[1].replace(",", ".")) : Math.round(tarifa * 10 * 100) / 100, c);
    }
  }
  return { sheetName: "Impuestos", columns, rows };
}

/** Siigo Pyme: cuentas del plan (a 10 dígitos) que exigen centro de costo; vacío si el plan se cargó sin esa columna. */
export async function getCuentasConCentroPyme(empresaId: string): Promise<Set<string>> {
  const oid = toObjectId(empresaId);
  const doc = oid ? await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { "puc.cuentas": 1 } }) : null;
  const cuentas: CuentaPuc[] = Array.isArray(doc?.puc?.cuentas) ? doc.puc.cuentas : [];
  return new Set(cuentas.filter((c) => c.centro).map((c) => String(c.codigo).replace(/\D/g, "").padEnd(10, "0")));
}

/** Reconstruye la tabla de impuestos de una empresa de Siigo Pyme desde su plan de cuentas (reemplaza la que tenga). */
export async function generarTablaImpuestosPyme(empresaId: string): Promise<Tabla> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { "puc.cuentas": 1 } });
  const cuentas: CuentaPuc[] = Array.isArray(doc?.puc?.cuentas) ? doc.puc.cuentas : [];
  if (!cuentas.length) throw new Error("Carga primero el plan de cuentas (PUC) de la empresa.");
  const tabla = tablaImpuestosPyme(cuentas);
  if (!tabla.rows.length) throw new Error("El plan de cuentas no trae cuentas de IVA (240802 / 240803) ni de retenciones (2465, 2467, 2468) con porcentaje.");
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { "tables.impuestos": tabla, updatedAt: new Date() } });
  return tabla;
}

export async function importarPuc(empresaId: string, buffer: Buffer, filename = "PUC.xlsx"): Promise<CuentaPuc[]> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  let tabla: Tabla;
  const pyme = cuentasDePucPyme(buffer);
  if (pyme) {
    if (!pyme.length) throw new Error("No encontré cuentas con clase (Act, Pas, Ing, Gas…) en el plan de cuentas de Siigo Pyme.");
    const res = await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { puc: { cuentas: pyme, filename, updatedAt: new Date() }, updatedAt: new Date() } });
    if (res.matchedCount === 0) throw new Error("Empresa no encontrada.");
    // Siigo Pyme: si la empresa aún no tiene tabla de impuestos, se arma con las cuentas del plan que traen porcentaje.
    const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { sistemaContable: 1, "tables.impuestos.rows": 1 } });
    if (normSistema(doc?.sistemaContable) === "siigopyme" && !(doc?.tables?.impuestos?.rows?.length > 0)) {
      const tabla = tablaImpuestosPyme(pyme);
      if (tabla.rows.length) await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { "tables.impuestos": tabla } });
    }
    return pyme;
  }
  try {
    tabla = await leerHojaConEncabezadoDinamico(buffer, (columns) => {
      const codeCol = columnaPucCodigo(columns);
      const nameCol = columnaPucNombre(columns, codeCol);
      return !!codeCol && !!nameCol;
    });
  } catch (excelErr) {
    try {
      tabla = await leerPucXlsxZip(buffer);
    } catch (zipErr) {
      throw new Error(
        `No se pudo leer el PUC como Excel .xlsx. Detalle exceljs: ${excelErr instanceof Error ? excelErr.message : String(excelErr)}. Detalle XML: ${zipErr instanceof Error ? zipErr.message : String(zipErr)}`
      );
    }
  }
  const cuentas = extraerCuentasPuc(tabla);

  const res = await getDb().collection<any>(EMPRESAS).updateOne(
    { _id: oid },
    { $set: { puc: { cuentas, filename, updatedAt: new Date() }, updatedAt: new Date() } }
  );
  if (res.matchedCount === 0) throw new Error("Empresa no encontrada.");
  return cuentas;
}

export async function getComprobantesEmpresa(empresaId: string): Promise<Comprobantes> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { comprobantes: 1 } });
  if (!doc) throw new Error("Empresa no encontrada.");
  return normComprobantes(doc.comprobantes);
}

/**
 * Lee un movimiento auxiliar de SIIGO (.xlsx) y devuelve el siguiente consecutivo
 * para cada tipo de comprobante indicado. Busca entradas "CC-{tipo}-{n}" en la
 * columna "Comprobante" y retorna max(n) + 1 (o 1 si no hay ninguna).
 */
export async function detectarConsecutivosDesdeAuxiliar(
  buffer: Buffer,
  tipos: string[]
): Promise<Record<string, number>> {
  const tiposValidos = tipos.filter(Boolean);
  if (!tiposValidos.length) return {};
  const tabla = await leerHojaConEncabezadoDinamico(buffer, (cols) =>
    cols.some((c) => normalizarCol(c) === "comprobante")
  );
  const compCol = tabla.columns.find((c) => normalizarCol(c) === "comprobante");
  if (!compCol) return Object.fromEntries(tiposValidos.map((t) => [t, 1]));
  const maxPorTipo: Record<string, number> = Object.fromEntries(tiposValidos.map((t) => [t, 0]));
  for (const row of tabla.rows) {
    const val = String(row[compCol] ?? "").trim();
    const m = /^CC-(\w+)-(\d+)$/i.exec(val);
    if (m && m[1] in maxPorTipo) {
      maxPorTipo[m[1]] = Math.max(maxPorTipo[m[1]], parseInt(m[2], 10));
    }
  }
  return Object.fromEntries(tiposValidos.map((t) => [t, (maxPorTipo[t] || 0) + 1]));
}

export async function getPuc(empresaId: string): Promise<CuentaPuc[]> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { "puc.cuentas": 1 } });
  const cuentas = doc?.puc?.cuentas;
  return Array.isArray(cuentas) ? cuentas.map((c: any) => ({ codigo: String(c.codigo || ""), nombre: String(c.nombre || ""), ...(c.venc ? { venc: c.venc } : {}) })).filter((c: CuentaPuc) => c.codigo) : [];
}

/** Devuelve la tabla de parametrización (para editar en el portal) o null. */
export async function getTabla(empresaId: string, slot: TablaSlot): Promise<Tabla | null> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid }, { projection: { [`tables.${slot}`]: 1 } });
  return (doc?.tables?.[slot] as Tabla) || null;
}

/** Guarda la tabla editada desde el portal (sin volver a cargar archivo). */
export async function setTabla(empresaId: string, slot: TablaSlot, input: unknown): Promise<Tabla> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const tabla = sanearTabla(input);
  // Conserva el nombre de hoja que el motor espera para esta tabla.
  if (SHEET_REQUERIDA[slot]) tabla.sheetName = SHEET_REQUERIDA[slot] as string;
  const res = await getDb()
    .collection<any>(EMPRESAS)
    .updateOne({ _id: oid }, { $set: { [`tables.${slot}`]: tabla, updatedAt: new Date() } });
  if (res.matchedCount === 0) throw new Error("Empresa no encontrada.");
  return tabla;
}

function normalizarCol(s: string): string {
  return String(s).trim().toLowerCase().normalize("NFKD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ");
}

/** Columna que contiene el NIT del tercero en la tabla de parametrización. */
function columnaNit(columns: string[]): string | null {
  const exact = columns.find((c) => normalizarCol(c) === "nit emisor");
  if (exact) return exact;
  const contiene = columns.find((c) => normalizarCol(c).includes("nit"));
  return contiene || null;
}

/** Columna de nombre/razón social del tercero (para pre-rellenar), si existe. */
function columnaNombre(columns: string[], nitCol: string | null): string | null {
  return (
    columns.find(
      (c) =>
        c !== nitCol &&
        /(razon|raz n|proveedor|cliente|nombre|tercero)/.test(normalizarCol(c))
    ) || null
  );
}

export interface PrecreacionResultado {
  slot: TablaSlot;
  nitColumn: string | null;
  nameColumn: string | null;
  /** NITs efectivamente pre-creados (no existían en la tabla). */
  creados: string[];
  /** NITs solicitados (faltantes), para que el front los resalte. */
  nits: string[];
}

/**
 * Pre-crea en la tabla de parametrización los terceros faltantes con la info
 * disponible (NIT y, si la tabla tiene columna de nombre, la razón social del
 * DIAN). El resto de columnas quedan vacías para que el usuario las complete.
 */
export async function precrearTerceros(
  empresaId: string,
  slot: TablaSlot,
  nits: string[],
  nombres: Map<string, string>
): Promise<PrecreacionResultado> {
  const tabla = await getTabla(empresaId, slot);
  const faltantes = nits.map((n) => limpiarNit(n)).filter(Boolean);
  if (!tabla || !tabla.columns?.length) {
    return { slot, nitColumn: null, nameColumn: null, creados: [], nits: faltantes };
  }

  const nitCol = columnaNit(tabla.columns);
  const nameCol = columnaNombre(tabla.columns, nitCol);
  if (!nitCol) {
    return { slot, nitColumn: null, nameColumn: nameCol, creados: [], nits: faltantes };
  }

  const existentes = new Set(tabla.rows.map((r) => limpiarNit(r[nitCol] as unknown)));
  const creados: string[] = [];
  let actualizado = false;
  for (const nit of faltantes) {
    if (existentes.has(nit)) {
      if (nameCol) {
        const filaExistente = tabla.rows.find((r) => limpiarNit(r[nitCol] as unknown) === nit);
        const nombre = nombres.get(nit) || "";
        if (filaExistente && nombre && String(filaExistente[nameCol] ?? "").trim() === "") {
          filaExistente[nameCol] = nombre;
          actualizado = true;
        }
      }
      continue;
    }
    const fila: Record<string, string | number | boolean | null> = {};
    for (const c of tabla.columns) fila[c] = "";
    fila[nitCol] = nit;
    if (nameCol) fila[nameCol] = nombres.get(nit) || "";
    tabla.rows.push(fila);
    existentes.add(nit);
    creados.push(nit);
  }

  if (creados.length || actualizado) await setTabla(empresaId, slot, tabla);
  return { slot, nitColumn: nitCol, nameColumn: nameCol, creados, nits: faltantes };
}

/** Primera columna de la tabla cuyo nombre normalizado está entre los alias. */
function columnaPorAlias(columns: string[], alias: string[]): string | null {
  const set = new Set(alias.map((a) => normalizarCol(a)));
  return columns.find((c) => set.has(normalizarCol(c))) || null;
}

/** Cuentas SIEMPRE requeridas por fila (acepta los alias de compras y ventas). */
const ALIAS_CUENTA_GASTO = ["Cuenta_gasto", "Cuenta_ingreso"];
const ALIAS_CUENTA_PAGAR = ["Cuenta_por_pagar", "Cuenta_por_cobrar"];

export interface ProveedoresIncompletosResultado {
  slot: TablaSlot;
  nitColumn: string | null;
  nameColumn: string | null;
  /** NITs presentes en la tabla pero con alguna cuenta obligatoria vacía. */
  incompletos: string[];
}

const vacio = (v: unknown): boolean => String(v ?? "").trim() === "";

/**
 * Detecta terceros que SÍ están en la tabla (e involucrados en el DIAN) pero con
 * cuentas obligatorias (gasto / por pagar) vacías. Solo evalúa los NITs presentes
 * en `dianNits` para no bloquear por filas ajenas al archivo procesado.
 */
export async function proveedoresIncompletos(
  empresaId: string,
  slot: TablaSlot,
  dianNits: Set<string>
): Promise<ProveedoresIncompletosResultado> {
  const tabla = await getTabla(empresaId, slot);
  if (!tabla || !tabla.columns?.length) {
    return { slot, nitColumn: null, nameColumn: null, incompletos: [] };
  }
  const nitCol = columnaNit(tabla.columns);
  const nameCol = columnaNombre(tabla.columns, nitCol);
  const gastoCol = columnaPorAlias(tabla.columns, ALIAS_CUENTA_GASTO);
  const pagarCol = columnaPorAlias(tabla.columns, ALIAS_CUENTA_PAGAR);
  if (!nitCol || (!gastoCol && !pagarCol)) {
    return { slot, nitColumn: nitCol, nameColumn: nameCol, incompletos: [] };
  }

  const incompletos: string[] = [];
  for (const row of tabla.rows) {
    const nit = limpiarNit(row[nitCol] as unknown);
    if (!nit || !dianNits.has(nit)) continue;
    const faltaGasto = gastoCol ? vacio(row[gastoCol]) : false;
    const faltaPagar = pagarCol ? vacio(row[pagarCol]) : false;
    if (faltaGasto || faltaPagar) incompletos.push(nit);
  }
  return { slot, nitColumn: nitCol, nameColumn: nameCol, incompletos };
}

/** Guarda (o reemplaza) la plantilla de terceros (.xlsm) en disco. */
export async function savePlantillaTerceros(empresaId: string, buffer: Buffer): Promise<void> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const dir = empresaDir(empresaId);
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(path.join(dir, PLANTILLA_FILENAME), buffer);
  await getDb()
    .collection<any>(EMPRESAS)
    .updateOne({ _id: oid }, { $set: { "files.plantillaTerceros": PLANTILLA_FILENAME, updatedAt: new Date() } });
}

/**
 * Materializa la configuración de la empresa en `destDir`: reconstruye los .xlsx
 * de las tablas (compras/ventas/impuestos) desde la BD y resuelve la plantilla de
 * terceros en disco. Devuelve rutas absolutas listas para el motor. No se comparte
 * nada entre empresas: solo se materializa lo que esta empresa tiene.
 */
export async function materializarConfig(empresaId: string, destDir: string): Promise<ConfigEmpresa> {
  const oid = toObjectId(empresaId);
  if (!oid) throw new Error("Empresa inválida.");
  const doc = await getDb().collection<any>(EMPRESAS).findOne({ _id: oid });
  if (!doc) throw new Error("Empresa no encontrada.");

  fs.mkdirSync(destDir, { recursive: true });
  const filenames: Record<TablaSlot, string> = {
    paramCompras: "Parametrizacion_Siigo_Compras.xlsx",
    paramVentas: "Parametrizacion_Siigo_Ventas.xlsx",
    impuestos: "Tabla_maestro_impuestos.xlsx",
  };

  const out: ConfigEmpresa = {
    id: doc._id.toString(),
    nombre: doc.nombre,
    nit: doc.nit || "",
    obsequiosMode: doc.obsequiosMode === "contabilizar" ? "contabilizar" : "error",
    cuentaGastoPorTarifaIva: !!doc.cuentaGastoPorTarifaIva,
    comprobantes: normComprobantes(doc.comprobantes),
    consecutivos: (doc.consecutivos && typeof doc.consecutivos === "object" ? doc.consecutivos : {}) as Consecutivos,
  };

  for (const slot of TABLA_SLOTS) {
    const tabla = doc.tables?.[slot] as Tabla | undefined;
    if (tabla && tabla.columns?.length) {
      // Fuerza el nombre de hoja que el motor lee (Proveedores en compras/ventas).
      const sheetName = SHEET_REQUERIDA[slot] || tabla.sheetName || "Hoja1";
      const dest = path.join(destDir, filenames[slot]);
      await escribirTabla({ ...tabla, sheetName }, dest);
      out[slot] = dest;
    }
  }

  // Plantilla de terceros (archivo en disco; no es tabla editable).
  const plantillaName = doc.files?.plantillaTerceros;
  if (plantillaName) {
    const p = path.join(empresaDir(empresaId), plantillaName);
    if (fs.existsSync(p)) out.plantillaTerceros = p;
  }

  return out;
}

/** Deja constancia de que el balance de prueba por tercero ya se aplicó a los proveedores de la empresa. */
export async function marcarBalanceTercero(empresaId: string, proveedores: number): Promise<void> {
  const oid = toObjectId(empresaId);
  if (!oid) return;
  await getDb().collection<any>(EMPRESAS).updateOne({ _id: oid }, { $set: { ci2BalanceTercero: { fecha: new Date().toISOString(), proveedores } } });
}
