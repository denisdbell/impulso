/************************************************************
 * VALIDACIONES v2  —  Complemento de LoanManagerV2.gs
 * ----------------------------------------------------------
 * Implementa el catálogo de validaciones (V-01 … V-24) de la
 * hoja "impulso-datos-corregidos" (migrada y normalizada) y
 * agrega un FORMULARIO INTELIGENTE que:
 *   • Detecta clientes existentes al ingresar Correo + DNI y
 *     precarga sus datos (entrada rápida).
 *   • Exige TODOS los campos a los clientes nuevos.
 *
 * Se pega COMO ARCHIVO ADICIONAL en el mismo proyecto de Apps
 * Script que LoanManagerV2.gs. Reutiliza sus helpers globales
 * (getSS_, guard_, esc_, normDni_, normEmail_, nbAppend_,
 * savePhoto_, hasFile_, borrowerFolder_, sendBrandedEmail_,
 * fmtMoney_, companyName_, brandHeaderHtml_, fundAvailable_,
 * nextClienteId_, firstEmptyClienteRow_, etc.) — NO los
 * redefine para evitar funciones duplicadas.
 *
 * ESQUEMA "Clientes" (normalizado, 11 columnas):
 *   ID Cliente | Nombre | Correo | DNI | Teléfono |
 *   DNI (norm) | Correo (norm) | Teléfono (norm) |
 *   Correo válido | Duplicado | Nota
 *
 * PUESTA EN MARCHA
 *   1) Ejecute  ->  configurarValidaciones   (crea la hoja
 *      "Validaciones", instala validaciones de datos en las
 *      hojas y normaliza los plazos a 15/30/60 días).
 *   2) Publique el formulario: Implementar ▸ Aplicación web.
 *      La URL servirá el formulario inteligente (doGet ya
 *      enruta a intakeSmartHtml_).
 ************************************************************/

/* ============================ CONFIG ============================ */

// Tasas derivadas del PLAZO EN DÍAS (modelo migrado): 15→25%, 30→50%, 60/90→100%.
// 90 días (3 meses) es el tramo "grande": misma tasa 100% que 60, pero se paga en 3 cuotas.
const TERM_DAYS_RATES = { 15: 0.25, 30: 0.5, 60: 1, 90: 1 };

// V-10: tope de concentración por cliente. Valor por defecto si no está configurado.
const CLIENT_CONCENTRATION_RATE = 0.10;
// Clave del ajuste (Configuración) que define el tope como % del capital disponible.
const CONCENTRATION_SETTING_KEY = 'Tope de concentración por prestatario (% del capital disponible)';

/**
 * Tope de concentración por prestatario como FRACCIÓN (0…1) del capital disponible.
 * Lee el ajuste de "Configuración" (se ingresa como porcentaje, p. ej. 10, 25, 100).
 *   • vacío / no numérico → valor por defecto (10%).
 *   • 0 (o negativo)      → sin tope (se desactiva el chequeo).
 */
function concentrationRate_() {
  const raw = String(getSetting_(CONCENTRATION_SETTING_KEY) || '').trim();
  const cleaned = raw.replace(/[^0-9.\-]/g, '');
  if (cleaned === '') return CLIENT_CONCENTRATION_RATE;
  const n = Number(cleaned);
  if (!isFinite(n)) return CLIENT_CONCENTRATION_RATE;
  if (n <= 0) return 0; // sin tope
  return n / 100;
}

// Máximo de préstamos simultáneos por prestatario.
const MAX_LOANS_PER_CLIENT = 2;

// Encabezados del esquema "Clientes" normalizado.
const CLIENTES_HEADERS_V2 = ['ID Cliente', 'Nombre', 'Correo', 'DNI', 'Teléfono',
  'DNI (norm)', 'Correo (norm)', 'Teléfono (norm)', 'Correo válido', 'Duplicado', 'Nota', 'CUIL', 'Dirección',
  'Ref 1 Nombre', 'Ref 1 Vínculo', 'Ref 1 Teléfono', 'Ref 2 Nombre', 'Ref 2 Vínculo', 'Ref 2 Teléfono'];

// Prefijos de CUIL/CUIT válidos para personas físicas.
const CUIL_PREFIXES = ['20', '23', '24', '27'];

// Catálogo de validaciones (espejo de la hoja "Validaciones" del sheet migrado).
const VALIDATION_RULES = [
  ['V-01', 'Formulario', 'DNI', 'Obligatorio. Solo dígitos tras quitar puntos/espacios. Longitud 7 u 8.', 'Ingresá un DNI válido (7 u 8 dígitos, sin puntos).', 'BLOQUEA', 'ALTA'],
  ['V-02', 'Formulario', 'DNI', 'No puede existir ya con OTRO nombre en Clientes.', 'Ese DNI ya está registrado a nombre de otra persona.', 'BLOQUEA', 'ALTA'],
  ['V-03', 'Formulario', 'CUIL', '11 dígitos, prefijo 20/23/24/27, dígito verificador módulo 11 correcto, y los 8 centrales deben coincidir con el DNI.', 'El CUIL no es válido o no corresponde al DNI ingresado.', 'BLOQUEA', 'ALTA'],
  ['V-04', 'Formulario', 'Correo', 'Formato válido CON dominio de nivel superior. Rechazar "@gmail" sin ".com".', 'El correo no es válido. Verificá que termine en .com, .ar, etc.', 'BLOQUEA', 'ALTA'],
  ['V-05', 'Formulario', 'Correo', 'Si el correo normalizado ya existe con otro DNI → marcar como posible duplicado.', 'Este correo ya figura para otro solicitante.', 'ADVIERTE', 'ALTA'],
  ['V-06', 'Formulario', 'Teléfono', 'Teléfono argentino válido: normalizar a E.164 (+54…), 10 dígitos (código de área que empiece en 11/2/3 + número); rechazar números falsos (todos iguales). Aplica al solicitante y a ambas referencias.', 'Ingresá un teléfono argentino válido (10 dígitos: código de área + número, sin 0 ni 15).', 'BLOQUEA', 'MEDIA'],
  ['V-07', 'Formulario', 'Teléfono', 'Si el teléfono normalizado ya existe con otro DNI → marcar como posible duplicado.', 'Este teléfono ya figura para otro solicitante.', 'ADVIERTE', 'ALTA'],
  ['V-08', 'Formulario', 'Fotos DNI', 'Frente y dorso obligatorios.', 'Subí ambas fotos del DNI, nítidas y completas.', 'BLOQUEA', 'MEDIA'],
  ['V-09', 'Aprobación', 'Monto', 'Monto solicitado ≤ Efectivo disponible. Nunca permitir efectivo negativo.', 'No hay fondos suficientes para aprobar este préstamo.', 'BLOQUEA', 'ALTA'],
  ['V-10', 'Aprobación', 'Monto', 'Exposición total del cliente ≤ 10% del fondo.', 'Este cliente superaría el tope de concentración del 10%.', 'BLOQUEA', 'ALTA'],
  ['V-11', 'Aprobación', 'BCRA', 'Verificación BCRA obligatoria. Si Decisión = RECHAZAR → no aprobar.', 'El BCRA marca RECHAZAR. Se requiere autorización expresa.', 'BLOQUEA', 'ALTA'],
  ['V-12', 'Aprobación', 'Duplicado', 'Si comparte correo o teléfono con otro cliente, sumar ambas exposiciones para V-10.', 'Contacto compartido detectado: se agrupan las exposiciones.', 'BLOQUEA', 'ALTA'],
  ['V-13', 'Aprobación', 'Plazo', 'Plazo válido: 15, 30, 60 o 90 días. Tasa derivada del plazo, no se carga a mano.', 'Plazo inválido.', 'BLOQUEA', 'MEDIA'],
  ['V-14', 'Cálculo', 'Días de atraso', 'Si Estado = PAGADO → días de atraso = MAX(0, Fecha de Pago − Vencimiento).', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-15', 'Cálculo', 'Mora', 'No acumular mora sobre préstamos con saldo cero.', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-16', 'Cálculo', 'Estado', 'Estado se DERIVA del saldo y la fecha. Nunca se escribe a mano.', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-17', 'Cálculo', 'Total Pagado', 'Total Pagado se calcula con SUMIF sobre la hoja Pagos.', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-18', 'Recordatorios', 'Filtro', 'Excluir del listado todo préstamo con Estado = PAGADO.', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-19', 'Integridad', 'Clientes', 'No crear cliente sin nombre Y sin DNI.', '—', 'BLOQUEA', 'ALTA'],
  ['V-20', 'Integridad', 'Préstamos', 'Todo préstamo debe tener un ID Cliente existente en Clientes.', '—', 'BLOQUEA', 'ALTA'],
  ['V-21', 'Integridad', 'Pagos', 'SUM(Pagos por préstamo) ≤ Total a Pagar del préstamo.', 'El pago excede el saldo pendiente.', 'BLOQUEA', 'MEDIA'],
  ['V-22', 'Integridad', 'Migración', 'Al migrar, comparar cantidad de filas origen vs destino por hoja y abortar si difiere.', '—', 'BLOQUEA', 'ALTA'],
  ['V-23', 'Desembolso', 'Firma', 'Advertir si se desembolsa con Estado de Firma = PENDIENTE.', 'El contrato no está firmado. ¿Desembolsar igual?', 'ADVIERTE', 'ALTA'],
  ['V-24', 'Envío', 'Correo', 'Antes de enviar, verificar Correo válido = SÍ. Si no, registrar en Errores y avisar.', 'No se puede enviar: el correo del cliente es inválido.', 'BLOQUEA', 'ALTA'],
  ['V-26', 'Formulario', 'Compromiso de pago', 'Acuse explícito obligatorio: devolución total al vencimiento, recargo por mora, acciones legales ante el impago, comunicación/plan de pago ante atrasos (condición para préstamos futuros), titularidad del préstamo (es a su nombre y de su exclusiva responsabilidad pagarlo aunque el dinero lo reciba un tercero), confirmación de referencias (mayores de 18, WhatsApp válido, contactables si no se ubica al solicitante) y consentimiento de datos (captura y almacenamiento de su información, Ley 25.326).', 'Debe aceptar los compromisos de pago para enviar la solicitud.', 'BLOQUEA', 'ALTA'],
  ['V-27', 'Formulario', 'Referencias', 'Tres referencias obligatorias (1.ª familiar no conviviente, 2.ª no familiar, 3.ª adicional de confianza) con nombre (mín. 10 caracteres), vínculo y teléfono/WhatsApp argentino válido. Cada referencia debe ser mayor de 18 años y queda autorizada a ser contactada si no se logra comunicar con el solicitante (se acusa en el compromiso, V-26).', 'Completá las tres referencias con nombre (mín. 10 caracteres) y un teléfono/WhatsApp argentino válido.', 'BLOQUEA', 'MEDIA'],
  ['V-28', 'Formulario', 'Referencias', 'El teléfono de una referencia no puede ser igual al del solicitante ni repetirse entre las tres referencias.', 'El teléfono de una referencia no puede ser el del solicitante ni repetirse entre referencias.', 'BLOQUEA', 'MEDIA'],
  ['V-29', 'Formulario', 'Monto', 'El monto no puede superar el tope configurable (por defecto $500.000).', 'El monto máximo por préstamo es $500.000.', 'BLOQUEA', 'ALTA'],
  ['V-30', 'Formulario', 'Monto/Plazo', 'El plazo/tasa/cuotas se DERIVAN del monto: ≤$150.000→elige 15d/25% o 30d/50% (1 cuota); $150.000–$299.999→30d/50%/1; ≥$300.000→90d/100% en 3 a 6 cuotas mensuales (según el monto).', 'El plazo se calcula según el monto.', 'BLOQUEA', 'ALTA'],
  ['V-31', 'Alta', 'Cuotas', 'Préstamo grande (≥$300.000): cronograma de 3 a 6 cuotas mensuales según el monto (cada cuota ≈ ≤ la "Cuota manejable objetivo"), cada una = Total÷nº.', '—', 'AUTOMÁTICO', 'ALTA'],
  ['V-32', 'Aprobación', 'Monto', 'Escalera de graduación: el monto ≤ límite por historial de repago del prestatario. Para subir de nivel hay que haber DEVUELTO A TIEMPO un préstamo cuyo Capital sea ≥ el límite del nivel anterior (muchos préstamos chicos NO promueven). Los atrasos GRADÚAN la escalera: ≤3 días la congelan, 4–15 días bajan un nivel (recuperable con repagos a tiempo), >15 días o un préstamo VENCIDO sin pagar reinician a Inicial.', 'Supera el límite por historial del prestatario. Se amplía devolviendo a tiempo un préstamo de al menos el tope actual (no basta con montos chicos), o con «Anular límites».', 'BLOQUEA', 'ALTA'],
  ['V-33', 'Formulario y Aprobación', 'Cliente', 'Cliente BLOQUEADO (columna «Bloqueado» = SÍ en Clientes): se rechaza toda solicitud y aprobación que coincida por correo, DNI, CUIL o teléfono. ABSOLUTO: no se anula con «Anular límites». Desbloquear = vaciar la columna «Bloqueado».', 'No es posible procesar solicitudes para este cliente. Ante cualquier duda, comunicate con el prestamista.', 'BLOQUEA', 'ALTA'],
  ['V-34', 'Aprobación', 'Referencias', 'Al menos UNA referencia debe estar VALIDADA (casilla «Ref 1/2/3 Validada?» = SÍ) en «Nuevos Prestatarios» antes de aprobar/otorgar el préstamo. No se anula con «Anular límites».', 'Validá al menos una referencia antes de aprobar el préstamo.', 'BLOQUEA', 'ALTA'],
  ['V-35', 'Formulario', 'Nombre', 'El nombre del solicitante y el de cada referencia deben tener al menos 10 caracteres.', 'El nombre debe tener al menos 10 caracteres.', 'BLOQUEA', 'MEDIA'],
  ['V-36', 'Formulario y Aprobación', 'Cuenta de terceros', 'Si el dinero se recibe en una cuenta que NO es del solicitante (métodos distintos de Efectivo), es OBLIGATORIO declarar al titular: nombre (mín. 10 caracteres), DNI válido, correo válido, teléfono válido y fotos del DNI (frente y dorso). El DNI, el correo y el teléfono del titular deben ser DISTINTOS de los del solicitante (el nombre puede coincidir). El titular será notificado y recibirá una copia del contrato. Antes de aprobar, el titular debe CONFIRMAR su conformidad (casilla «Titular acepta?» en Nuevos Prestatarios, pedible con «Avisar al titular 📲»): ABSOLUTO, no se anula con «Anular límites». Sin estos datos la solicitud NO se procesa.', 'Para enviar el dinero a la cuenta de un tercero, completá los datos del titular (nombre, DNI, correo, teléfono y fotos del DNI) y obtené su conformidad. Sin esta información el préstamo no puede procesarse.', 'BLOQUEA', 'ALTA'],
  ['V-37', 'Formulario', 'Cuenta destino', 'La cuenta destino (alias, CBU o CVU donde se recibe el dinero) es obligatoria para todo método que no sea Efectivo.', 'Ingresá la cuenta (alias, CBU o CVU) donde vas a recibir el dinero.', 'BLOQUEA', 'MEDIA'],
  ['V-38', 'Formulario y Aprobación', 'Referencias', 'A lo sumo UNA de las tres referencias puede ser cliente existente de Impulso Crédito (coincidencia del teléfono normalizado contra «Clientes», en cualquier casillero). Dos o más referencias-cliente → se bloquea el envío y la aprobación. No se anula con «Anular límites».', 'Como máximo una de tus referencias puede ser cliente nuestro. Reemplazá alguna referencia por una persona que no sea cliente.', 'BLOQUEA', 'ALTA'],
  ['V-39', 'Formulario y Aprobación', 'Anti-fraude', 'Máximo configurable («Máximo de personas por dispositivo/ubicación», por defecto 2) de personas DISTINTAS (por DNI) que comparten la misma IP (ventana en días), huella/token del dispositivo, ubicación GPS (radio en metros) o domicilio declarado normalizado. Bloquea el envío del formulario y la aprobación detallando cada señal excedida, su valor y la cantidad de personas; al solicitante no se le muestran los DNI de terceros. El detalle al PRESTAMISTA incluye además los préstamos vigentes y su estado de cada persona conectada. También se evalúa (solo como ADVERTENCIA, nunca bloquea) al registrarse un prospecto, y el aviso «Nuevo prospecto» incluye el detalle. Se anula con «Anular límites» SOLO en la aprobación. Interruptor: «Límite por dispositivo/ubicación (SÍ/NO)». Además, SOLO como información al prestamista (nunca bloquea): se compara el domicilio declarado contra el del DNI (hoja «Datos DNI (OCR)») y se informa COINCIDE / POSIBLE / NO COINCIDE en la columna de alerta, el correo de aviso y la aprobación. Sin fila de OCR no se informa nada, y este cotejo NO suma al conteo de personas.', 'Se superó el máximo de personas que pueden solicitar desde el mismo dispositivo o ubicación.', 'BLOQUEA', 'ALTA'],
  ['V-40', 'Formulario', 'Anti-fraude', 'Mapa informativo de CONEXIONES POR TELÉFONO del solicitante o prospecto: referencias que son clientes, clientes que comparten su teléfono o lo listan como referencia, referencias compartidas con otros prestatarios y coincidencias con la hoja «Prospectos» — con el estado de los préstamos (vigentes y saldo) de cada cliente conectado. Solo para el prestamista: correo de aviso, columna «Conexiones por teléfono» en Nuevos Prestatarios y columna «Alertas (V-39/V-40)» en Prospectos. No bloquea.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-41', 'Formulario y Aprobación', 'Anti-fraude', 'Si un cliente está marcado como FRAUDULENTO («Fraude» = SÍ en «Clientes»), toda nueva solicitud CONECTADA con él se informa al prestamista como ADVERTENCIA: mismo domicilio (normalizado), mismo teléfono, mismo correo o DNI, el cliente marcado lo tiene como referencia o viceversa, una referencia coincide con el cliente marcado, o comparte teléfono con una referencia suya. Se detalla cada conexión y el estado de los préstamos del cliente marcado. Solo para el prestamista: columna «Alerta de fraude» en «Nuevos Prestatarios» y correo de aviso (en rojo). La aprobación la re-evalúa. NUNCA bloquea ni se anula con «Anular límites».', '—', 'ADVIERTE', 'ALTA'],
  ['V-42', 'Formulario y Aprobación', 'Riesgo temporal', 'Advierte (nunca bloquea) cuando la fecha de la solicitud o la de vencimiento cae en un feriado nacional (hoja «Feriados»), dentro de la semana de un feriado (ventana configurable, por defecto ±3 días) o en enero/febrero (meses de vacaciones). Solo para el prestamista: columna «Alerta de feriado» en «Nuevos Prestatarios», correo de aviso y aviso al aprobar. Configurable en «Configuración»: «Alerta de feriados (SÍ/NO)», «Días alrededor de feriado (ventana)», «Marcar enero/febrero como vacaciones (SÍ/NO)». También suma al recuento «⚠ Alertas» junto al nombre.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-43', 'Formulario', 'Anti-fraude', 'Velocidad de re-préstamo / rotación: advierte (nunca bloquea) si el solicitante pide teniendo préstamos VIGENTES o VENCIDOS, o si vuelve a pedir pocos días después de su último préstamo («Umbral de re-préstamo (días)», por defecto 7). Señal de posible sobreendeudamiento o rotación de deuda; informativa para el prestamista. Reutiliza los datos ya cargados de «Prestatarios».', '—', 'ADVIERTE', 'MEDIA'],
  ['V-44', 'Formulario', 'Anti-fraude', 'Solicitud duplicada: advierte si ya existe OTRA solicitud PENDIENTE (ni verificada ni rechazada) en «Nuevos Prestatarios» con el mismo DNI, teléfono o correo. Detecta reenvíos o intentos múltiples en paralelo. No bloquea.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-46', 'Formulario', 'Cuenta destino', 'Integridad de la cuenta destino (acompaña a V-37): valida el dígito verificador del CBU/CVU (22 dígitos) y el formato del alias. Advierte (no bloquea) si la cuenta parece mal copiada, para evitar transferencias a una cuenta equivocada.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-47', 'Formulario', 'Correo', 'Reputación del dominio de correo: advierte si el correo usa un dominio desechable/temporal conocido (configurable en «Dominios desechables») o si el dominio se parece por un carácter a un proveedor conocido (posible typo, p. ej. gmial.com). No bloquea.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-49', 'Formulario', 'Anti-fraude', 'Nombre casi idéntico: advierte si el nombre del solicitante coincide o se parece (distancia ≤ 2) al de otro cliente con OTRO DNI, o a un cliente bloqueado/fraudulento (posible fraccionamiento de identidad o evasión por cambio mínimo de grafía). Informativo para el prestamista; no bloquea.', '—', 'ADVIERTE', 'MEDIA'],
  ['V-54', 'Formulario y Aprobación', 'Riesgo', 'Cliente marcado ALTO RIESGO por el marcado diario (3am): historial de pago (préstamo vencido/en plan/congelado, impago previo o atraso crónico) y BCRA cuando «BCRA (comprimido)» está cargado. Al solicitar, se informa al prestamista y suma al recuento «⚠ Alertas». ADVISORIA — nunca bloquea. La casilla «Alto riesgo» en «Clientes» la gestiona el disparador (menú ▸ Instalar marcado de ALTO RIESGO); no editar a mano.', '—', 'ADVIERTE', 'ALTA'],
];

/* ==================== VALIDADORES DE CAMPO ==================== */
// Funciones puras: reciben el valor crudo y devuelven { ok, norm, msg }.

/** V-01 — DNI: solo dígitos, 7 u 8 de longitud. */
function vDni_(v) {
  const n = normDni_(v);
  if (!n) return { ok: false, norm: '', msg: 'El DNI es obligatorio.' };
  if (n.length < 7 || n.length > 8) return { ok: false, norm: n, msg: 'Ingresá un DNI válido (7 u 8 dígitos, sin puntos).' };
  return { ok: true, norm: n, msg: '' };
}

/** V-04 — Correo: formato válido CON dominio de nivel superior (rechaza "@gmail"). */
function vEmail_(v) {
  const n = normEmail_(v);
  if (!n) return { ok: false, norm: '', msg: 'El correo electrónico es obligatorio.' };
  // Requiere al menos un punto con TLD de 2+ letras después de la @.
  if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(n)) {
    return { ok: false, norm: n, msg: 'El correo no es válido. Verificá que termine en .com, .ar, etc.' };
  }
  return { ok: true, norm: n, msg: '' };
}

/** V-06 — Teléfono: normaliza a E.164 argentino (+54 + 10 dígitos). */
function normPhoneE164_(v) {
  let d = String(v == null ? '' : v).replace(/\D/g, '');
  if (!d) return '';
  if (d.length > 10 && d.indexOf('54') === 0) d = d.slice(2); // quita código de país
  if (d.length === 11 && d.charAt(0) === '9') d = d.slice(1);  // quita prefijo móvil "9"
  if (d.length !== 10) return '';                              // debe quedar área+número = 10
  if (!/^[123]/.test(d)) return '';                            // cód. de área argentino: 11 / 2… / 3…
  if (/^(\d)\1{9}$/.test(d)) return '';                        // rechaza números falsos (todos iguales)
  return '+54' + d;
}
function vPhone_(v) {
  const e164 = normPhoneE164_(v);
  if (!e164) return { ok: false, norm: '', msg: 'Ingresá un teléfono argentino válido (10 dígitos: código de área + número, sin 0 ni 15).' };
  return { ok: true, norm: e164, msg: '' };
}

/** Dígito verificador de CUIL/CUIT desde los 10 primeros dígitos (módulo 11). Devuelve 0-9.
 *  (Distinto de cuilCheckDigit_(prefix, dni) de LoanManagerV2.gs — no lo pisa.) */
function cuilDv_(first10) {
  const mult = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2];
  let s = 0;
  for (let i = 0; i < 10; i++) s += parseInt(first10.charAt(i), 10) * mult[i];
  let r = 11 - (s % 11);
  if (r === 11) r = 0;
  if (r === 10) r = 9;
  return r;
}
/** V-03 — CUIL: 11 dígitos, prefijo válido, DV módulo 11 y 8 centrales = DNI. */
function vCuil_(v, dni) {
  const c = String(v == null ? '' : v).replace(/\D/g, '');
  if (!c) return { ok: false, norm: '', msg: 'El CUIL es obligatorio.' };
  if (c.length !== 11) return { ok: false, norm: c, msg: 'El CUIL debe tener 11 dígitos.' };
  if (CUIL_PREFIXES.indexOf(c.slice(0, 2)) < 0) return { ok: false, norm: c, msg: 'El CUIL no es válido o no corresponde al DNI ingresado.' };
  if (cuilDv_(c.slice(0, 10)) !== parseInt(c.charAt(10), 10)) return { ok: false, norm: c, msg: 'El CUIL no es válido o no corresponde al DNI ingresado.' };
  const dn = normDni_(dni);
  if (dn && c.slice(2, 10) !== dn.padStart(8, '0')) {
    return { ok: false, norm: c, msg: 'El CUIL no es válido o no corresponde al DNI ingresado.' };
  }
  return { ok: true, norm: c, msg: '' };
}

/* ============ DIRECTORIO "Clientes" (esquema extendido) ============ */
// Resolución de columnas por nombre de encabezado — robusta al reordenamiento.
let _clientesHdrCache = null;
function clientesHeaderMap_() {
  if (_clientesHdrCache) return _clientesHdrCache;
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS), map = {};
  if (sh && sh.getLastColumn() >= 1) {
    sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach((h, i) => {
      const k = String(h).trim(); if (k) map[k] = i + 1;
    });
  }
  _clientesHdrCache = map; return map;
}
function invalidateClientesHdrCache_() { _clientesHdrCache = null; }
function ccol_(name, fallback) { return clientesHeaderMap_()[name] || fallback || 0; }

/** Normaliza un nombre para comparación (minúsculas, sin acentos, espacios colapsados). */
function normName_(v) {
  return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

/** V-39 — normaliza una dirección para comparación: minúsculas, sin acentos,
 *  puntuación → espacio, espacios colapsados. '' si queda demasiado corta para comparar. */
function normAddress_(v) {
  const n = String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/[^a-z0-9ñ]+/g, ' ').replace(/\s+/g, ' ').trim();
  return n.length >= 8 ? n : '';
}

/** Distancia de Levenshtein con tope: devuelve max+1 apenas lo supera (corte
 *  temprano). Genérica — reutilizable por otros cotejos difusos (p. ej. nombres). */
function levenshtein_(a, b, max) {
  a = String(a == null ? '' : a); b = String(b == null ? '' : b); max = max || 2;
  if (Math.abs(a.length - b.length) > max) return max + 1;
  let prev = [];
  for (let j = 0; j <= b.length; j++) prev.push(j);
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    let best = i;
    for (let j = 1; j <= b.length; j++) {
      cur.push(Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)));
      if (cur[j] < best) best = cur[j];
    }
    if (best > max) return max + 1;
    prev = cur;
  }
  return prev[b.length];
}

/* ========== NUEVOS CONTROLES ADVISORIOS ANTI-FRAUDE / MAL PROSPECTO (V-43…V-49) ==========
 * Todos ADVIERTEN (nunca bloquean) y son fail-open: el llamador los envuelve en try/catch.
 * PERFORMANCE: reutilizan los cachés memoizados que la solicitud ya cargó
 * (clientesRows_, prestamosPorCliente_) → O(n) sobre arreglos en memoria, SIN lecturas extra de
 * hojas, salvo V-44 que hace UNA sola lectura por lote de «Nuevos Prestatarios» (memoizada). */

/** Dígito verificador de un bloque de CBU/CVU (algoritmo estándar módulo 10 con pesos). */
function cbuCheckDigit_(digits, weights) {
  let s = 0;
  for (let i = 0; i < weights.length; i++) s += (+digits.charAt(i)) * weights[i];
  return (10 - (s % 10)) % 10;
}
/** ¿El texto es un CBU/CVU (22 dígitos) con ambos dígitos verificadores correctos? */
function isValidCbu_(raw) {
  const d = String(raw || '').replace(/\D/g, '');
  if (d.length !== 22) return false;
  const b1 = d.slice(0, 8), b2 = d.slice(8);
  const v1 = cbuCheckDigit_(b1, [7, 1, 3, 9, 7, 1, 3]);
  const v2 = cbuCheckDigit_(b2, [3, 9, 7, 1, 3, 9, 7, 1, 3, 9, 7, 1, 3]);
  return (+b1.charAt(7) === v1) && (+b2.charAt(13) === v2);
}
/** V-46 — valida la cuenta destino declarada (alias/CBU/CVU). O(1). {ok, kind, msg}. */
function vCuentaDestino_(txt) {
  const t = String(txt || '').trim();
  if (!t) return { ok: true, kind: '', msg: '' };             // vacío lo maneja V-37
  const digits = t.replace(/\D/g, '');
  // Parece CBU/CVU (mayormente dígitos, ≥ 20) → validar dígitos verificadores.
  if (/^[\d\s.\-]+$/.test(t) && digits.length >= 20) {
    if (digits.length !== 22) return { ok: false, kind: 'CBU/CVU', msg: 'El CBU/CVU debe tener 22 dígitos (tiene ' + digits.length + ').' };
    return isValidCbu_(digits)
      ? { ok: true, kind: 'CBU/CVU', msg: '' }
      : { ok: false, kind: 'CBU/CVU', msg: 'El CBU/CVU (22 dígitos) no pasa el dígito verificador: revisá que esté bien copiado.' };
  }
  // Si no, se asume alias: formato laxo (6 a 20 caracteres: letras, dígitos y . - _).
  if (!/^[a-z0-9][a-z0-9.\-_]{4,19}$/i.test(t))
    return { ok: false, kind: 'alias', msg: 'El alias no tiene un formato válido (6 a 20 caracteres: letras, números, punto o guion).' };
  return { ok: true, kind: 'alias', msg: '' };
}

/** V-47 — dominios de correo desechables conocidos (lista interna; se amplía con «Dominios desechables»). */
const DISPOSABLE_EMAIL_DOMAINS_ = {
  'mailinator.com': 1, 'guerrillamail.com': 1, '10minutemail.com': 1, 'tempmail.com': 1, 'temp-mail.org': 1,
  'yopmail.com': 1, 'getnada.com': 1, 'trashmail.com': 1, 'sharklasers.com': 1, 'maildrop.cc': 1,
  'throwawaymail.com': 1, 'fakeinbox.com': 1, 'dispostable.com': 1, 'mailnesia.com': 1, 'mohmal.com': 1,
  'tempr.email': 1, 'emailondeck.com': 1, 'mailcatch.com': 1, 'spam4.me': 1, 'burnermail.io': 1,
};
/** Proveedores comunes para detectar typos de dominio (distancia ≤ 1). */
const COMMON_EMAIL_DOMAINS_ = ['gmail.com', 'hotmail.com', 'outlook.com', 'yahoo.com', 'yahoo.com.ar',
  'live.com', 'icloud.com', 'protonmail.com'];
/** ¿`a` y `b` difieren solo por un intercambio de dos caracteres adyacentes? (p. ej. gmial/gmail) */
function isAdjTranspose_(a, b) {
  if (a.length !== b.length) return false;
  const diff = [];
  for (let i = 0; i < a.length; i++) if (a.charAt(i) !== b.charAt(i)) { diff.push(i); if (diff.length > 2) return false; }
  return diff.length === 2 && diff[1] === diff[0] + 1 &&
    a.charAt(diff[0]) === b.charAt(diff[1]) && a.charAt(diff[1]) === b.charAt(diff[0]);
}
/** V-47 — correo de dominio desechable o parecido por un carácter a un proveedor conocido. {disposable, typo, msg} | null. */
function emailDomainRisk_(emailNorm) {
  const e = String(emailNorm || '');
  const at = e.lastIndexOf('@');
  if (at < 0) return null;
  const domain = e.slice(at + 1);
  if (!domain) return null;
  // Desechables: lista interna + override de «Configuración» (opcional).
  let extra = '';
  try { extra = String(getSetting_('Dominios desechables') || ''); } catch (e2) { extra = ''; }
  let extraHit = false;
  if (extra) extra.split(/[,\s;]+/).forEach(d => { if (d && d.trim().toLowerCase() === domain) extraHit = true; });
  if (DISPOSABLE_EMAIL_DOMAINS_[domain] || extraHit)
    return { disposable: true, typo: '', msg: 'Correo de dominio desechable (' + domain + ').' };
  // Typo de proveedor conocido (p. ej. gmial.com, hotmai.com).
  for (let i = 0; i < COMMON_EMAIL_DOMAINS_.length; i++) {
    const good = COMMON_EMAIL_DOMAINS_[i];
    if (domain !== good && (levenshtein_(domain, good, 1) <= 1 || isAdjTranspose_(domain, good)))
      return { disposable: false, typo: good, msg: 'Dominio de correo parecido a «' + good + '» (¿typo?): ' + domain + '.' };
  }
  return null;
}

/** V-49 — nombres casi idénticos con OTRO DNI (fraccionamiento de identidad) o parecidos a un
 *  cliente bloqueado/fraudulento. O(n) sobre el caché ya cargado de Clientes, con poda O(1) por
 *  longitud (levenshtein_ corta temprano). {texts:[...]}. */
function nombreCasiIgual_(name, dniNorm) {
  const out = [];
  const a = normName_(name);
  if (!a || a.length < 10) return { texts: out };
  const rows = clientesRows_();
  for (let i = 0; i < rows.length && out.length < 5; i++) {
    const o = rows[i];
    if (o.dniNorm && o.dniNorm === dniNorm) continue;         // misma persona: no es duplicado
    const b = normName_(o.name);
    if (!b || Math.abs(b.length - a.length) > 2) continue;    // poda por longitud (O(1))
    const mark = o.fraude ? ' 🚩' : (o.bloqueado ? ' 🚫' : '');
    if (b === a) out.push('Mismo nombre con otro DNI: ' + (o.id || '¿?') + mark);
    else if (levenshtein_(a, b, 2) <= 2) out.push('Nombre casi igual a ' + (o.id || '¿?') + mark + ' («' + String(o.name || '').trim() + '»)');
  }
  return { texts: out };
}

/** V-43 — velocidad de re-préstamo / rotación. Reutiliza prestamosPorCliente_ (ya en caché por
 *  V-40/V-41): O(1) tras esa única lectura. {texts:[...]}. */
function velocidadReprestamo_(clientId) {
  const out = [];
  const id = String(clientId || '').trim();
  if (!id) return { texts: out };
  const loans = prestamosPorCliente_()[id] || [];
  if (!loans.length) return { texts: out };
  const vencidos = loans.filter(l => l.estado === ST.OVERDUE).length;
  const vigentes = loans.filter(l => l.estado !== ST.PAID && l.estado !== ST.CLEARED).length;
  if (vencidos > 0) out.push('pide con ' + vencidos + ' préstamo(s) VENCIDO(s)');
  else if (vigentes > 0) out.push('pide con ' + vigentes + ' préstamo(s) vigente(s)');
  // Re-préstamo rápido: días desde el último préstamo ≤ umbral.
  const win = Math.max(0, parseInt(String(getSetting_('Umbral de re-préstamo (días)') || '7'), 10) || 0);
  if (win > 0) {
    const times = loans.map(l => (l.fecha instanceof Date) ? l.fecha.getTime() : NaN).filter(isFinite);
    if (times.length) {
      const dias = Math.floor((Date.now() - Math.max.apply(null, times)) / 86400000);
      if (dias >= 0 && dias <= win) out.push('último préstamo hace ' + dias + ' día(s)');
    }
  }
  return { texts: out };
}

/** Filas PENDIENTES de «Nuevos Prestatarios» (ni verificadas ni rechazadas), normalizadas.
 *  UNA lectura por ejecución (memoizada), para V-44. */
let _nuevosPendientesCache = null;
function invalidateNuevosPendientes_() { _nuevosPendientesCache = null; }
function nuevosPendientes_() {
  if (_nuevosPendientesCache) return _nuevosPendientesCache;
  _nuevosPendientesCache = [];
  const sh = getSS_().getSheetByName(CFG.SHEETS.NEW);
  if (!sh || sh.getLastRow() < 2) return _nuevosPendientesCache;
  const H = headerMap_(sh);
  const cDni = H['DNI'] || 0, cTel = H['Teléfono'] || 0, cCor = H['Correo'] || 0,
    cVer = H['Verificado?'] || 0, cRech = H['Rechazar?'] || 0;
  const width = Math.max(cDni, cTel, cCor, cVer, cRech);
  if (!width) return _nuevosPendientesCache;
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  const truthy = v => v === true || /^(sí|si|true|verdadero|x)$/i.test(String(v == null ? '' : v).trim());
  _nuevosPendientesCache = data.map((r, i) => ({
    row: i + 2,
    dniNorm: normDni_(cDni ? r[cDni - 1] : ''),
    phoneNorm: normPhoneE164_(cTel ? r[cTel - 1] : ''),
    emailNorm: normEmail_(cCor ? r[cCor - 1] : ''),
    verificado: cVer ? truthy(r[cVer - 1]) : false,
    rechazado: cRech ? truthy(r[cRech - 1]) : false,
  })).filter(o => !o.verificado && !o.rechazado && (o.dniNorm || o.phoneNorm || o.emailNorm));
  return _nuevosPendientesCache;
}
/** V-44 — ¿cuántas OTRAS solicitudes pendientes comparten la identidad? */
function solicitudPendienteDuplicada_(dniNorm, phoneNorm, emailNorm) {
  return nuevosPendientes_().filter(o =>
    (dniNorm && o.dniNorm === dniNorm) ||
    (phoneNorm && o.phoneNorm === phoneNorm) ||
    (emailNorm && o.emailNorm === emailNorm)).length;
}

/**
 * Lee todas las filas de Clientes como objetos {id,name,email,dni,phone,row}.
 * Memoizado por ejecución (_clientesRowsCache): en una solicitud se llama 5+
 * veces (clienteByDni_, dniBelongsToOtherName_, emailDupOtherDni_,
 * phoneDupOtherDni_, clientExposure_). El caché se invalida en cada escritura a
 * "Clientes" (invalidateClientesRows_), por lo que el resultado es idéntico.
 */
let _clientesRowsCache = null;
function invalidateClientesRows_() { _clientesRowsCache = null; }
function clientesRows_() {
  if (_clientesRowsCache) return _clientesRowsCache;
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS);
  if (!sh || sh.getLastRow() < 2) { _clientesRowsCache = []; return _clientesRowsCache; }
  const cId = ccol_('ID Cliente', 1), cName = ccol_('Nombre', 2), cEmail = ccol_('Correo', 3),
    cDni = ccol_('DNI', 4), cPhone = ccol_('Teléfono', 5), cDniN = ccol_('DNI (norm)', 6),
    cEmailN = ccol_('Correo (norm)', 7), cPhoneN = ccol_('Teléfono (norm)', 8), cCuil = ccol_('CUIL', 12),
    cAddr = ccol_('Dirección', 13),
    cR1N = ccol_('Ref 1 Nombre', 0), cR1R = ccol_('Ref 1 Vínculo', 0), cR1P = ccol_('Ref 1 Teléfono', 0),
    cR2N = ccol_('Ref 2 Nombre', 0), cR2R = ccol_('Ref 2 Vínculo', 0), cR2P = ccol_('Ref 2 Teléfono', 0),
    cR3N = ccol_('Ref 3 Nombre', 0), cR3R = ccol_('Ref 3 Vínculo', 0), cR3P = ccol_('Ref 3 Teléfono', 0),
    cBloq = ccol_('Bloqueado', 0), cBloqM = ccol_('Motivo de bloqueo', 0),
    cNoRec = ccol_('Recordatorios desactivados', 0),
    cFraude = ccol_('Fraude', 0), cFraudeM = ccol_('Motivo de fraude', 0),
    cAlto = ccol_('Alto riesgo', 0), cAltoM = ccol_('Motivo alto riesgo', 0),
    cPay = ccol_('Forma de Pago', 0);
  const width = Math.max(cId, cName, cEmail, cDni, cPhone, cDniN, cEmailN, cPhoneN, cCuil, cAddr,
    cR1N, cR1R, cR1P, cR2N, cR2R, cR2P, cR3N, cR3R, cR3P, cBloq, cBloqM, cNoRec, cFraude, cFraudeM, cAlto, cAltoM, cPay);
  const cell = (r, c) => c ? String(r[c - 1] || '').trim() : '';
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  _clientesRowsCache = data.map((r, i) => ({
    id: String(r[cId - 1] || '').trim(),
    name: r[cName - 1], email: r[cEmail - 1], dni: r[cDni - 1], phone: r[cPhone - 1],
    cuil: cCuil ? String(r[cCuil - 1] || '').trim() : '',
    address: cAddr ? String(r[cAddr - 1] || '').trim() : '',
    ref1Name: cell(r, cR1N), ref1Rel: cell(r, cR1R), ref1Phone: cell(r, cR1P),
    ref2Name: cell(r, cR2N), ref2Rel: cell(r, cR2R), ref2Phone: cell(r, cR2P),
    ref3Name: cell(r, cR3N), ref3Rel: cell(r, cR3R), ref3Phone: cell(r, cR3P),
    dniNorm: normDni_(r[cDniN - 1] || r[cDni - 1]),
    emailNorm: normEmail_(r[cEmailN - 1] || r[cEmail - 1]),
    // Re-normaliza SIEMPRE: la columna "Teléfono (norm)" puede traer errores de fórmula
    // ('#VALUE!') o dígitos con marcas bidi, que usados tal cual dejaban al cliente
    // invisible para V-07/V-12/V-38/V-40. normPhoneE164_ los limpia o cae al crudo.
    phoneNorm: normPhoneE164_(r[cPhoneN - 1]) || normPhoneE164_(r[cPhone - 1]),
    bloqueado: (function () { const v = cell(r, cBloq).toUpperCase(); return v === 'SÍ' || v === 'SI'; })(),
    bloqueoMotivo: cell(r, cBloqM),
    sinRecordatorios: (function () { const v = cNoRec ? r[cNoRec - 1] : ''; return v === true || /^(sí|si|true|verdadero)$/i.test(String(v == null ? '' : v).trim()); })(),
    fraude: (function () { const v = cFraude ? r[cFraude - 1] : ''; return v === true || /^(sí|si|true|verdadero)$/i.test(String(v == null ? '' : v).trim()); })(),
    fraudeMotivo: cell(r, cFraudeM),
    altoRiesgo: (function () { const v = cAlto ? r[cAlto - 1] : ''; return v === true || /^(sí|si|true|verdadero)$/i.test(String(v == null ? '' : v).trim()); })(),
    altoRiesgoMotivo: cell(r, cAltoM),
    payMethod: cell(r, cPay),
    row: i + 2,
  })).filter(o => o.id || o.dniNorm || o.emailNorm);
  return _clientesRowsCache;
}

/** Busca un cliente por DNI normalizado. */
function clienteByDni_(dniNorm) {
  if (!dniNorm) return null;
  const hit = clientesRows_().filter(o => o.dniNorm === dniNorm);
  return hit.length ? hit[0] : null;
}
/** V-02 — ¿el DNI ya pertenece a OTRO nombre? */
function dniBelongsToOtherName_(dniNorm, name) {
  const c = clienteByDni_(dniNorm);
  if (!c) return false;
  const a = normName_(name);
  return !!a && !!normName_(c.name) && normName_(c.name) !== a;
}
/** V-05 — clientes que comparten el correo con OTRO DNI. */
function emailDupOtherDni_(emailNorm, dniNorm) {
  if (!emailNorm) return [];
  return clientesRows_().filter(o => o.emailNorm === emailNorm && o.dniNorm && o.dniNorm !== dniNorm);
}
/** V-07 — clientes que comparten el teléfono con OTRO DNI. */
function phoneDupOtherDni_(phoneNorm, dniNorm) {
  if (!phoneNorm) return [];
  return clientesRows_().filter(o => o.phoneNorm === phoneNorm && o.dniNorm && o.dniNorm !== dniNorm);
}
/** V-38 — cliente EXISTENTE cuyo teléfono normalizado coincide con el de una referencia.
 *  Excluye al propio solicitante (ese caso ya lo bloquea V-28). null si no hay coincidencia. */
function refClienteMatch_(phoneN, selfDniNorm) {
  if (!phoneN) return null;
  return clientesRows_().filter(o => o.phoneNorm && o.phoneNorm === phoneN && o.dniNorm !== selfDniNorm)[0] || null;
}

/**
 * V-40 — CONEXIONES POR TELÉFONO (solo informativo; superficies del PRESTAMISTA).
 * Mapea a todas las personas conectadas con el solicitante por número de teléfono y,
 * cuando la conexión es un cliente, agrega el estado de sus préstamos (resumenPrestamos_):
 *   1. su teléfono es el de otro cliente;
 *   2. su teléfono figura como referencia de otros clientes;
 *   3. una referencia suya es cliente (con sus préstamos);
 *   4. una referencia suya comparte teléfono con la referencia de otro prestatario;
 *   5. coincidencias con la hoja «Prospectos» (por teléfono o DNI).
 * `refs` = [{slot:'Ref 1', name, phoneN}, …] (los prospectos pasan []). Nunca bloquea.
 */
function conexionesPorTelefono_(appPhoneN, refs, selfDniNorm) {
  appPhoneN = String(appPhoneN || '').trim();
  refs = (refs || []).filter(r => r && r.phoneN);
  const items = [], seen = {};
  const add = (key, txt) => { if (!seen[key]) { seen[key] = 1; items.push(txt); } };
  // Teléfonos de referencia normalizados UNA vez por cliente (los del formulario ya
  // vienen en E.164; los cargados a mano pueden no estarlo).
  const rows = clientesRows_().map(o => ({
    o: o,
    refsN: [normPhoneE164_(o.ref1Phone), normPhoneE164_(o.ref2Phone), normPhoneE164_(o.ref3Phone)].filter(String),
  }));

  // 1) El teléfono del solicitante es el de otro cliente.
  if (appPhoneN) rows.forEach(({ o }) => {
    if (o.phoneNorm === appPhoneN && o.dniNorm && o.dniNorm !== selfDniNorm)
      add('tel-cli:' + o.id, 'Su teléfono es el del cliente ' + o.id + ' (' + o.name + ') — ' + resumenPrestamos_(o.id));
  });
  // 2) El teléfono del solicitante figura como referencia de otros clientes.
  if (appPhoneN) rows.forEach(({ o, refsN }) => {
    if (o.dniNorm === selfDniNorm) return;
    if (refsN.indexOf(appPhoneN) >= 0)
      add('es-ref-de:' + o.id, 'Figura como referencia de ' + o.id + ' (' + o.name + ') — ' + resumenPrestamos_(o.id));
  });
  refs.forEach(ref => {
    // 3) La referencia es cliente.
    const cli = refClienteMatch_(ref.phoneN, selfDniNorm);
    if (cli) add('ref-cli:' + ref.slot + ':' + cli.id,
      ref.slot + ' (' + ref.name + ') es el cliente ' + cli.id + ' (' + cli.name + ') — ' + resumenPrestamos_(cli.id));
    // 4) La referencia comparte teléfono con la referencia de otro prestatario.
    rows.forEach(({ o, refsN }) => {
      if (o.dniNorm === selfDniNorm) return;
      if (refsN.indexOf(ref.phoneN) >= 0)
        add('ref-comp:' + ref.slot + ':' + o.id,
          ref.slot + ' comparte teléfono con una referencia de ' + o.id + ' (' + o.name + ') — ' + resumenPrestamos_(o.id));
    });
  });
  // 5) Coincidencias con la hoja «Prospectos» (por teléfono o DNI; excluye al propio solicitante).
  try {
    prospectosRows_().forEach(p => {
      if (selfDniNorm && p.dni && p.dni === selfDniNorm) {
        add('pro-self:' + p.row, 'El solicitante figura como prospecto «' + p.name + '» (' + p.estado + (p.fecha ? ', ' + p.fecha : '') + ')');
        return;
      }
      if (appPhoneN && p.phoneN === appPhoneN)
        add('pro-tel:' + p.row, 'Su teléfono coincide con el prospecto «' + p.name + '» (' + p.estado + (p.fecha ? ', ' + p.fecha : '') + ')');
      refs.forEach(ref => {
        if (p.phoneN && p.phoneN === ref.phoneN)
          add('pro-ref:' + ref.slot + ':' + p.row, ref.slot + ' es el prospecto «' + p.name + '» (' + p.estado + (p.fecha ? ', ' + p.fecha : '') + ')');
      });
    });
  } catch (e) { logError_('conexionesPorTelefono_:prospectos', e); }
  return { items: items };
}

/**
 * V-41 — ALERTA DE FRAUDE POR CONEXIÓN (solo informativo; superficie del PRESTAMISTA).
 * Dado un solicitante, devuelve los clientes marcados como FRAUDULENTOS («Fraude» = SÍ en
 * «Clientes») con los que está conectado por: mismo DNI/correo/teléfono (misma persona),
 * mismo domicilio (normalizado), el cliente marcado lo tiene como referencia o viceversa,
 * una referencia coincide con el cliente marcado, o una referencia comparte teléfono con una
 * referencia del cliente marcado. Nunca bloquea. Coincidencia de una sola arista (one-hop),
 * misma estructura/deduplicación que conexionesPorTelefono_.
 * `applicant` = { dniNorm, emailNorm, phoneN, address, refs:[{slot,name,phoneN}, …] }.
 * Devuelve { items:[{id,name,reasons:[…],loans}], texts:[…] }.
 */
function fraudeConexiones_(applicant) {
  applicant = applicant || {};
  const flagged = clientesRows_().filter(o => o.fraude);
  if (!flagged.length) return { items: [], texts: [] };   // caso común: 0 trabajo
  const appPhoneN = String(applicant.phoneN || '').trim();
  const aAddr = normAddress_(applicant.address);          // '' si <8 chars → no coteja domicilio
  const refs = (applicant.refs || []).filter(r => r && r.phoneN);
  const items = [];
  flagged.forEach(f => {
    const reasons = [], seen = {};
    const add = txt => { if (!seen[txt]) { seen[txt] = 1; reasons.push(txt); } };
    if (applicant.dniNorm && f.dniNorm === applicant.dniNorm) add('mismo DNI (misma persona)');
    if (applicant.emailNorm && f.emailNorm === applicant.emailNorm) add('mismo correo');
    if (appPhoneN && f.phoneNorm === appPhoneN) add('mismo teléfono');
    if (aAddr && normAddress_(f.address) === aAddr) add('mismo domicilio');
    // Teléfonos de referencia del cliente marcado, normalizados una vez.
    const fRefsN = [normPhoneE164_(f.ref1Phone), normPhoneE164_(f.ref2Phone), normPhoneE164_(f.ref3Phone)].filter(String);
    if (appPhoneN && fRefsN.indexOf(appPhoneN) >= 0) add('el cliente marcado lo tiene como referencia');
    refs.forEach(ref => {
      if (ref.phoneN === f.phoneNorm) add(ref.slot + ' es el cliente marcado');
      if (fRefsN.indexOf(ref.phoneN) >= 0) add(ref.slot + ' comparte teléfono con una referencia del cliente marcado');
    });
    if (reasons.length) items.push({ id: f.id, name: f.name, reasons: reasons, loans: resumenPrestamos_(f.id) });
  });
  const texts = items.map(it => it.id + ' (' + it.name + '): ' + it.reasons.join('; ') + ' — ' + it.loans);
  return { items: items, texts: texts };
}

/* ============ LÍMITE POR DISPOSITIVO/UBICACIÓN (V-39) ============
 * Máximo configurable de personas DISTINTAS (por DNI) que comparten la misma IP,
 * huella/token del dispositivo, ubicación GPS o domicilio declarado. Señales técnicas:
 * hoja "Dispositivos" (capa de lectura en Dispositivos.gs); domicilio: hoja "Clientes".
 * Corre en el formulario (bloquea el envío) y al aprobar (se anula con «Anular límites»). */

/** Ajustes del límite V-39 desde "Configuración". */
function v39Config_() {
  return {
    on: settingSiNo_('Límite por dispositivo/ubicación (SÍ/NO)'),
    max: Math.max(1, Math.round(settingMoney_('Máximo de personas por dispositivo/ubicación', 2))),
    radioM: settingMoney_('Radio GPS de coincidencia (metros)', 50),
    ipDias: (typeof settingDays_ === 'function') ? settingDays_('Ventana de coincidencia de IP (días)', 30) : 30,
  };
}

/* ============ ALERTA DE FERIADO / VACACIONES (V-42) ============
 * Advierte (nunca bloquea) cuando la fecha de la solicitud o la de vencimiento cae en un feriado
 * nacional (hoja «Feriados»), dentro de la semana de un feriado (ventana configurable) o en
 * enero/febrero (meses de vacaciones). Solo informa al prestamista. */

/** Ajustes del control de feriados desde "Configuración" (por defecto ENCENDIDO). */
function feriadoConfig_() {
  const siNoDef_ = k => String(getSetting_(k) || '').trim().toUpperCase() !== 'NO'; // vacío = SÍ
  return {
    on: siNoDef_('Alerta de feriados (SÍ/NO)'),
    ventana: (typeof settingDays_ === 'function') ? settingDays_('Días alrededor de feriado (ventana)', 3) : 3,
    mesesVac: siNoDef_('Marcar enero/febrero como vacaciones (SÍ/NO)'),
  };
}

/** Feriados nacionales 2026 (y días puente tentativos) para sembrar la hoja «Feriados». */
const FERIADOS_SEED_2026 = [
  ['2026-01-01', 'Año Nuevo'], ['2026-02-16', 'Carnaval'], ['2026-02-17', 'Carnaval'],
  ['2026-03-23', 'Puente turístico (tentativo)'], ['2026-03-24', 'Día de la Memoria'],
  ['2026-04-02', 'Día del Veterano y Caídos en Malvinas'], ['2026-04-03', 'Viernes Santo'],
  ['2026-05-01', 'Día del Trabajador'], ['2026-05-25', 'Revolución de Mayo'],
  ['2026-06-15', 'Paso a la Inmortalidad del Gral. Güemes (traslado)'], ['2026-06-20', 'Paso a la Inmortalidad del Gral. Belgrano'],
  ['2026-07-09', 'Día de la Independencia'], ['2026-07-10', 'Puente turístico (tentativo)'],
  ['2026-08-17', 'Paso a la Inmortalidad del Gral. San Martín'], ['2026-10-12', 'Respeto a la Diversidad Cultural'],
  ['2026-11-20', 'Día de la Soberanía Nacional'], ['2026-12-07', 'Puente turístico (tentativo)'],
  ['2026-12-08', 'Inmaculada Concepción de María'], ['2026-12-25', 'Navidad'],
];

/** Crea la hoja «Feriados» (Fecha | Descripción) si falta y la siembra con 2026 si está vacía. */
function setupFeriados_(ss) {
  ss = ss || getSS_();
  const sh = getOrCreate_(ss, CFG.SHEETS.HOLIDAYS);
  const H = ['Fecha', 'Descripción'];
  sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#0b5394').setFontColor('#fff').setWrap(true);
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 340);
  sh.getRange(2, 1, CFG.MAX_ROWS, 1).setNumberFormat('yyyy-mm-dd');
  sh.setFrozenRows(1);
  if (sh.getLastRow() < 2) { // sembrar solo si no hay datos (no pisa ediciones del prestamista)
    const rows = FERIADOS_SEED_2026.map(f => [new Date(f[0] + 'T00:00:00'), f[1]]);
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
  }
  invalidateFeriadosCache_();
  return sh;
}

/** Lee la hoja «Feriados» como [{t, ymd, desc}] (memoizado por ejecución). */
let _feriadosCache = null;
function invalidateFeriadosCache_() { _feriadosCache = null; }
function feriadosList_() {
  if (_feriadosCache) return _feriadosCache;
  const sh = getSS_().getSheetByName(CFG.SHEETS.HOLIDAYS);
  const out = [];
  if (sh && sh.getLastRow() >= 2) {
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    data.forEach(r => {
      const v = r[0]; if (!v) return;
      const d = (v instanceof Date) ? v : new Date(v);
      if (isNaN(d.getTime())) return;
      const s = startOfDay_(d);
      out.push({ t: s.getTime(), ymd: Utilities.formatDate(s, Session.getScriptTimeZone(), 'yyyy-MM-dd'), desc: String(r[1] || '').trim() });
    });
  }
  _feriadosCache = out; return out;
}

/**
 * V-42 — comprueba una lista de fechas rotuladas contra feriados/semana de feriado/vacaciones.
 * `labeledDates` = [{label, date}, …]. Devuelve { reasons:[str] }. Nunca lanza para el llamador
 * (los sitios lo envuelven en try/catch, pero igual es defensiva). Fail-open si no hay config.
 */
function feriadoCheck_(labeledDates) {
  const cfg = feriadoConfig_();
  if (!cfg.on) return { reasons: [] };
  const fer = feriadosList_(), DAY = 86400000, ventana = Math.max(0, cfg.ventana) * DAY;
  const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const reasons = [], seen = {};
  const add = txt => { if (txt && !seen[txt]) { seen[txt] = 1; reasons.push(txt); } };
  (labeledDates || []).forEach(ld => {
    if (!ld || !(ld.date instanceof Date) || isNaN(ld.date.getTime())) return;
    const s = startOfDay_(ld.date), t = s.getTime(), label = ld.label || 'Fecha';
    // Exacto tiene prioridad sobre la ventana (mensaje más específico).
    let exact = null, near = null;
    for (const f of fer) {
      const diff = Math.abs(f.t - t);
      if (diff === 0) { exact = f; break; }
      if (diff <= ventana && (!near || diff < Math.abs(near.t - t))) near = f;
    }
    if (exact) add(label + ' cae en feriado: ' + exact.desc + ' (' + exact.ymd + ')');
    else if (near) add(label + ' en semana de feriado: ' + near.desc + ' (' + near.ymd + ')');
    if (cfg.mesesVac && (s.getMonth() === 0 || s.getMonth() === 1))
      add(label + ' en mes de vacaciones (' + meses[s.getMonth()] + ')');
  });
  return { reasons: reasons };
}

/** Etiqueta "DNI 30111222 (C-0012)" para la persona identificada por dniNorm (o ID de cliente). */
function v39Quien_(k) {
  k = String(k || '').trim();
  if (/^\d{7,8}$/.test(k)) {
    const c = clienteByDni_(k);
    return 'DNI ' + k + (c && c.id ? ' (' + c.id + ')' : '');
  }
  return k;
}

/** Etiqueta ENRIQUECIDA para el PRESTAMISTA: persona + estado de sus préstamos.
 *  "DNI 30111222 (C-0012 — L-0034 VENCIDO $ 12.000)". Si el DNI no es cliente,
 *  cae a la etiqueta simple (p. ej. un prospecto sin préstamos). */
function v39QuienDetalle_(k) {
  k = String(k || '').trim();
  const c = /^\d{7,8}$/.test(k) ? clienteByDni_(k) : null;
  if (c && c.id) return 'DNI ' + k + ' (' + c.id + ' — ' + resumenPrestamos_(c.id) + ')';
  return v39Quien_(k);
}

/* ============ PROSPECTOS (lectura para V-39/V-40) ============ */

// Caché por ejecución de la hoja "Prospectos" (identidad: Nombre + CUIL + Teléfono).
let _prospectosRowsCache = null;
function invalidateProspectosRows_() { _prospectosRowsCache = null; }
function prospectosRows_() {
  if (_prospectosRowsCache) return _prospectosRowsCache;
  _prospectosRowsCache = [];
  const sh = getSS_().getSheetByName(CFG.SHEETS.PROSPECTS);
  if (!sh || sh.getLastRow() < 2) return _prospectosRowsCache;
  const m = headerMap_(sh);
  const cF = m['Fecha de Captura'] || 1, cN = m['Nombre'] || 2, cC = m['CUIL'] || 3,
    cT = m['Teléfono'] || 4, cE = m['Estado'] || 5;
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(cF, cN, cC, cT, cE)).getValues();
  data.forEach((r, i) => {
    const name = String(r[cN - 1] || '').trim();
    const cuil = String(r[cC - 1] || '').replace(/\D/g, '');
    if (!name && !cuil) return;
    _prospectosRowsCache.push({
      name: name,
      cuil: cuil,
      dni: cuil.length === 11 ? normDni_(cuil.slice(2, 10)) : '',  // el CUIL embebe el DNI
      phoneN: normPhoneE164_(r[cT - 1]),
      estado: String(r[cE - 1] || '').trim().toUpperCase() || 'NUEVO',
      fecha: (r[cF - 1] instanceof Date) ? Utilities.formatDate(r[cF - 1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      row: i + 2,
    });
  });
  return _prospectosRowsCache;
}

/**
 * V-39 — evalúa TODAS las señales del solicitante contra el histórico.
 *   sig = { dniNorm, clientId, ip, deviceFp, token, gps:'lat,long', address }
 * Devuelve { ok, exceeded:[{senal, etiqueta, valor, otros:[dni…], max}]|null, alertas:[texto…] }.
 *   exceeded = señales que SUPERAN el máximo (todas, no solo la primera);
 *   alertas  = coincidencias que NO lo superan (p. ej. 2 convivientes con el máximo en 2),
 *              para la columna informativa «Alerta ubicación/dispositivo».
 */
function checkUbicacionV39_(sig) {
  const cfg = v39Config_();
  if (!cfg.on) return { ok: true, exceeded: null, alertas: [] };
  sig = sig || {};
  const senales = [];
  // Señales técnicas registradas en "Dispositivos" (IP / huella / token / GPS).
  if (typeof contarCoincidenciasSenales_ === 'function') {
    const gps = (typeof parseGps_ === 'function') ? parseGps_(sig.gps) : null;
    const m = contarCoincidenciasSenales_({
      dniNorm: String(sig.dniNorm || ''), clientId: String(sig.clientId || ''),
      ip: String(sig.ip || '').trim(), deviceFp: String(sig.deviceFp || '').trim(),
      token: String(sig.token || '').trim(), gps: gps,
    }, cfg);
    senales.push({ senal: 'ip', etiqueta: 'la misma IP', valor: String(sig.ip || '').trim(), otros: m.ip });
    senales.push({ senal: 'fp', etiqueta: 'el mismo dispositivo (huella)', valor: String(sig.deviceFp || '').trim(), otros: m.fp });
    senales.push({ senal: 'token', etiqueta: 'el mismo dispositivo (token)', valor: String(sig.token || '').trim(), otros: m.token });
    senales.push({ senal: 'gps', etiqueta: 'la misma ubicación GPS', valor: String(sig.gps || '').trim(), otros: m.gps });
  }
  // Domicilio declarado: comparación normalizada contra "Clientes" (excluye al propio solicitante).
  const addrN = normAddress_(sig.address);
  if (addrN) {
    const otros = new Set();
    clientesRows_().forEach(o => {
      if (!o.dniNorm || (sig.dniNorm && o.dniNorm === sig.dniNorm)) return;
      if (normAddress_(o.address) === addrN) otros.add(o.dniNorm);
    });
    senales.push({ senal: 'addr', etiqueta: 'el mismo domicilio declarado', valor: String(sig.address || '').trim(), otros: otros });
  }
  const exceeded = [], alertas = [];
  senales.forEach(s => {
    if (!s.valor || !s.otros || !s.otros.size) return;
    const otrosArr = Array.from(s.otros);
    if (1 + otrosArr.length > cfg.max) {
      exceeded.push({ senal: s.senal, etiqueta: s.etiqueta, valor: s.valor, otros: otrosArr, max: cfg.max });
    } else {
      // Las alertas van SOLO a superficies del prestamista (columna + correo) → detalle con préstamos.
      alertas.push('Comparte ' + s.etiqueta + ' con ' + otrosArr.length + ' persona(s): ' + otrosArr.map(v39QuienDetalle_).join(', '));
    }
  });
  return { ok: !exceeded.length, exceeded: exceeded.length ? exceeded : null, alertas: alertas };
}

/** V-39 — mensaje DETALLADO para el solicitante: cada señal excedida con su valor, la
 *  cantidad de personas y el máximo. NO incluye los DNI de terceros (Ley 25.326). */
function v39MensajeSolicitante_(exceeded) {
  const lineas = (exceeded || []).map(e =>
    '• Compartís ' + e.etiqueta + (e.valor ? ' (' + e.valor + ')' : '') + ' con ' + e.otros.length +
    ' persona(s) que ya solicitaron: con tu solicitud serían ' + (e.otros.length + 1) +
    ' y el máximo permitido es ' + e.max + '.');
  return 'No podemos procesar tu solicitud: se superó el máximo de personas que pueden solicitar desde el mismo dispositivo o ubicación.\n' +
    lineas.join('\n') + '\nSi creés que es un error, comunicate con el prestamista.';
}

/** V-39 — mensaje para el PRESTAMISTA: cada señal excedida CON las personas conectadas y
 *  el estado de sus préstamos. `sinCola` omite la cola «Anular límites» (p. ej. en el aviso
 *  de prospectos, donde no hay nada que aprobar todavía). */
function v39MensajePrestamista_(exceeded, sinCola) {
  const det = (exceeded || []).map(e =>
    'comparte ' + e.etiqueta + (e.valor ? ' «' + e.valor + '»' : '') + ' con ' + e.otros.length +
    ' persona(s): ' + e.otros.map(v39QuienDetalle_).join(', ') + ' — máximo ' + e.max);
  return 'V-39 — ' + det.join(' · ') + (sinCola ? '.' : '. Usá «Anular límites» para aprobar igual.');
}

/**
 * V-39 al APROBAR: recupera las señales del solicitante desde su ÚLTIMA fila de
 * "Dispositivos" (si el navegador bloqueó la captura puede no existir: queda solo el
 * domicilio) y evalúa el límite. Devuelve { ok, msg } con el detalle para el prestamista.
 */
function v39ForApproval_(dniNorm, clientId, address) {
  const cfg = v39Config_();
  if (!cfg.on) return { ok: true, msg: '' };
  let own = null;
  if (typeof dispositivosSignalRows_ === 'function') {
    const rows = dispositivosSignalRows_();
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      if ((dniNorm && r.dniNorm === dniNorm) || (clientId && r.clientId === clientId)) { own = r; break; }
    }
  }
  const res = checkUbicacionV39_({
    dniNorm: dniNorm, clientId: clientId,
    ip: own ? own.ip : '', deviceFp: own ? own.fp : '', token: own ? own.token : '',
    gps: (own && own.gps) ? (own.gps.lat + ',' + own.gps.lon) : '',
    address: address,
  });
  return { ok: res.ok, msg: res.ok ? '' : v39MensajePrestamista_(res.exceeded) };
}

/* ===== V-39 (informativo) — DOMICILIO DEL DNI (hoja «Datos DNI (OCR)») =====
 * La hoja la escribe bcra/extract_dni_to_sheet.py (OCR local de las fotos del
 * DNI). Cotejo del domicilio DECLARADO contra el del documento: SOLO informa
 * al prestamista — nunca bloquea, es ajeno a «Anular límites» y NO suma al
 * conteo de personas de V-39. Sin hoja/fila/domicilio → silencio total. */
const DNI_OCR_SHEET = 'Datos DNI (OCR)';

// Caché por ejecución (la hoja solo la escribe la herramienta externa).
let _dniOcrRowsCache = null;
function invalidateDniOcrRows_() { _dniOcrRowsCache = null; }
function dniOcrRows_() {
  if (_dniOcrRowsCache) return _dniOcrRowsCache;
  _dniOcrRowsCache = [];
  const sh = getSS_().getSheetByName(DNI_OCR_SHEET);
  if (!sh || sh.getLastRow() < 2) return _dniOcrRowsCache;
  const H = headerIndex_(sh);
  const cDni = colByAny_(H, ['DNI (OCR)']);
  const cId = colByAny_(H, ['ID Cliente']);
  const cDom = colByAny_(H, ['Domicilio (OCR)']);
  if (!cDom || (!cDni && !cId)) return _dniOcrRowsCache;
  const val = v => { const s = String(v == null ? '' : v).trim(); return s === '—' ? '' : s; };
  sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(r => {
    const dni = cDni ? normDni_(val(r[cDni - 1])) : '';
    const id = cId ? val(r[cId - 1]) : '';   // =HYPERLINK → getValues devuelve la etiqueta (C-xxxx)
    if (dni || id) _dniOcrRowsCache.push({ dniNorm: dni, clientId: id, domicilio: val(r[cDom - 1]) });
  });
  return _dniOcrRowsCache;
}

// Tokens "de relleno" que no identifican un domicilio (se ignoran en el cotejo).
const ADDR_STOP_TOKENS = {
  av: 1, avda: 1, avenida: 1, calle: 1, pje: 1, pasaje: 1, diagonal: 1, ruta: 1,
  nro: 1, numero: 1, piso: 1, dpto: 1, depto: 1, casa: 1, lote: 1, mza: 1, manzana: 1,
  barrio: 1, bo: 1,
};

/** Clasifica dos domicilios YA normalizados con normAddress_.
 *  'COINCIDE' | 'POSIBLE' | 'NO COINCIDE' | 'SIN DATOS'. Determinístico:
 *  igualdad EXACTA token a token (no substring: "587" no coincide con "5875"). */
function compararDomicilios_(decN, ocrN) {
  if (!decN || !ocrN) return 'SIN DATOS';
  if (decN === ocrN) return 'COINCIDE';
  const toks = s => {
    // Separa dígito↔letra pegados («2821san» → «2821 san»: error de tipeo frecuente).
    s = s.replace(/(\d)(?=[a-zñ])/g, '$1 ').replace(/([a-zñ])(?=\d)/g, '$1 ');
    const t = s.split(' ').filter(x => x && !ADDR_STOP_TOKENS[x]);
    return t.length >= 2 ? t : s.split(' ').filter(String);   // respaldo si queda corto
  };
  const uniq = a => a.filter((t, i) => a.indexOf(t) === i);
  const A = uniq(toks(decN)), B = uniq(toks(ocrN));
  const setB = {};
  B.forEach(t => { setB[t] = 1; });
  const shared = A.filter(t => setB[t]);
  // COINCIDE: un lado contiene TODOS los tokens del otro (≥2 tokens) — el DNI
  // agrega localidad/partido/provincia que el declarado suele omitir.
  if ((A.length >= 2 && shared.length === A.length) ||
      (B.length >= 2 && shared.length === B.length)) return 'COINCIDE';
  // POSIBLE (a): mismo número de calle + un token alfabético (≥4 letras) a
  // distancia ≤2 (errores típicos de OCR: O↔0, letra caída).
  const isNum = t => /^\d+$/.test(t);
  const numComun = A.some(t => isNum(t) && setB[t]);
  const wA = A.filter(t => !isNum(t) && t.length >= 4);
  const wB = B.filter(t => !isNum(t) && t.length >= 4);
  if (numComun && wA.some(a => wB.some(b => levenshtein_(a, b, 2) <= 2))) return 'POSIBLE';
  // POSIBLE (b): comparten ≥2 tokens y al menos la MITAD del lado más corto.
  if (shared.length >= 2 && shared.length * 2 >= Math.min(A.length, B.length)) return 'POSIBLE';
  return 'NO COINCIDE';
}

/** V-39 (informativo) — domicilio DECLARADO vs. domicilio del DNI (OCR).
 *  Devuelve { verdict, ocr, msg }; msg = texto para el PRESTAMISTA ('' si no
 *  hay datos). Busca por DNI y, como respaldo, por ID Cliente; prefiere una
 *  fila con domicilio legible. */
function domicilioDniVerdict_(dniNorm, clientId, declaredAddress) {
  const sinDatos = { verdict: 'SIN DATOS', ocr: '', msg: '' };
  const decN = normAddress_(declaredAddress);
  if (!decN) return sinDatos;
  const rows = dniOcrRows_();
  const first = list => list.filter(r => normAddress_(r.domicilio))[0] || null;
  const own = first(rows.filter(r => dniNorm && r.dniNorm === dniNorm)) ||
    first(rows.filter(r => clientId && r.clientId === clientId));
  if (!own) return sinDatos;
  const verdict = compararDomicilios_(decN, normAddress_(own.domicilio));
  if (verdict === 'SIN DATOS') return sinDatos;
  const dec = String(declaredAddress).trim();
  const msg = (verdict === 'COINCIDE')
    ? 'Domicilio del DNI: COINCIDE con el declarado («' + own.domicilio + '»)'
    : 'Domicilio del DNI: ' + (verdict === 'POSIBLE' ? 'coincidencia POSIBLE' : 'NO COINCIDE') +
      ' — DNI: «' + own.domicilio + '» · declarado: «' + dec + '»';
  return { verdict: verdict, ocr: own.domicilio, msg: msg };
}

/* ==================== BLOQUEO DE CLIENTES (V-33) ==================== */

// V-33 — mensaje único hacia el solicitante (no revela el motivo del bloqueo).
const BLOQUEO_MSG_CLIENTE = 'No es posible procesar solicitudes para este cliente. Ante cualquier duda, comunicate con el prestamista.';

/**
 * V-33 — devuelve el PRIMER cliente BLOQUEADO ("Bloqueado" = SÍ en Clientes) que
 * coincida por ID Cliente, correo, DNI, CUIL o teléfono. Los identificadores llegan
 * crudos y se normalizan acá; los vacíos nunca coinciden. Solo lectura (usa el caché
 * de clientesRows_; quienes escriben el bloqueo lo invalidan). null = no bloqueado.
 */
function findClienteBloqueado_(ident) {
  ident = ident || {};
  const id = String(ident.clientId || '').trim(),
    em = normEmail_(ident.email || ''), dn = normDni_(ident.dni || ''),
    cu = String(ident.cuil || '').replace(/\D/g, ''), ph = normPhoneE164_(ident.phone || '');
  if (!id && !em && !dn && !cu && !ph) return null;
  return clientesRows_().filter(o => o.bloqueado && (
    (id && o.id === id) || (em && o.emailNorm === em) || (dn && o.dniNorm === dn) ||
    (cu && String(o.cuil || '').replace(/\D/g, '') === cu) || (ph && o.phoneNorm === ph)
  ))[0] || null;
}

/**
 * Bloquea/desbloquea el cliente de la FILA ACTIVA de "Clientes" (menú 🚫). Al bloquear
 * pide el motivo y escribe "SÍ" + motivo con fecha; al desbloquear vacía ambas celdas.
 */
function setClienteBloqueoFilaActiva_(bloquear) {
  const ss = getSS_(), sh = ss.getActiveSheet(), ui = SpreadsheetApp.getUi();
  if (sh.getName() !== CFG.SHEETS.CLIENTS) { ui.alert('Abrí la hoja "Clientes", seleccioná la fila del cliente y volvé a usar esta opción.'); return; }
  const row = sh.getActiveRange().getRow();
  if (row < 2) { ui.alert('Seleccioná la fila de un cliente.'); return; }
  const cBloq = ccol_('Bloqueado', 0), cBloqM = ccol_('Motivo de bloqueo', 0);
  if (!cBloq) { ui.alert('Falta la columna "Bloqueado". Ejecutá configurarValidaciones (o el menú de configuración) primero.'); return; }
  const cId = ccol_('ID Cliente', 1), cName = ccol_('Nombre', 2);
  const id = String(sh.getRange(row, cId).getValue()).trim();
  const name = String(sh.getRange(row, cName).getValue()).trim();
  if (!id && !name) { ui.alert('La fila seleccionada no tiene un cliente.'); return; }
  const label = (name || id) + (name && id ? ' (' + id + ')' : '');
  if (bloquear) {
    const resp = ui.prompt('Bloquear cliente', 'Motivo del bloqueo para ' + label + ':', ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    const motivo = String(resp.getResponseText() || '').trim();
    sh.getRange(row, cBloq).setValue('SÍ');
    if (cBloqM) sh.getRange(row, cBloqM).setValue((motivo ? motivo + ' — ' : '') + 'bloqueado el ' + fmtDate_(new Date()));
  } else {
    sh.getRange(row, cBloq).clearContent();
    if (cBloqM) sh.getRange(row, cBloqM).clearContent();
  }
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
  try { ss.toast(label + (bloquear ? ' BLOQUEADO: no podrá solicitar préstamos (correo/DNI/CUIL/teléfono).' : ' desbloqueado.'), 'Bloqueo de clientes', 5); } catch (e) { }
}
/** Menú: bloquea el cliente de la fila activa de "Clientes" (pide el motivo). */
function bloquearClienteFilaActiva() { setClienteBloqueoFilaActiva_(true); }
/** Menú: desbloquea el cliente de la fila activa de "Clientes". */
function desbloquearClienteFilaActiva() { setClienteBloqueoFilaActiva_(false); }

/** Crea un cliente en el esquema extendido de 11 columnas. Devuelve ID Cliente. */
function appendClienteV2_(name, email, dni, phone, opts) {
  opts = opts || {};
  const sh = ensureClientesSchema_();
  const emV = vEmail_(email);
  // Una sola lectura de la columna A para el próximo ID y la primera fila vacía
  // (antes: nextClienteId_ + firstEmptyClienteRow_ leían la columna por separado).
  const lastRow = sh.getLastRow();
  const colA = lastRow >= 2 ? sh.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  let maxId = 0, emptyRow = 0;
  for (let i = 0; i < colA.length; i++) {
    const v = String(colA[i][0]).trim();
    if (v === '') { if (!emptyRow) emptyRow = i + 2; continue; }
    const mm = /^C-(\d+)$/.exec(v); if (mm) maxId = Math.max(maxId, parseInt(mm[1], 10));
  }
  const id = 'C-' + String(maxId + 1).padStart(4, '0');
  const row = emptyRow || (lastRow < 2 ? 2 : lastRow + 1);
  const vals = new Array(CLIENTES_HEADERS_V2.length).fill('');
  vals[ccol_('ID Cliente', 1) - 1] = id;
  vals[ccol_('Nombre', 2) - 1] = safeCell_(name);
  vals[ccol_('Correo', 3) - 1] = email;
  vals[ccol_('DNI', 4) - 1] = dni;
  vals[ccol_('Teléfono', 5) - 1] = phone;
  vals[ccol_('DNI (norm)', 6) - 1] = normDni_(dni);
  vals[ccol_('Correo (norm)', 7) - 1] = emV.norm;
  vals[ccol_('Teléfono (norm)', 8) - 1] = normPhoneE164_(phone);
  vals[ccol_('Correo válido', 9) - 1] = emV.ok ? 'SÍ' : 'NO';
  if (ccol_('Duplicado', 10)) vals[ccol_('Duplicado', 10) - 1] = opts.duplicado || '';
  if (ccol_('Nota', 11)) vals[ccol_('Nota', 11) - 1] = opts.nota || '';
  if (ccol_('CUIL', 12)) vals[ccol_('CUIL', 12) - 1] = opts.cuil || '';
  if (ccol_('Dirección', 13)) vals[ccol_('Dirección', 13) - 1] = safeCell_(opts.address || '');
  sh.getRange(row, 1, 1, vals.length).setValues([vals]);
  invalidateClientesHdrCache_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
  return id;
}
/** Reutiliza el cliente si coincide el DNI; si no, lo crea. Devuelve ID Cliente. */
function getOrCreateClienteV2_(name, email, dni, phone, opts) {
  const existing = clienteByDni_(normDni_(dni));
  return existing ? existing.id : appendClienteV2_(name, email, dni, phone, opts);
}
/** Actualiza el correo de un cliente (y su normalizado/validez) en la fila dada. */
function updateClienteEmail_(row, email) {
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS); if (!sh || !row) return;
  const emV = vEmail_(email);
  const cEmail = ccol_('Correo', 3), cEmailN = ccol_('Correo (norm)', 7), cValid = ccol_('Correo válido', 9);
  if (cEmail) sh.getRange(row, cEmail).setValue(email);
  if (cEmailN) sh.getRange(row, cEmailN).setValue(emV.norm);
  if (cValid) sh.getRange(row, cValid).setValue(emV.ok ? 'SÍ' : 'NO');
  invalidateClientesHdrCache_();
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
}
/** Guarda / actualiza el CUIL de un cliente en la fila dada. */
function updateClienteCuil_(row, cuil) {
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS), col = ccol_('CUIL', 12);
  if (!sh || !col || !row || !cuil) return;
  sh.getRange(row, col).setValue(cuil);
  invalidateClientesHdrCache_();
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
}
/** Guarda / actualiza la Dirección de un cliente en la fila dada. */
function updateClienteDireccion_(row, address) {
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS), col = ccol_('Dirección', 13);
  if (!sh || !col || !row || !address) return;
  sh.getRange(row, col).setValue(safeCell_(address));
  invalidateClientesHdrCache_();
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
}
/** Marca la columna "Duplicado" de un cliente (V-05/V-07). */
function markClienteDuplicado_(row, valor, nota) {
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS), col = ccol_('Duplicado', 10);
  if (!sh || !col || !row) return;
  sh.getRange(row, col).setValue(valor || 'REVISAR');
  const cNota = ccol_('Nota', 11);
  if (cNota && nota) sh.getRange(row, cNota).setValue(nota);
  invalidateClientesRows_();
}

/* ================= HELPERS DE PLAZO (en días) ================= */
function termRateDays_(days) { const r = TERM_DAYS_RATES[Number(days)]; return r == null ? null : r; }
function termLabelDays_(days) { return Number(days) + ' días'; }
function termRatePctDays_(days) { const r = termRateDays_(days); return r == null ? '' : round2_(r * 100) + '%'; }

/* ===== Tramos por MONTO (fuente única de verdad para form, alta y aprobación) ===== */
// Lee un ajuste de dinero de Configuración; usa el valor por defecto si falta/ inválido.
function settingMoney_(key, def) {
  const raw = String(getSetting_(key) || '').replace(/[^0-9.\-]/g, '').trim();
  const n = raw === '' ? NaN : Number(raw);
  return (isFinite(n) && n > 0) ? n : def;
}
function loanMax_() { return settingMoney_('Monto máximo por préstamo', 500000); }
function tier1Max_() { return settingMoney_('Tope tramo 25% (15 días)', 150000); }
function tier2Max_() { return settingMoney_('Tope tramo 50% (30 días)', 300000); }
// Info fija por plazo en días: 15→25%/1 cuota, 30→50%/1 cuota, 90→100%/3 cuotas mensuales.
function termInfoForDays_(days) {
  days = Number(days) || 0;
  if (days === 15) return { days: 15, rate: 0.25, cuotas: 1, cadence: 'once' };
  if (days === 30) return { days: 30, rate: 0.5, cuotas: 1, cadence: 'once' };
  return { days: 90, rate: 1.0, cuotas: 3, cadence: 'monthly' };
}
/**
 * Plazos PERMITIDOS según el monto (el monto fija el MÁXIMO del préstamo; NO fuerza un plan):
 *   ≤ tramo1 → [15, 30]  (el cliente elige 15 o 30 días)
 *   tramo1 < monto ≤ tramo2 → [30]  (1 pago)  — $150.001 a $300.000 (incluye EXACTAMENTE $300.000)
 *   monto > tramo2 → [90]  (3 cuotas mensuales) — más de $300.000
 * Los planes de pago en cuotas se agregan SOLO de forma explícita (no por el monto del préstamo).
 */
function allowedTermsForAmount_(amount) {
  const a = Number(amount) || 0;
  if (a <= 0) return [];
  if (a <= tier1Max_()) return [15, 30];
  if (a <= tier2Max_()) return [30];   // hasta $300.000 inclusive → 30 días (1 pago)
  return [90];                          // más de $300.000 → 90 días (3 cuotas)
}
/** Cantidad de cuotas del TRAMO GRANDE para que cada cuota sea MANEJABLE (≈ ≤ la "Cuota manejable
 *  objetivo", la franja de 0% de default): clamp(ceil(Total / objetivo), 3, 6). total = Total a Pagar. */
function bigTierCuotas_(total) {
  const target = settingMoney_('Cuota manejable objetivo (tramo grande)', 150000);
  const n = Math.ceil((Number(total) || 0) / target);
  return Math.min(6, Math.max(3, n || 3));
}
/** termInfoForDays_ + ajuste del nº de cuotas del tramo grande según el monto (cuotas manejables). */
function termInfoForAmount_(amount, days) {
  const ti = termInfoForDays_(days);
  if (ti.cadence === 'monthly') ti.cuotas = bigTierCuotas_(round2_((Number(amount) || 0) * (1 + ti.rate)));
  return ti;
}
/** Plazo por defecto del monto = primer permitido (con cuotas manejables si es tramo grande). */
function termForAmount_(amount) { const al = allowedTermsForAmount_(amount); return termInfoForAmount_(amount, al.length ? al[0] : 15); }
/** Plazo efectivo: respeta la elección del cliente si es válida para el monto; si no, usa el default. */
function resolveTerm_(amount, chosenDays) {
  const al = allowedTermsForAmount_(amount);
  if (!al.length) return termForAmount_(amount);
  const d = al.indexOf(Number(chosenDays)) >= 0 ? Number(chosenDays) : al[0];
  return termInfoForAmount_(amount, d);
}
function dueDateForDays_(days, from) { const d = new Date(from.getTime()); d.setDate(d.getDate() + Number(days || 0)); return d; }

/* ============ API PÚBLICA DEL FORMULARIO INTELIGENTE ============ */

/**
 * Detección de cliente para el formulario. Se llama al ingresar Correo + DNI:
 *   • found  → el DNI y el correo pertenecen al MISMO cliente: se precargan sus
 *              datos (todos menos las fotos).
 *   • conflict → el DNI existe con otro correo, o el correo existe con otro DNI
 *              (se muestra un error; no se avanza).
 *   • ni found ni conflict → cliente nuevo: el formulario sigue EN BLANCO.
 */
function lookupClienteForIntake(email, dni) {
  return guard_('lookupClienteForIntake', function () {
    const dnV = vDni_(dni), emV = vEmail_(email);
    const res = {
      ok: true,
      dniValid: dnV.ok, dniMsg: dnV.msg,
      emailValid: emV.ok, emailMsg: emV.msg,
      found: false, client: null, conflict: false, conflictField: '', hasRefs: false, hasRef3: false,
    };
    if (!dnV.ok || !emV.ok) return res;   // se necesitan correo y DNI válidos
    // V-33 — cliente bloqueado: se corta en el paso 1 (mensaje genérico, sin detalles).
    const blk = findClienteBloqueado_({ email: emV.norm, dni: dnV.norm });
    if (blk) { res.blocked = true; res.blockedMsg = BLOQUEO_MSG_CLIENTE; return res; }
    // V-32 — límite por historial de repago (escalera de graduación), específico del
    // prestatario. Aplica también a clientes nuevos (aún sin historial → límite inicial).
    const h = repaymentHistory_(dnV.norm);
    const g = graduationLevelFor_(h);           // nivel + límite (misma fuente que V-32/Niveles)
    res.maxAmount = g.max;
    res.level = g.level;
    res.maxAmountFmt = fmtMoney_(res.maxAmount);
    res.settledCount = h.settledCount;
    res.onTimeCount = h.onTimeCount;
    res.onTimeMaxPrincipal = h.onTimeMaxPrincipal;
    // Deuda vencida sin pagar → límite inicial hasta regularizar (mensaje fuerte).
    res.hasArrears = !!h.everDefaulted;
    // Nivel bajado por atraso(s) moderado(s) (4–15 días): recuperable devolviendo a tiempo.
    res.levelDropped = (Number(h.demotionSteps) || 0) > 0;
    // Un atraso grave (>15 días) reinició la escalera al inicial y aún no se reconstruyó.
    res.levelReset = !!h.levelReset;
    // Datos para explicar el nivel en el formulario: posición en la escalera, próximo techo y máximo.
    res.atMaxLevel = !!g.atMax;
    res.levelNum = g.n;
    res.maxLevelNum = g.maxN;
    res.nextMax = Math.min(g.cap, g.max + g.step); // techo del próximo nivel (= actual si ya es el máximo)
    const cByDni = clienteByDni_(dnV.norm);
    // Congelamiento previo: el límite mostrado se reduce al tope para estos casos.
    if (cByDni && clientFreezeCount_(cByDni.id) > 0) {
      const topeFz = settingMoney_('Tope de préstamo tras congelamiento', 20000);
      res.frozenHistory = true;
      res.maxAmount = Math.min(res.maxAmount, topeFz);
      res.maxAmountFmt = fmtMoney_(res.maxAmount);
    }
    if (cByDni && normEmail_(cByDni.email) === emV.norm) {
      res.found = true;                   // mismo cliente (DNI + correo)
      res.client = { clientId: cByDni.id, name: cByDni.name, phone: cByDni.phone, email: cByDni.email, cuil: cByDni.cuil || '', address: cByDni.address || '',
        ref1Name: cByDni.ref1Name || '', ref1Rel: cByDni.ref1Rel || '', ref1Phone: cByDni.ref1Phone || '',
        ref2Name: cByDni.ref2Name || '', ref2Rel: cByDni.ref2Rel || '', ref2Phone: cByDni.ref2Phone || '',
        ref3Name: cByDni.ref3Name || '', ref3Rel: cByDni.ref3Rel || '', ref3Phone: cByDni.ref3Phone || '',
        payMethod: cByDni.payMethod || '' };
      // ¿Ya tiene las dos primeras referencias completas? → se precargan (editable).
      res.hasRefs = !!(cByDni.ref1Name && cByDni.ref1Phone && cByDni.ref2Name && cByDni.ref2Phone);
      // ¿Tiene también la tercera? Si no, el formulario la pide antes de continuar.
      res.hasRef3 = !!(cByDni.ref3Name && cByDni.ref3Phone);
      res.activeLoans = clientLoanCount_(cByDni.id);
      return res;
    }
    if (cByDni) { res.conflict = true; res.conflictField = 'dni'; return res; }     // DNI usado con otro correo
    const emailOwner = clientesRows_().filter(o => o.emailNorm === emV.norm)[0];
    if (emailOwner) { res.conflict = true; res.conflictField = 'email'; return res; } // correo usado con otro DNI
    return res;                           // cliente nuevo
  });
}

/** Etiqueta legible del monto (agrupación de miles argentina) para respuestas. */
function fmtAmount_(n) { return fmtMoney_(n); }

/**
 * Recepción del formulario inteligente. Valida (V-01…V-08, V-13) del lado del
 * servidor —nunca confía en el cliente—, detecta el cliente existente por DNI
 * y registra la solicitud en "Nuevos Prestatarios".
 */
function submitIntakeSmart(form) {
  return guard_('submitIntakeSmart', function () {
    // El formulario tiene inputs de archivo → DEBE ser el único parámetro de google.script.run.
    // Por eso los datos de dispositivo viajan en un campo oculto "deviceMeta" (JSON) del formulario.
    let meta = {};
    try { meta = JSON.parse(String(form.deviceMeta || '{}')) || {}; } catch (e) { meta = {}; }
    if (!acceptingApplications_()) throw new Error('En este momento no estamos aceptando nuevas solicitudes de préstamo.');
    { if (looksLikeBot_(form && form.website, meta && meta.dwellMs)) throw new Error(BOT_FAIL_MSG); } // anti-bot (honeypot)

    const mode = String(form.mode || 'new').trim();
    const emV = vEmail_(form.email);
    if (!emV.ok) throw new Error(emV.msg);                 // V-04
    const dnV = vDni_(form.dni);
    if (!dnV.ok) throw new Error(dnV.msg);                 // V-01

    // V-33 — cliente bloqueado: rechazo ABSOLUTO por CUALQUIERA de los cuatro
    // identificadores del formulario (correo, DNI, CUIL o teléfono).
    if (findClienteBloqueado_({ email: emV.norm, dni: dnV.norm, cuil: form.cuil, phone: form.phone }))
      throw new Error(BLOQUEO_MSG_CLIENTE);

    const existing = clienteByDni_(dnV.norm);
    const emailOwner = clientesRows_().filter(o => o.emailNorm === emV.norm)[0] || null;
    // El DNI es la identidad del cliente: si existe, es un cliente que vuelve, aunque haya
    // cambiado el correo desde la última vez (se actualiza más abajo con updateClienteEmail_).
    const isReturning = !!existing;
    // Conflictos de correo (respaldo del bloqueo del formulario):
    //  • cliente que vuelve y cambia el correo → solo si el nuevo NO pertenece ya a otro cliente;
    //  • DNI nuevo cuyo correo ya está tomado por otro DNI.
    if (isReturning) {
      if (normEmail_(existing.email) !== emV.norm && emailOwner && emailOwner.row !== existing.row)
        throw new Error('Ese correo ya está registrado con otro DNI.');
    } else if (emailOwner) {
      throw new Error('Ese correo ya está registrado con otro DNI.');
    }

    // Identidad: cliente existente → se toma de "Clientes"; nuevo → del formulario.
    let name, phone, cuil = '';
    if (isReturning) {
      name = String(existing.name || '').trim();
      phone = String(existing.phone || '').trim();
      // Si el correo ingresado es válido y difiere del registrado, actualizarlo.
      if (normEmail_(existing.email) !== emV.norm) updateClienteEmail_(existing.row, emV.norm);
    } else {
      name = String(form.fullName || '').trim();
      phone = String(form.phone || '').trim();
      if (!name) throw new Error('El nombre completo es obligatorio.');
      if (name.length < 10) throw new Error('El nombre completo debe tener al menos 10 caracteres.'); // V-35
      // V-02 — el DNI no puede pertenecer a otra persona.
      if (dniBelongsToOtherName_(dnV.norm, name)) throw new Error('Ese DNI ya está registrado a nombre de otra persona.');
      const phV = vPhone_(phone);
      if (!phV.ok) throw new Error(phV.msg);               // V-06
      phone = phV.norm;
    }
    // CUIL: obligatorio para TODOS (nuevos y existentes). No se almacena, se pide siempre.
    const cuV = vCuil_(form.cuil, dnV.norm);
    if (!cuV.ok) throw new Error(cuV.msg);                 // V-03
    cuil = cuV.norm;

    // Datos del préstamo (obligatorios para todos).
    // OFERTA pre-aprobada: si la solicitud trae una oferta FIRMADA válida (monto+plazo), se usan ESOS
    // valores (ignorando lo que mande el cliente y la derivación por tramo). Firma inválida/ausente →
    // flujo normal. La firma no saltea NINGUNA regla de negocio: abajo siguen V-29/V-30 y todo el KYC.
    const _offM = Number(String(form.offerM || '').replace(/\D/g, '')) || 0;
    const _offP = Number(form.offerP) || 0;
    const _offS = String(form.offerS || '').trim();
    let amount, term;
    if (_offS && typeof offerVerify_ === 'function' && offerVerify_(_offM, _offP, _offS)) {
      amount = _offM;
      term = _offP;
    } else {
      amount = Number(String(form.amount || '').replace(/\D/g, '')) || 0;
      // V-30: el plazo/tasa/cuotas se DERIVAN del monto. Para montos chicos (≤ tramo1) el
      // cliente puede elegir 15 o 30 días; resolveTerm_ respeta la elección si es válida.
      term = resolveTerm_(amount, Number(form.term) || 0).days;
    }
    const notes = String(form.notes || '').trim();
    const address = String(form.address || '').trim();
    // Forma de pago elegida por el prestatario (predeterminada: Mercado Pago) + datos opcionales.
    const payMethodSel = String(form.payMethod || '').trim() || 'Mercado Pago';
    const payDetails = String(form.payDetails || '').trim();
    const payMethodFull = payDetails ? (payMethodSel + ' — ' + payDetails) : payMethodSel;
    // Cuenta de destino / titularidad (V-36 / V-37). Por defecto el dinero va a la cuenta del
    // solicitante; si declara la cuenta de un tercero, los datos del titular (nombre, DNI, correo
    // y fotos del DNI) son OBLIGATORIOS y el titular será notificado con una copia del contrato.
    const needsAccount = payMethodSel !== 'Efectivo';
    const isThirdParty = needsAccount && String(form.acctOwn || 'si').trim().toLowerCase() === 'no';
    if (needsAccount && !payDetails) throw new Error('Ingresá la cuenta (alias, CBU o CVU) donde vas a recibir el dinero.'); // V-37
    let holderName = '', holderDniN = '', holderEmailN = '', holderPhoneN = '';
    if (isThirdParty) { // V-36 — BLOQUEA
      holderName = String(form.holderName || '').trim();
      const hDn = vDni_(form.holderDni), hEm = vEmail_(form.holderEmail), hPh = vPhone_(form.holderPhone);
      if (!holderName || holderName.length < 10) throw new Error('Para enviar el dinero a la cuenta de un tercero, ingresá el nombre completo del titular (mín. 10 caracteres).');
      if (!hDn.ok) throw new Error('El DNI del titular de la cuenta no es válido (7 u 8 dígitos).');
      if (!hEm.ok) throw new Error('El correo del titular de la cuenta no es válido.');
      if (!hPh.ok) throw new Error('El teléfono del titular de la cuenta no es válido (10 dígitos: código de área + número).');
      if (!hasFile_(form.holderDniFront) || !hasFile_(form.holderDniBack)) throw new Error('Subí las fotos del DNI del titular de la cuenta (frente y dorso): sin ellas el préstamo no puede procesarse.');
      holderDniN = hDn.norm; holderEmailN = hEm.norm; holderPhoneN = hPh.norm;
      // El titular debe ser OTRA persona: DNI, correo y teléfono no pueden coincidir con los del solicitante (el nombre sí puede).
      if (holderDniN && holderDniN === dnV.norm) throw new Error('El DNI del titular de la cuenta no puede ser el mismo que el del solicitante.');
      if (holderEmailN && holderEmailN === emV.norm) throw new Error('El correo del titular de la cuenta no puede ser el mismo que el del solicitante.');
      const appPhoneNorm = (typeof normPhoneE164_ === 'function') ? normPhoneE164_(phone) : phone;
      if (holderPhoneN && appPhoneNorm && holderPhoneN === appPhoneNorm) throw new Error('El teléfono del titular de la cuenta no puede ser el mismo que el del solicitante.');
    }
    // Enlace de WhatsApp para pedirle la conformidad al titular (se reutiliza en la hoja "Nuevos
    // Prestatarios" y en el aviso al prestamista): mensaje genérico con el texto ya listo.
    let holderWaUrl = '';
    if (isThirdParty) {
      const waNum = (typeof waNumberAR_ === 'function') ? waNumberAR_(holderPhoneN) : '';
      const empresa = (typeof companyName_ === 'function') ? companyName_() : 'Impulso Crédito';
      const waMsg = 'Buenos días ' + holderName + '. ' + name + ' quiere solicitar un préstamo de ' + fmtMoney_(amount) +
        ' y pidió que el dinero se transfiera a tu cuenta. ¿Estás de acuerdo? Te avisamos que el contrato del préstamo se enviará al correo ' + holderEmailN + ' que nos indicaron. — ' + empresa;
      if (waNum) holderWaUrl = 'https://web.whatsapp.com/send?phone=' + waNum + '&text=' + encodeURIComponent(waMsg);
    }
    if (!address) throw new Error('La dirección es obligatoria.');   // obligatoria para nuevos y existentes
    if (!amount) throw new Error('Ingresá un monto de préstamo válido.');
    if (amount > loanMax_()) throw new Error('El monto máximo por préstamo es ' + fmtMoney_(loanMax_()) + '.'); // V-29
    if (termRateDays_(term) == null) throw new Error('Plazo inválido (derivado del monto).'); // V-30
    if (!notes) throw new Error('Las notas / motivo son obligatorias.');

    // V-27 — tres referencias. Cliente que vuelve con las TRES referencias completas
    // registradas → se REUTILIZAN (no se re-piden). Cliente nuevo (o existente con
    // referencias incompletas, p. ej. sin la 3.ª) → obligatorias.
    const reuseRefs = isReturning && String(form.reuseRefs || '') === '1' && existing &&
      String(existing.ref1Name || '').trim() && String(existing.ref1Phone || '').trim() &&
      String(existing.ref2Name || '').trim() && String(existing.ref2Phone || '').trim() &&
      String(existing.ref3Name || '').trim() && String(existing.ref3Phone || '').trim();
    let ref1Name, ref1Rel, ref1PhoneN, ref2Name, ref2Rel, ref2PhoneN, ref3Name, ref3Rel, ref3PhoneN;
    if (reuseRefs) {
      ref1Name = String(existing.ref1Name).trim(); ref1Rel = String(existing.ref1Rel || '').trim(); ref1PhoneN = String(existing.ref1Phone).trim();
      ref2Name = String(existing.ref2Name).trim(); ref2Rel = String(existing.ref2Rel || '').trim(); ref2PhoneN = String(existing.ref2Phone).trim();
      ref3Name = String(existing.ref3Name).trim(); ref3Rel = String(existing.ref3Rel || '').trim(); ref3PhoneN = String(existing.ref3Phone).trim();
    } else {
      ref1Name = String(form.ref1Name || '').trim(); ref1Rel = String(form.ref1Rel || '').trim();
      ref2Name = String(form.ref2Name || '').trim(); ref2Rel = String(form.ref2Rel || '').trim();
      ref3Name = String(form.ref3Name || '').trim(); ref3Rel = String(form.ref3Rel || '').trim();
      const ref1Ph = vPhone_(form.ref1Phone), ref2Ph = vPhone_(form.ref2Phone), ref3Ph = vPhone_(form.ref3Phone);
      if (!ref1Name || ref1Name.length < 10 || !ref1Rel || !ref1Ph.ok) throw new Error('Completá la Referencia 1: nombre (mín. 10 caracteres), vínculo y un teléfono argentino válido.'); // V-27 / V-35
      if (!ref2Name || ref2Name.length < 10 || !ref2Rel || !ref2Ph.ok) throw new Error('Completá la Referencia 2: nombre (mín. 10 caracteres), vínculo y un teléfono argentino válido.'); // V-27 / V-35
      if (!ref3Name || ref3Name.length < 10 || !ref3Rel || !ref3Ph.ok) throw new Error('Completá la Referencia 3: nombre (mín. 10 caracteres), vínculo y un teléfono argentino válido.'); // V-27 / V-35
      ref1PhoneN = ref1Ph.norm; ref2PhoneN = ref2Ph.norm; ref3PhoneN = ref3Ph.norm;
    }

    // V-26 — compromiso de pago: acuse explícito obligatorio (devolución, mora, consecuencias legales
    // y comunicación ante atrasos como condición para préstamos futuros).
    if (!form.agreeRepay || !form.agreeMora || !form.agreeConseq || !form.agreeContact)
      throw new Error('Debe aceptar todos los compromisos de pago para enviar la solicitud.');
    if (!form.agreeOwnLoan) throw new Error('Debe confirmar que el préstamo es a su nombre y es su responsabilidad pagarlo.');
    if (!form.agreeRefs) throw new Error('Debe confirmar que sus referencias son mayores de 18 años, tienen WhatsApp válido y autoriza su contacto.');
    if (!form.agree) throw new Error('Debe aceptar los Términos y Condiciones para enviar la solicitud.');
    if (!form.agreeData) throw new Error('Debe autorizar la captura y el almacenamiento de su información para enviar la solicitud.');

    // V-08 — fotos del DNI: obligatorias para TODOS (nuevos y existentes).
    if (!hasFile_(form.dniPhoto) || !hasFile_(form.cuilPhoto)) throw new Error('Subí ambas fotos del DNI, nítidas y completas.');

    // Advertencias no bloqueantes de duplicado (V-05 / V-07).
    const warnings = [];
    const emailDup = emailDupOtherDni_(emV.norm, dnV.norm);
    if (emailDup.length) warnings.push('Este correo ya figura para otro solicitante (' + emailDup.map(x => x.id).join(', ') + ').');
    const phoneDup = phone ? phoneDupOtherDni_(phone, dnV.norm) : [];
    if (phoneDup.length) warnings.push('Este teléfono ya figura para otro solicitante (' + phoneDup.map(x => x.id).join(', ') + ').');
    // V-28 (BLOQUEA) — el teléfono de una referencia no puede ser el del solicitante ni repetirse
    // entre las tres referencias. Se compara contra el E.164 del solicitante (el teléfono de un
    // cliente que vuelve llega crudo desde "Clientes") y corre SIEMPRE, aun con referencias en
    // archivo (datos previos a la regla).
    {
      const appPhoneN = normPhoneE164_(phone) || String(phone || '').trim();
      if (appPhoneN && (ref1PhoneN === appPhoneN || ref2PhoneN === appPhoneN || ref3PhoneN === appPhoneN))
        throw new Error('El teléfono de una referencia no puede ser el mismo que el del solicitante.');
      if ((ref1PhoneN && (ref1PhoneN === ref2PhoneN || ref1PhoneN === ref3PhoneN)) ||
          (ref2PhoneN && ref2PhoneN === ref3PhoneN))
        throw new Error('Las referencias no pueden repetir el mismo teléfono.');
    }
    // V-38 (BLOQUEA) — a lo sumo UNA de las tres referencias puede ser cliente existente.
    // No se revela cuál ni quién (evita enumerar clientes); el detalle va al prestamista.
    const refCli = [refClienteMatch_(ref1PhoneN, dnV.norm), refClienteMatch_(ref2PhoneN, dnV.norm), refClienteMatch_(ref3PhoneN, dnV.norm)];
    if (refCli.filter(Boolean).length > 1)
      throw new Error('Como máximo una de tus referencias puede ser cliente nuestro. Reemplazá alguna referencia por una persona que no sea cliente.');

    // V-40 (ADVIERTE) — conexiones por teléfono: informativo para el prestamista (columna
    // «Conexiones por teléfono» + correo de aviso). Nunca bloquea; un error acá tampoco.
    let v40 = null;
    try {
      v40 = conexionesPorTelefono_(normPhoneE164_(phone) || String(phone || '').trim(),
        [{ slot: 'Ref 1', name: ref1Name, phoneN: ref1PhoneN },
         { slot: 'Ref 2', name: ref2Name, phoneN: ref2PhoneN },
         { slot: 'Ref 3', name: ref3Name, phoneN: ref3PhoneN }], dnV.norm);
    } catch (e) { logError_('submitIntakeSmart:v40', e); }

    // V-41 (ADVIERTE) — alerta de fraude por conexión: si el solicitante está conectado con un
    // cliente marcado como fraudulento, se informa al prestamista (columna «Alerta de fraude» +
    // correo). Nunca bloquea; un error acá tampoco (fail-open).
    let v41 = null;
    try {
      v41 = fraudeConexiones_({
        dniNorm: dnV.norm, emailNorm: emV.norm,
        phoneN: normPhoneE164_(phone) || String(phone || '').trim(), address: address,
        refs: [{ slot: 'Ref 1', name: ref1Name, phoneN: ref1PhoneN },
               { slot: 'Ref 2', name: ref2Name, phoneN: ref2PhoneN },
               { slot: 'Ref 3', name: ref3Name, phoneN: ref3PhoneN }],
      });
    } catch (e) { logError_('submitIntakeSmart:v41', e); }

    // V-42 (ADVIERTE) — alerta de feriado/vacaciones: la fecha de la solicitud o la de vencimiento
    // (proyectada = solicitud + plazo) cae en un feriado, su semana o enero/febrero. Fail-open.
    let v42 = null;
    try {
      const reqD = new Date(), dueD = addDays_(reqD, termDays_(term) || 0);
      v42 = feriadoCheck_([{ label: 'Solicitud', date: reqD }, { label: 'Vencimiento', date: dueD }]);
    } catch (e) { logError_('submitIntakeSmart:v42', e); }

    // V-39 (BLOQUEA) — límite de personas distintas por IP/dispositivo/GPS/domicilio. Corre ANTES
    // de cualquier escritura (alta de cliente, fotos, fila en "Nuevos Prestatarios"). Un error
    // interno del control nunca bloquea la solicitud (fail-open; la aprobación re-chequea).
    const devFp = (typeof deviceFingerprint_ === 'function') ? deviceFingerprint_((meta && meta.device) || {}) : '';
    let v39 = null;
    try {
      const dloc = (meta && meta.device && meta.device.loc) || {};
      v39 = checkUbicacionV39_({
        dniNorm: dnV.norm, clientId: existing ? existing.id : '',
        ip: String((meta && meta.ip) || ''), deviceFp: devFp,
        token: String((meta && meta.device && meta.device.token) || ''),
        gps: String(dloc.gps || ''), address: address,
      });
    } catch (e) { logError_('submitIntakeSmart:v39', e); }
    if (v39 && !v39.ok) {
      // Rastro forense del intento bloqueado (sin crear cliente ni fila de solicitud).
      try {
        const devMetaBlq = Object.assign({}, meta, { deviceFp: devFp });
        if (typeof logDeviceInfo_ === 'function')
          logDeviceInfo_({ loanId: '(bloqueada V-39)', clientId: existing ? existing.id : '', dni: dnV.norm, name: name, email: emV.norm, direccion: address }, existing ? existing.id : '', devMetaBlq);
      } catch (e) { logError_('submitIntakeSmart:v39Log', e); }
      throw new Error(v39MensajeSolicitante_(v39.exceeded));
    }

    // V-39 (informativo) — domicilio del DNI (OCR) vs declarado: SOLO informa al
    // prestamista, NUNCA bloquea. Fail-open como el resto de los controles no esenciales.
    let dvDom = null;
    try { dvDom = domicilioDniVerdict_(dnV.norm, existing ? existing.id : '', address); }
    catch (e) { logError_('submitIntakeSmart:domicilioDni', e); }

    const rate = termRateDays_(term), interest = round2_(amount * rate), total = round2_(amount * (1 + rate));

    // Alta / reutilización del cliente (esquema normalizado).
    const dupFlag = (emailDup.length || phoneDup.length) ? 'REVISAR' : '';
    const clientId = isReturning ? existing.id
      : getOrCreateClienteV2_(name, emV.norm, dnV.norm, phone, {
        duplicado: dupFlag,
        nota: warnings.length ? 'Contacto compartido detectado en el alta.' : '',
        cuil: cuil,
        address: address,
      });
    // Cliente existente: guardar/actualizar CUIL y Dirección si cambiaron o faltaban.
    if (isReturning && existing && existing.row) {
      if (String(existing.cuil || '').replace(/\D/g, '') !== cuil) updateClienteCuil_(existing.row, cuil);
      if (String(existing.address || '').trim() !== address) updateClienteDireccion_(existing.row, address);
    }
    // Si es duplicado y el cliente ya existía, marcarlo para revisión manual.
    if (dupFlag && existing && existing.row) markClienteDuplicado_(existing.row, 'REVISAR', 'Contacto compartido detectado en solicitud.');

    // Fotos → carpeta del prestatario.
    const folder = borrowerFolder_(borrowerFolderName_(name, dnV.norm));
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const dniUrl = hasFile_(form.dniPhoto) ? savePhoto_(folder, form.dniPhoto, name + ' DNI ' + stamp) : '';
    const cuilUrl = hasFile_(form.cuilPhoto) ? savePhoto_(folder, form.cuilPhoto, name + ' DNI dorso ' + stamp) : '';
    // Fotos del DNI del titular (cuenta de terceros): misma convención de nombre para que el OCR
    // de "Verificación de DNI" las lea con el nombre del titular.
    const holderFrontUrl = isThirdParty ? savePhoto_(folder, form.holderDniFront, holderName + ' DNI ' + stamp) : '';
    const holderBackUrl = isThirdParty ? savePhoto_(folder, form.holderDniBack, holderName + ' DNI dorso ' + stamp) : '';

    // NUEVOS CONTROLES ADVISORIOS (V-43 velocidad · V-44 solicitud duplicada · V-46 cuenta destino ·
    // V-47 correo · V-49 nombre casi igual). Todos ADVIERTEN, nunca bloquean (fail-open). PERFORMANCE:
    // reutilizan los cachés ya cargados (clientesRows_, prestamosPorCliente_); solo V-44 agrega UNA
    // lectura por lote de «Nuevos Prestatarios». Se consolidan en la columna «Alertas adicionales».
    let extraAlertas = [], nExtra = 0;
    try {
      const appPhoneN = normPhoneE164_(phone) || String(phone || '').trim();
      const v43 = velocidadReprestamo_(clientId);
      if (v43 && v43.texts.length) { extraAlertas.push('🔁 ' + v43.texts.join(' · ')); nExtra++; }
      const v44n = solicitudPendienteDuplicada_(dnV.norm, appPhoneN, emV.norm);
      if (v44n > 0) { extraAlertas.push('📄 ' + v44n + ' solicitud(es) pendiente(s) de la misma identidad'); nExtra++; }
      const v46 = needsAccount ? vCuentaDestino_(payDetails) : null;
      if (v46 && !v46.ok) { extraAlertas.push('🏦 ' + v46.msg); nExtra++; }
      const v47 = emailDomainRisk_(emV.norm);
      if (v47 && v47.msg) { extraAlertas.push('✉ ' + v47.msg); nExtra++; }
      const v49 = nombreCasiIgual_(name, dnV.norm);
      if (v49 && v49.texts.length) { extraAlertas.push('👥 ' + v49.texts.join(' · ')); nExtra++; }
      // V-54 — cliente marcado ALTO RIESGO por el marcado diario (historial de pago + BCRA).
      if (existing && existing.altoRiesgo) { extraAlertas.push('🔺 Cliente ALTO RIESGO' + (existing.altoRiesgoMotivo ? ': ' + existing.altoRiesgoMotivo : '')); nExtra++; }
    } catch (e) { logError_('submitIntakeSmart:extraAlertas', e); }

    // Registro en "Nuevos Prestatarios" (mismo orden de columnas que NB).
    const ss = getSS_();
    const nb = ss.getSheetByName(CFG.SHEETS.NEW) || setupNew_(ss) || ss.getSheetByName(CFG.SHEETS.NEW);
    // Cols: 1 Fecha,2 Nombre,3 ⚠ Alertas,4 Correo,5 DNI,6 Teléfono,7 Monto,8 Plazo,9 Notas,
    //       10 dniFrente,11 dniDorso,12 Verificado?,13 Rechazar?,14 Resultado,
    //       15 Verificar BCRA?,16 Parámetro BCRA,17 CUIL. (El '' tras el nombre es «⚠ Alertas».)
    const rowVals = [new Date(), safeCell_(name), '', emV.norm, dnV.norm, phone, amount, term, safeCell_(notes), dniUrl, cuilUrl,
      false, false, 'Pendiente de verificación', false, 'DNI', cuil];
    const row = nbAppend_(nb, rowVals);
    // PERF: TODOS los campos extra de "Nuevos Prestatarios" en UN solo setValues (forma de pago,
    // dirección, referencias, compromiso y datos de la cuenta de destino / titular). Antes eran ~16
    // setSheetFieldByHeader_ (cada uno releía el encabezado + 1 setValue). El formato de fecha/monto
    // ya viene de la columna (setupNew_), así que no hace falta setNumberFormat por fila.
    try {
      // ⚠ Alertas (junto al nombre): recuento de REGLAS disparadas (1 por regla): V-05 correo
      // duplicado, V-07 teléfono duplicado, V-39 ubicación/dispositivo (o domicilio del DNI que no
      // coincide), V-40 conexiones por teléfono, V-41 fraude, V-42 feriado.
      const nAlertas =
        ((((v39 && v39.alertas && v39.alertas.length) || (dvDom && dvDom.msg && dvDom.verdict !== 'COINCIDE')) ? 1 : 0)) +
        ((v40 && v40.items.length) ? 1 : 0) +
        ((v41 && v41.texts.length) ? 1 : 0) +
        ((v42 && v42.reasons.length) ? 1 : 0) +
        ((emailDup && emailDup.length) ? 1 : 0) +
        ((phoneDup && phoneDup.length) ? 1 : 0) +
        (nExtra || 0); // V-43/44/46/47/49 (una por regla disparada)
      const nbFields = {
        '⚠ Alertas': nAlertas ? ('⚠ ' + nAlertas) : '',
        'Forma de Pago': safeCell_(payMethodFull),
        'Dirección': safeCell_(address),
        'Ref 1 Nombre': safeCell_(ref1Name), 'Ref 1 Vínculo': safeCell_(ref1Rel), 'Ref 1 Teléfono': ref1PhoneN,
        'Ref 2 Nombre': safeCell_(ref2Name), 'Ref 2 Vínculo': safeCell_(ref2Rel), 'Ref 2 Teléfono': ref2PhoneN,
        'Ref 3 Nombre': safeCell_(ref3Name), 'Ref 3 Vínculo': safeCell_(ref3Rel), 'Ref 3 Teléfono': ref3PhoneN,
        'Compromiso aceptado': new Date(),
        '¿Cuenta propia?': isThirdParty ? 'No (tercero)' : 'Sí',
        // V-39: coincidencias que NO superan el máximo (informativas para el prestamista).
        // V-39: coincidencias que no superan el máximo + cotejo del domicilio del DNI
        // (solo los veredictos de alerta; COINCIDE sería ruido en una columna de alertas).
        'Alerta ubicación/dispositivo': (function () {
          const alertas39 = ((v39 && v39.alertas) || []).concat(
            (dvDom && dvDom.msg && dvDom.verdict !== 'COINCIDE') ? [dvDom.msg] : []);
          return alertas39.length ? safeCell_('⚠ ' + alertas39.join(' · ')) : '';
        })(),
        // V-40: conexiones por teléfono (informativas para el prestamista).
        'Conexiones por teléfono': (v40 && v40.items.length) ? safeCell_('🔗 ' + v40.items.join(' · ')) : '',
        // V-41: alerta de fraude por conexión (informativa para el prestamista).
        'Alerta de fraude': (v41 && v41.texts.length) ? safeCell_('🚩 ' + v41.texts.join(' · ')) : '',
        // V-42: alerta de feriado/vacaciones (informativa para el prestamista).
        'Alerta de feriado': (v42 && v42.reasons.length) ? safeCell_('📅 ' + v42.reasons.join(' · ')) : '',
        // V-43/44/46/47/49: alertas adicionales consolidadas (informativas para el prestamista).
        'Alertas adicionales': extraAlertas.length ? safeCell_(extraAlertas.join(' | ')) : '',
      };
      if (isThirdParty) {
        nbFields['Titular de la cuenta'] = safeCell_(holderName);
        nbFields['DNI del titular'] = holderDniN;
        nbFields['Correo del titular'] = holderEmailN;
        nbFields['Teléfono del titular'] = holderPhoneN;
        nbFields['DNI titular (frente)'] = holderFrontUrl;
        nbFields['DNI titular (dorso)'] = holderBackUrl;
        nbFields['Avisar al titular 📲'] = '';
      }
      const nbCols = setSheetFieldsByHeader_(nb, row, nbFields);
      if (isThirdParty && holderWaUrl && nbCols['Avisar al titular 📲'])
        nb.getRange(row, nbCols['Avisar al titular 📲']).setFormula('=HYPERLINK("' + holderWaUrl + '","📲 Avisar al titular")');
      // Enlaces de WhatsApp a las referencias (preguntar si conocen al solicitante). Solo si las
      // columnas ya existen (creadas junto al teléfono por setupNew_/«Aplicar novedades»); si no,
      // las completa luego fillRefWaLinks_. Vale para referencias nuevas y reutilizadas.
      const refWaH = headerMap_(nb);
      if (refWaH['Avisar Ref 1 📲']) { const fr1 = refWaFormula_(ref1Name, ref1PhoneN, ref1Rel, name); if (fr1) nb.getRange(row, refWaH['Avisar Ref 1 📲']).setFormula(fr1); }
      if (refWaH['Avisar Ref 2 📲']) { const fr2 = refWaFormula_(ref2Name, ref2PhoneN, ref2Rel, name); if (fr2) nb.getRange(row, refWaH['Avisar Ref 2 📲']).setFormula(fr2); }
      if (refWaH['Avisar Ref 3 📲']) { const fr3 = refWaFormula_(ref3Name, ref3PhoneN, ref3Rel, name); if (fr3) nb.getRange(row, refWaH['Avisar Ref 3 📲']).setFormula(fr3); }
    } catch (e) { logError_('submitIntakeSmart:nbFields', e); }
    // PERF: campos extra del cliente (forma de pago + referencias) en UN solo setValues.
    try {
      const cliFields = {
        'Ref 1 Nombre': safeCell_(ref1Name), 'Ref 1 Vínculo': safeCell_(ref1Rel), 'Ref 1 Teléfono': ref1PhoneN,
        'Ref 2 Nombre': safeCell_(ref2Name), 'Ref 2 Vínculo': safeCell_(ref2Rel), 'Ref 2 Teléfono': ref2PhoneN,
        'Ref 3 Nombre': safeCell_(ref3Name), 'Ref 3 Vínculo': safeCell_(ref3Rel), 'Ref 3 Teléfono': ref3PhoneN,
      };
      cliFields[CLIENTE_PAY_HEADER] = safeCell_(payMethodFull);
      setClienteFieldsByHeader_(clientId, cliFields);
    } catch (e) { logError_('submitIntakeSmart:clienteFields', e); }

    // Dispositivo del solicitante: se registra en "Dispositivos" (best-effort), con la misma huella
    // y ubicación que se captura en la firma. Un fallo acá NUNCA interrumpe la solicitud.
    try {
      const devMeta = meta || {};
      devMeta.deviceFp = devFp; // ya calculada para el control V-39
      if (typeof logDeviceInfo_ === 'function')
        logDeviceInfo_({ loanId: '(solicitud)', clientId: clientId, dni: dnV.norm, name: name, email: emV.norm, direccion: address }, clientId, devMeta);
    } catch (e) { logError_('submitIntakeSmart:dispositivo', e); }

    // ── Auto-aprobación INMEDIATA de clientes recurrentes SIN deuda vigente ──────────────
    // Si corresponde (ver autoAprobarRecurrenteOk_), se aprueba AL INSTANTE por el MISMO camino que
    // la casilla "Verificado?" (verifyApplicantV2_, SIN anular límites): la fila se MUEVE a
    // "Prestatarios" y se le envía el contrato para firmar. Lo que no cumpla una regla de negocio se
    // rebota solo a revisión MANUAL (verifyApplicantV2_ deja el motivo en "Resultado"). Un fallo acá
    // NUNCA interrumpe la solicitud: el solicitante siempre recibe su acuse.
    let autoAprobado = false, autoLoanId = '';
    try {
      if (autoAprobarRecurrenteOk_(isReturning, clientId, dnV.norm, amount, warnings)) {
        const resAuto = verifyApplicantV2_(nb, row, false);
        if (resAuto && resAuto.ok) { autoAprobado = true; autoLoanId = String(resAuto.loanId || ''); }
      }
    } catch (e) { logError_('submitIntakeSmart:autoAprobar', e); }

    // Correo de confirmación al solicitante (solo si NO se auto-aprobó: en ese caso ya recibió el
    // contrato para firmar, que hace de acuse).
    if (!autoAprobado) try {
      sendBrandedEmail_(emV.norm, 'Solicitud recibida',
        'Estimado/a ' + name + ', recibimos su solicitud de préstamo por ' + fmtMoney_(amount) + ' a ' +
        termLabelDays_(term) + ' (total a devolver ' + fmtMoney_(total) + '). La revisaremos y nos pondremos en contacto.',
        acuseSolicitudHtml_({
          nombre: name,
          montoTxt: fmtMoney_(amount),
          plazoTxt: termLabelDays_(term),
          interesPct: Math.round(rate * 100) + ' %',
          interesTxt: fmtMoney_(interest),
          totalTxt: fmtMoney_(total),
          cuotasTxt: term === 90 ? '3 cuotas mensuales de aprox. ' + fmtMoney_(round2_(total / 3)) : 'pago único al vencimiento',
          moraDiaTxt: fmtMoney_(round2_(total * lateFeeRate_())),
        }), { cc: ccSolicitudesFirmas_() });
    } catch (e) { logError_('submitIntakeSmart:email', e); }

    // Aviso al prestamista con los datos de la solicitud.
    try {
      const recipients = noticeRecipients_();
      if (recipients.length) {
        const avail = fundStats_().net; // neto real: puede ser negativo (sobregiro)
        const warnHtml = warnings.length ? '<p style="color:#a50e0e"><b>⚠ Revisar:</b> ' + esc_(warnings.join(' ')) + '</p>' : '';
        sendBrandedEmail_(recipients.join(','), (autoAprobado ? '✓ Aprobado automáticamente — ' : 'Nueva solicitud de préstamo — ') + name,
          'Nueva solicitud de ' + name + ' por ' + fmtMoney_(amount) + ' a ' + termLabelDays_(term) + '.',
          '<p>Se recibió una <b>nueva solicitud de préstamo</b>' + (isReturning ? ' de un <b>cliente existente</b> (' + esc_(clientId) + ')' : ' de un <b>cliente nuevo</b>') + '.</p>' + warnHtml +
          '<table style="border-collapse:collapse">' +
          row_('ID Cliente', esc_(clientId)) + row_('Nombre completo', esc_(name)) + row_('Correo', esc_(emV.norm)) +
          row_('DNI', esc_(dnV.norm)) + row_('Teléfono', esc_(phone)) + (cuil ? row_('CUIL', esc_(cuil)) : '') +
          row_('Monto solicitado', '<b>' + fmtMoney_(amount) + '</b>') +
          row_('Plazo', termLabelDays_(term) + ' (' + termRatePctDays_(term) + ')') +
          row_('Interés', fmtMoney_(interest)) + row_('Total a devolver', fmtMoney_(total)) +
          row_('Notas / Motivo', esc_(notes)) +
          row_('Forma de pago preferida', esc_(payMethodFull)) +
          (isThirdParty
            ? row_('Cuenta de un tercero', '<b style="color:#a50e0e">SÍ</b> — ' + esc_(holderName) + ' · DNI ' + esc_(holderDniN) + ' · ' + esc_(holderEmailN) + ' · Tel ' + esc_(holderPhoneN)) +
              row_('DNI del titular (frente)', holderFrontUrl ? '<a href="' + holderFrontUrl + '">Ver documento</a>' : '—') +
              row_('DNI del titular (dorso)', holderBackUrl ? '<a href="' + holderBackUrl + '">Ver documento</a>' : '—') +
              row_('Avisar al titular (WhatsApp)', holderWaUrl ? '<a href="' + holderWaUrl + '">&#128242; Pedir conformidad al titular</a>' : '— (sin teléfono válido para WhatsApp)') +
              row_('⚠ Acción requerida', 'Antes de aprobar: pedile la conformidad al titular (botón de arriba o «Avisar al titular &#128242;» en la fila) y tildá «Titular acepta?».')
            : (needsAccount ? row_('Cuenta de destino', (payDetails ? '<b>' + esc_(payDetails) + '</b> — ' : '') + 'a nombre del solicitante') : '')) +
          row_('Referencia 1 (familiar)', esc_(ref1Name + ' · ' + ref1Rel + ' · ' + ref1PhoneN) + (reuseRefs ? ' <i>(en archivo)</i>' : '') + (refCli[0] ? ' — <b style="color:#a50e0e">cliente ' + esc_(refCli[0].id) + '</b>' : '')) +
          row_('Referencia 2 (no familiar)', esc_(ref2Name + ' · ' + ref2Rel + ' · ' + ref2PhoneN) + (reuseRefs ? ' <i>(en archivo)</i>' : '') + (refCli[1] ? ' — <b style="color:#a50e0e">cliente ' + esc_(refCli[1].id) + '</b>' : '')) +
          row_('Referencia 3 (adicional)', esc_(ref3Name + ' · ' + ref3Rel + ' · ' + ref3PhoneN) + (reuseRefs ? ' <i>(en archivo)</i>' : '') + (refCli[2] ? ' — <b style="color:#a50e0e">cliente ' + esc_(refCli[2].id) + '</b>' : '')) +
          ((v39 && v39.alertas && v39.alertas.length) ? row_('⚠ Alerta ubicación/dispositivo', esc_(v39.alertas.join(' · '))) : '') +
          ((dvDom && dvDom.msg) ? row_((dvDom.verdict === 'COINCIDE' ? '✓' : '⚠') + ' Domicilio del DNI', esc_(dvDom.msg)) : '') +
          ((v40 && v40.items.length) ? row_('&#128279; Conexiones por teléfono', esc_(v40.items.join(' · '))) : '') +
          ((v41 && v41.items.length)
            ? row_('&#128681; Alerta de FRAUDE', '<b style="color:#a50e0e">' +
                v41.items.map(it => esc_(it.id + ' (' + it.name + '): ' + it.reasons.join('; ') + ' — ' + it.loans)).join('<br>') + '</b>')
            : '') +
          ((v42 && v42.reasons.length) ? row_('&#128197; Alerta de feriado', esc_(v42.reasons.join(' · '))) : '') +
          row_('Compromisos de pago', 'Aceptados ✓') +
          row_('Foto del frente del DNI', dniUrl ? '<a href="' + dniUrl + '">Ver documento</a>' : '— (cliente ya verificado)') +
          row_('Foto del dorso del DNI', cuilUrl ? '<a href="' + cuilUrl + '">Ver documento</a>' : '— (cliente ya verificado)') +
          row_('Efectivo disponible para prestar', (avail < amount ? '<b style="color:#900">' : '<b>') + fmtMoney_(avail) + '</b>' + (avail < amount ? ' ⚠ fondo insuficiente' : '')) +
          '</table>' +
          (autoAprobado
            ? '<p style="color:#137333"><b>✓ Aprobado automáticamente</b> (cliente recurrente sin deuda vigente). Préstamo <b>' + esc_(autoLoanId) + '</b> — se le envió el contrato para firmar. No requiere acción.</p>'
            : '<p>Revísela en la hoja <b>Nuevos Prestatarios</b> y tilde <b>Verificado?</b> para aprobar o <b>Rechazar?</b> para archivar.</p>'));
      }
    } catch (e) { logError_('submitIntakeSmart:lenderEmail', e); }

    return {
      ok: true, returning: isReturning, clientId: clientId,
      name: name, email: emV.norm, dni: dnV.norm, phone: phone,
      term: term, termLabel: termLabelDays_(term), ratePct: termRatePctDays_(term),
      amountFmt: fmtMoney_(amount), interestFmt: fmtMoney_(interest), totalFmt: fmtMoney_(total),
      warnings: warnings,
      autoAprobado: autoAprobado, loanId: autoLoanId,
      message: autoAprobado
        ? '¡Aprobado al instante, ' + name + '! Te enviamos el contrato a tu correo para que lo firmes.'
        : '¡Solicitud recibida! Gracias, ' + name + '.',
    };
  });
}

/* ===================== AUTO-APROBACIÓN DE RECURRENTES (inmediata) ===================== */
// Clientes que VUELVEN y NO tienen deuda vigente se aprueban AL INSTANTE desde submitIntakeSmart,
// por el MISMO camino que la casilla "Verificado?" (verifyApplicantV2_, SIN anular límites). Apagada
// por defecto (Configuración). Estas funciones solo DECIDEN si intentar; las reglas de negocio
// absolutas las aplica verifyApplicantV2_ al aprobar y rebotan a revisión manual lo que no cumpla.

/** Lee un ajuste SÍ/NO de "Configuración". Vacío o cualquier otro valor = NO (apagado). */
function settingSiNo_(key) {
  const v = String(getSetting_(key) || '').trim().toUpperCase();
  return v === 'SÍ' || v === 'SI';
}

/** ¿Está activa la auto-aprobación inmediata de clientes recurrentes? (Configuración; apagada por defecto). */
function autoAprobarActivo_() { return settingSiNo_('Auto-aprobar recurrentes (SÍ/NO)'); }

/**
 * ¿Corresponde INTENTAR la auto-aprobación inmediata de esta solicitud? Reglas (todas obligatorias):
 *   • "Auto-aprobar recurrentes (SÍ/NO)" = SÍ (apagado por defecto),
 *   • el cliente YA existe (vuelve) y tiene ID,
 *   • NO tiene ningún préstamo vigente (clientLoanCount_ == 0 → todos PAGADO/SALDADO, sin activos ni vencidos),
 *   • sin advertencias de contacto duplicado (si las hay → revisión manual).
 * Palancas OPCIONALES (apagadas por defecto) que SOLO restringen:
 *   • "Auto-aprobar: monto máximo" (> 0): el monto no puede superarlo,
 *   • "Auto-aprobar: exigir estado al día (SÍ/NO)": historial sin mora vigente ni baja de nivel,
 *   • "Auto-aprobar: exigir BCRA OK (SÍ/NO)": BCRA con decisión "OK" (ante error/duda → manual).
 * Las reglas ABSOLUTAS (bloqueo V-33, límite por historial V-32, fondos V-09, concentración V-10,
 * fotos/referencias/titular) NO se evalúan acá: las aplica verifyApplicantV2_ al aprobar. Solo lectura.
 */
function autoAprobarRecurrenteOk_(isReturning, clientId, dni, amount, warnings) {
  if (!autoAprobarActivo_()) return false;
  if (!isReturning || !clientId) return false;
  if (warnings && warnings.length) return false;               // contacto duplicado → revisión manual
  if (clientLoanCount_(clientId) !== 0) return false;          // tiene préstamo vigente
  const topeExtra = settingMoney_('Auto-aprobar: monto máximo', 0);
  if (topeExtra > 0 && Number(amount) > topeExtra) return false;
  if (settingSiNo_('Auto-aprobar: exigir estado al día (SÍ/NO)')) {
    const h = repaymentHistory_(dni);
    if (h.everDefaulted || h.demotionSteps > 0) return false;
  }
  if (settingSiNo_('Auto-aprobar: exigir BCRA OK (SÍ/NO)')) {
    try {
      const r = consultarBcra_(dni);
      if (!r || String(r.decision || '').trim().toUpperCase() !== 'OK') return false;
    } catch (e) { logError_('autoAprobarRecurrenteOk_:bcra', e); return false; }  // ante duda → manual
  }
  return true;
}

/* ============ VALIDADORES DE APROBACIÓN / INTEGRIDAD ============ */
// Reutilizables desde el flujo de aprobación (onEdit "Verificado?") de
// LoanManagerV2. Devuelven { ok, msg } — NO envían correos.

/** Exposición total (Capital) de un cliente en "Prestatarios", opcionalmente
 *  agrupando contactos compartidos (V-12). */
function clientExposure_(clientId, groupSharedContacts) {
  const bs = getSS_().getSheetByName(CFG.SHEETS.BORROWERS);
  if (!bs || bs.getLastRow() < 2) return 0;
  let ids = [String(clientId).trim()];
  if (groupSharedContacts) {
    const me = clientesRows_().filter(o => o.id === String(clientId).trim())[0];
    if (me) {
      clientesRows_().forEach(o => {
        if (o.id && o.id !== me.id && ((me.emailNorm && o.emailNorm === me.emailNorm) || (me.phoneNorm && o.phoneNorm === me.phoneNorm))) {
          if (ids.indexOf(o.id) < 0) ids.push(o.id);
        }
      });
    }
  }
  // Resolver ID Cliente y Capital por NOMBRE de encabezado (robusto al layout migrado/nuevo).
  const H = headerIndex_(bs);
  const cliC = colByAny_(H, ['ID Cliente']) || PB.CLIENT_ID;
  const capC = colByAny_(H, ['Capital']) || PB.PRINCIPAL;
  const clis = bs.getRange(2, cliC, bs.getLastRow() - 1, 1).getValues();
  const caps = bs.getRange(2, capC, bs.getLastRow() - 1, 1).getValues();
  let sum = 0;
  for (let i = 0; i < clis.length; i++) { if (ids.indexOf(String(clis[i][0]).trim()) >= 0) sum += Number(caps[i][0]) || 0; }
  return round2_(sum);
}

/** Cantidad de préstamos VIGENTES (con saldo) del cliente en "Prestatarios".
 *  Solo cuentan los que aún se deben (ACTIVO/VENCIDO); los PAGADO/SALDADO NO cuentan
 *  para el tope de préstamos simultáneos (V-25). */
function clientLoanCount_(clientId) {
  const bs = getSS_().getSheetByName(CFG.SHEETS.BORROWERS);
  if (!bs || bs.getLastRow() < 2) return 0;
  const id = String(clientId || '').trim();
  if (!id) return 0;
  const H = headerIndex_(bs);
  const cliC = colByAny_(H, ['ID Cliente']) || PB.CLIENT_ID;
  const stC = colByAny_(H, ['Estado']) || PB.STATE;
  const data = bs.getRange(2, 1, bs.getLastRow() - 1, Math.max(cliC, stC)).getValues();
  let n = 0;
  data.forEach(r => {
    if (String(r[cliC - 1]).trim() !== id) return;
    const st = String(r[stC - 1] || '').trim().toUpperCase();
    if (st === ST.PAID || st === ST.CLEARED) return; // PAGADO/SALDADO no ocupan cupo
    n++;
  });
  return n;
}

/* ========== RESUMEN DE PRÉSTAMOS POR CLIENTE (V-39/V-40 — detalle al prestamista) ========== */

// Caché por ejecución: ID Cliente → [{loanId, estado, saldo}] (UNA lectura de "Prestatarios").
let _prestamosResumenCache = null;
function invalidatePrestamosResumen_() { _prestamosResumenCache = null; }
function prestamosPorCliente_() {
  if (_prestamosResumenCache) return _prestamosResumenCache;
  _prestamosResumenCache = {};
  const bs = getSS_().getSheetByName(CFG.SHEETS.BORROWERS);
  if (!bs || bs.getLastRow() < 2) return _prestamosResumenCache;
  const H = headerIndex_(bs);
  const idC = colByAny_(H, ['ID Préstamo', 'ID Prestamo']) || PB.LOAN_ID;
  const cliC = colByAny_(H, ['ID Cliente']) || PB.CLIENT_ID;
  const salC = colByAny_(H, ['Saldo Pendiente']) || PB.BALANCE;
  const stC = colByAny_(H, ['Estado']) || PB.STATE;
  const fchC = colByAny_(H, ['Fecha del Préstamo', 'Fecha Préstamo', 'Fecha de Préstamo', 'Fecha Prestamo']) || PB.LOAN_DATE; // V-43 — fecha de alta
  const data = bs.getRange(2, 1, bs.getLastRow() - 1, Math.max(idC, cliC, salC, stC, fchC)).getValues();
  data.forEach(r => {
    const cid = String(r[cliC - 1] || '').trim();
    const lid = String(r[idC - 1] || '').trim();
    if (!cid || !lid) return;
    (_prestamosResumenCache[cid] = _prestamosResumenCache[cid] || []).push({
      loanId: lid,
      estado: String(r[stC - 1] || '').trim().toUpperCase(),
      saldo: Number(r[salC - 1]) || 0,
      fecha: (fchC && r[fchC - 1] instanceof Date) ? r[fchC - 1] : null, // V-43
    });
  });
  return _prestamosResumenCache;
}

/**
 * Resumen en texto plano de los préstamos del cliente, para las superficies del
 * PRESTAMISTA (correo, Resultado, columnas de alerta). Vigentes con saldo; los
 * cerrados solo se cuentan. Ej.: 'L-0034 VENCIDO $ 12.000 · L-0040 ACTIVO $ 50.000'
 * | 'sin préstamos vigentes (3 saldados)' | 'sin préstamos'.
 */
function resumenPrestamos_(clientId) {
  const loans = prestamosPorCliente_()[String(clientId || '').trim()] || [];
  if (!loans.length) return 'sin préstamos';
  const vigentes = loans.filter(l => l.estado !== ST.PAID && l.estado !== ST.CLEARED);
  if (!vigentes.length) return 'sin préstamos vigentes (' + loans.length + ' saldado' + (loans.length === 1 ? '' : 's') + ')';
  return vigentes.map(l => l.loanId + ' ' + l.estado + ' ' + fmtMoney_(l.saldo)).join(' · ');
}

/**
 * V-32 — Historial de repago de un prestatario, identificado por DNI (clave estable
 * que sobrevive al archivado en "Saldados"). Combina tres hojas:
 *   • "Prestatarios": préstamos del cliente (PAGADO = saldado; VENCIDO = mora vigente).
 *   • "Saldados":     préstamos ya archivados (todos saldados), enlazados por DNI.
 *   • "Pagos":        fecha del ÚLTIMO pago por préstamo → decide on-time vs. atrasado.
 * Detección de ATRASO graduada por MAGNITUD: para cada préstamo saldado se calcula cuántos
 * días se pagó tarde (daysLate_ entre su vencimiento y el último pago). `everDefaulted` = tiene
 * un préstamo VENCIDO sin pagar hoy (fuerza el límite inicial mientras dure).
 * ESCALERA GRADUADA (recuperable): se recorren los préstamos saldados en orden cronológico (por
 * fecha de saldado) manteniendo una penalización `penalty` autorreparable —
 *   • a tiempo             → suma on-time (y recuerda su Capital) y SANA una baja previa (penalty−1),
 *   • ≤ MINOR días tarde   → CONGELA el nivel: no suma ni resta,
 *   • MINOR+1..SEVERE tarde → BAJA un nivel (penalty+1; recuperable con repagos a tiempo),
 *   • > SEVERE días tarde  → REINICIA la escalera (penalty, on-time y Capital vuelven a 0).
 * MINOR/SEVERE salen de "Configuración" (por defecto 3 y 15). El momento de saldado de cada
 * préstamo es su último pago en "Pagos" (doMoveCleared_ conserva "Pagos" al archivar); si no hay
 * pagos registrados (datos migrados) se usa "Fecha de Saldado" de "Saldados", y en última instancia
 * el vencimiento, SOLO para ordenar. Devuelve
 *   { settledCount, onTimeCount, lateCount, everDefaulted, onTimeMaxPrincipal, demotionSteps, levelReset }.
 * Solo lectura: NO escribe ni envía correos.
 */
function repaymentHistory_(dni) {
  const dniN = normDni_(dni);
  if (!dniN) return { settledCount: 0, onTimeCount: 0, lateCount: 0, everDefaulted: false, onTimeMaxPrincipal: 0, demotionSteps: 0, levelReset: false };
  const cli = clienteByDni_(dniN);
  return computeRepaymentHistory_(repaymentContext_(getSS_()), cli ? cli.id : '', dniN);
}

/**
 * Lee UNA sola vez las hojas que alimentan el historial (Pagos, Prestatarios, Saldados) y los
 * umbrales de la escalera (Configuración), agrupando préstamos por «ID Cliente» y por DNI. Permite
 * calcular el historial de MUCHOS clientes sin releer las hojas por cada uno: "Niveles de Clientes"
 * lo llama una vez y reutiliza el contexto para toda la cartera (antes releía 3 hojas × cliente).
 * Solo lectura.
 */
function repaymentContext_(ss) {
  ss = ss || getSS_();
  // Pagos → último pago (máx. Fecha de Pago) por ID Préstamo.
  const lastPayByLoan = {};
  const pg = ss.getSheetByName(CFG.SHEETS.PAYMENTS);
  if (pg && pg.getLastRow() >= 2) {
    const PH = headerIndex_(pg);
    const lC = colByAny_(PH, ['ID Préstamo', 'ID Prestamo']) || PP.LOAN_ID;
    const dC = colByAny_(PH, ['Fecha de Pago', 'Fecha']) || PP.DATE;
    pg.getRange(2, 1, pg.getLastRow() - 1, Math.max(lC, dC)).getValues().forEach(r => {
      const id = String(r[lC - 1] || '').trim(); if (!id) return;
      const d = r[dC - 1], t = (d instanceof Date) ? d.getTime() : Date.parse(d);
      if (!isFinite(t)) return;
      if (!(id in lastPayByLoan) || t > lastPayByLoan[id]) lastPayByLoan[id] = t;
    });
  }
  // Prestatarios → préstamos por «ID Cliente» (cualquier estado). overdue = mora vigente.
  const borrowersByClient = {};
  const bs = ss.getSheetByName(CFG.SHEETS.BORROWERS);
  if (bs && bs.getLastRow() >= 2) {
    const H = headerIndex_(bs);
    const idC = colByAny_(H, ['ID Préstamo', 'ID Prestamo']) || PB.LOAN_ID;
    const cliC = colByAny_(H, ['ID Cliente']) || PB.CLIENT_ID;
    const dueC = colByAny_(H, ['Fecha de Vencimiento', 'Vencimiento']) || PB.DUE;
    const stC = colByAny_(H, ['Estado']) || PB.STATE;
    const capC = colByAny_(H, ['Capital']) || PB.PRINCIPAL;
    bs.getRange(2, 1, bs.getLastRow() - 1, Math.max(idC, cliC, dueC, stC, capC)).getValues().forEach(r => {
      const clientId = String(r[cliC - 1] || '').trim(); if (!clientId) return;
      const st = String(r[stC - 1] || '').trim().toUpperCase();
      (borrowersByClient[clientId] = borrowersByClient[clientId] || []).push(
        { loanId: r[idC - 1], due: r[dueC - 1], paid: st === ST.PAID, overdue: st === ST.OVERDUE, principal: r[capC - 1] });
    });
  }
  // Saldados → préstamos archivados por DNI normalizado. "Fecha de Saldado" = respaldo de fecha.
  const saldadosByDni = {};
  const cs = ss.getSheetByName(CFG.SHEETS.CLEARED);
  if (cs && cs.getLastRow() >= 2) {
    const H = headerIndex_(cs);
    const idC = colByAny_(H, ['ID Préstamo', 'ID Prestamo']) || 1;
    const dniC = colByAny_(H, ['DNI']) || 3;
    const capC = colByAny_(H, ['Capital']) || 6;
    const dueC = colByAny_(H, ['Fecha de Vencimiento', 'Vencimiento']) || 12;
    const setC = colByAny_(H, ['Fecha de Saldado']) || 13;
    cs.getRange(2, 1, cs.getLastRow() - 1, Math.max(idC, dniC, capC, dueC, setC)).getValues().forEach(r => {
      const dn = normDni_(r[dniC - 1]); if (!dn) return;
      (saldadosByDni[dn] = saldadosByDni[dn] || []).push(
        { loanId: r[idC - 1], due: r[dueC - 1], principal: r[capC - 1], fallbackSettle: r[setC - 1] });
    });
  }
  // Umbrales de la escalera graduada (Configuración; por defecto 3 y 15). SEVERE nunca < MINOR.
  const MINOR = settingDays_('Atraso que congela el nivel (días)', 3);
  let SEVERE = settingDays_('Atraso que reinicia el nivel (días)', 15);
  if (SEVERE < MINOR) SEVERE = MINOR;
  return { lastPayByLoan: lastPayByLoan, borrowersByClient: borrowersByClient, saldadosByDni: saldadosByDni, MINOR: MINOR, SEVERE: SEVERE };
}

/**
 * Computa el historial de repago de UN cliente a partir de un contexto ya leído (repaymentContext_),
 * sin tocar hojas. Misma lógica que antes: escalera GRADUADA con penalización autorreparable.
 * Devuelve { settledCount, onTimeCount, lateCount, everDefaulted, onTimeMaxPrincipal, demotionSteps, levelReset }.
 */
function computeRepaymentHistory_(ctx, clientId, dniN) {
  const res = { settledCount: 0, onTimeCount: 0, lateCount: 0, everDefaulted: false, onTimeMaxPrincipal: 0, demotionSteps: 0, levelReset: false };
  const lastPayByLoan = ctx.lastPayByLoan, MINOR = ctx.MINOR, SEVERE = ctx.SEVERE;
  const borrowerLoans = (clientId && ctx.borrowersByClient[clientId]) || [];
  const saldadoLoans = (dniN && ctx.saldadosByDni[dniN]) || [];

  // Acumula los préstamos del cliente (deduplicados por ID: un préstamo puede figurar en ambas
  // hojas a mitad de un archivado) para evaluarlos en dos pasadas.
  const loans = [], seen = {};
  const addLoan_ = (loanId, dueDate, settled, fallbackSettle, principal) => {
    const id = String(loanId || '').trim();
    if (!id || seen[id]) return; seen[id] = true;
    loans.push({ id: id, due: dueDate, settled: !!settled, fallbackSettle: fallbackSettle || null, principal: Number(principal) || 0 });
  };
  borrowerLoans.forEach(L => { if (L.overdue) res.everDefaulted = true; addLoan_(L.loanId, L.due, L.paid, null, L.principal); });
  saldadoLoans.forEach(L => addLoan_(L.loanId, L.due, true, L.fallbackSettle, L.principal));

  const dueAsDate_ = d => (d instanceof Date) ? d : (d ? new Date(d) : null);
  // Días completos de atraso del préstamo (0 si a tiempo o sin pago registrado): entre su
  // vencimiento y el último pago. daysLate_ redondea por día calendario, igual que la mora.
  const daysLateOf_ = (loanId, dueDate) => {
    const pay = lastPayByLoan[String(loanId).trim()];
    const due = dueAsDate_(dueDate);
    if (pay == null || !due || !isFinite(due.getTime())) return 0;
    return daysLate_(due, new Date(pay));
  };
  const toTime_ = v => { const t = (v instanceof Date) ? v.getTime() : Date.parse(v); return isFinite(t) ? t : null; };
  // Momento de saldado (para ordenar cronológicamente): último pago; si falta, "Fecha de
  // Saldado"; en última instancia el vencimiento (solo para ordenar datos migrados sin pagos).
  const settleTimeOf_ = L => {
    const t = (lastPayByLoan[L.id] != null) ? lastPayByLoan[L.id] : toTime_(L.fallbackSettle);
    return (t != null) ? t : (toTime_(L.due) || 0);
  };

  // Pasada 1 — magnitud del atraso de cada préstamo (0 = a tiempo), conteo total de atrasos y
  // momento de saldado para ordenar.
  loans.forEach(L => {
    L.daysLate = daysLateOf_(L.id, L.due);
    L.late = L.daysLate > 0;
    if (L.late) res.lateCount++;
    L.settleTime = settleTimeOf_(L);
  });

  // Pasada 2 — escalera GRADUADA: recorre los saldados en orden cronológico manteniendo una
  // penalización autorreparable. Leve (≤MINOR) congela; moderado (≤SEVERE) baja un nivel y lo
  // SANA un repago a tiempo posterior; grave (>SEVERE) reinicia. Mora vigente → Inicial lo
  // resuelve graduationLevelFor_ con `everDefaulted`.
  let penalty = 0, lastWasSevere = false;
  loans.filter(L => L.settled)
    .sort((a, b) => a.settleTime - b.settleTime)
    .forEach(L => {
      res.settledCount++;
      if (L.daysLate > SEVERE) {                 // grave → reinicia la escalera
        penalty = 0; res.onTimeCount = 0; res.onTimeMaxPrincipal = 0; lastWasSevere = true;
      } else if (L.daysLate > MINOR) {           // moderado → baja un nivel (recuperable)
        penalty++; lastWasSevere = false;
      } else if (L.daysLate > 0) {               // leve → congela (ni suma ni resta)
        lastWasSevere = false;                   // conserva nivel, pero el tardío no promueve
      } else {                                   // a tiempo → suma y sana una baja previa
        res.onTimeCount++;
        res.onTimeMaxPrincipal = Math.max(res.onTimeMaxPrincipal, Number(L.principal) || 0);
        if (penalty > 0) penalty--;
        lastWasSevere = false;
      }
    });
  res.demotionSteps = penalty;
  // El último préstamo saldado fue un atraso grave que reinició la escalera y aún no se reconstruyó:
  // sirve para explicar en el formulario por qué el límite volvió al inicial.
  res.levelReset = lastWasSevere;

  return res;
}

/**
 * V-32 — Nivel y techo de monto por HISTORIAL de repago (escalera de graduación), a partir
 * de un historial ya calculado (repaymentHistory_). La escalera sube del "Límite inicial"
 * al "Límite máximo por historial" en pasos de "Incremento de graduación" (todo configurable
 * en "Configuración"; por defecto 150k → 500k de a 50k ⇒ niveles 0..7). El límite del nivel
 * n es: Límite inicial + Incremento·n.
 * Promoción (regla HÍBRIDA — cantidad Y monto): para alcanzar el nivel n hace falta
 *   • CANTIDAD: ≥ n préstamos saldados a tiempo (un repago a tiempo por escalón), Y
 *   • MONTO: haber DEVUELTO A TIEMPO un préstamo cuyo Capital sea ≥ el límite del nivel
 *     ANTERIOR (= Límite inicial + Incremento·(n-1)), probando ese tamaño antes de habilitar más.
 * El nivel final es el MENOR de ambos topes (y del tope máximo). Devolver muchos préstamos
 * chicos NO promueve (p. ej. 5×$100.000 → sigue Inicial); un único préstamo grande tampoco
 * saltea escalones (la cantidad lo frena). Atrasos (escalera GRADUADA, ver repaymentHistory_):
 * cada atraso moderado (4–15 días) resta un escalón (`demotionSteps`, recuperable con repagos a
 * tiempo); uno leve (≤3 días) congela; uno grave (>15 días) reinicia on-time/Capital. Una mora
 * VIGENTE (préstamo VENCIDO sin pagar) fuerza el límite inicial.
 */
function graduationLevelFor_(h) {
  let floor = settingMoney_('Límite inicial (préstamo nuevo)', 150000);
  let step  = settingMoney_('Incremento de graduación', 50000);
  let cap   = settingMoney_('Límite máximo por historial (graduación)', 500000);
  if (!(step > 0)) step = 50000;                         // config inválida → paso por defecto
  if (cap < floor) cap = floor;                          // tope nunca por debajo del inicial
  const maxN = Math.max(0, Math.floor((cap - floor) / step));
  // Empaqueta el nivel n con todo lo que el formulario necesita para explicarlo (nivel/techo,
  // escalón, tope y si ya está en el máximo). atMax: true cuando no hay más escalones por subir.
  const pack = n => ({
    level: n === 0 ? 'Inicial' : 'Nivel ' + n, max: floor + step * n,
    n: n, maxN: maxN, step: step, floor: floor, cap: cap, atMax: maxN > 0 ? n >= maxN : true,
  });
  if (h.everDefaulted) return pack(0);
  const proven = Number(h.onTimeMaxPrincipal) || 0;
  const byCount = Math.max(0, Number(h.onTimeCount) || 0);   // un repago a tiempo por escalón
  const bySize  = proven >= floor ? Math.floor((proven - floor) / step) + 1 : 0; // tamaño probado
  const demote  = Math.max(0, Number(h.demotionSteps) || 0); // atrasos moderados: −1 escalón c/u
  const n = Math.max(0, Math.min(maxN, byCount, bySize) - demote);
  return pack(n);
}
function graduationMax_(dni) {
  return graduationLevelFor_(repaymentHistory_(dni)).max;
}

/**
 * Hoja "Niveles de Clientes" — panel de SOLO LECTURA con la escalera de graduación
 * (V-32) de cada cliente: nivel actual, límite de monto por historial, y cuántos
 * préstamos saldó a tiempo vs. atrasados. Reutiliza repaymentHistory_ (única fuente
 * de verdad); NO escribe en otras hojas ni envía correos. Se reconstruye por completo
 * en cada ejecución (idempotente). Se invoca desde el menú "Gestor de Préstamos".
 * NOTA: repaymentHistory_ relee Pagos/Prestatarios/Saldados por cada cliente; con
 * carteras grandes puede tardar — aceptable para los volúmenes esperados (≤ MAX_ROWS).
 */
function buildClientLevels(opts) {
  const silent = !!(opts && opts.silent);
  const ss = getSS_();
  const sh = getOrCreate_(ss, CFG.SHEETS.LEVELS); sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.clearConditionalFormatRules(); // sh.clear() no borra reglas de formato

  const HEADERS = ['ID Cliente', 'Nombre', 'DNI', 'Nivel', 'Límite de monto',
    'Préstamos a tiempo', 'Préstamos atrasados', 'Préstamos saldados', 'Estado',
    'Mayor préstamo saldado a tiempo'];
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#674ea7').setFontColor('#fff');
  sh.setFrozenRows(1);
  sh.getRange(1, HEADERS.length).setNote('Mayor Capital que el cliente devolvió A TIEMPO. V-32: para subir de nivel hay que haber devuelto a tiempo un préstamo ≥ el límite del nivel anterior (no basta con muchos préstamos chicos).');
  sh.getRange(1, 9).setNote('Al día = sin atrasos que bajen el nivel. Nivel reducido por atraso = bajó uno o más escalones por atraso(s) de 4–15 días (se recupera devolviendo a tiempo). Mora vigente = tiene un préstamo VENCIDO sin pagar → límite inicial hasta regularizar.');

  const widths = [110, 200, 110, 90, 130, 150, 160, 150, 120, 200];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  // Un cálculo de historial por cliente; nivel y límite se derivan con graduationLevelFor_
  // (única fuente de verdad, idéntica a la que usa la aprobación V-32 y el formulario web).
  // Orden: mayor nivel primero; la mora vigente baja al final.
  // Rendimiento: se leen Pagos/Prestatarios/Saldados UNA sola vez (repaymentContext_) y se
  // computa cada cliente en memoria (antes se releían las 3 hojas por cada cliente).
  const ctx = repaymentContext_(ss);
  const rows = clientesRows_().map(c => {
    const h = computeRepaymentHistory_(ctx, c.id, c.dniNorm);
    const g = graduationLevelFor_(h);
    return { c: c, h: h, level: g.level, max: g.max,
      estado: h.everDefaulted ? 'Mora vigente' : ((Number(h.demotionSteps) || 0) > 0 ? 'Nivel reducido por atraso' : 'Al día'),
      sortKey: h.everDefaulted ? -1 : h.onTimeCount };
  }).sort((a, b) => b.sortKey - a.sortKey || normName_(a.c.name).localeCompare(normName_(b.c.name)));

  if (!rows.length) {
    sh.getRange(2, 1).setValue('No hay clientes cargados en "' + CFG.SHEETS.CLIENTS + '".').setFontColor('#666');
    sh.getRange(1, HEADERS.length + 2).setValue('Última actualización: ' + fmtDateTime_(new Date())).setFontColor('#999');
    return;
  }

  const n = rows.length;
  sh.getRange(2, 1, n, HEADERS.length).setValues(rows.map(r => [
    r.c.id, r.c.name, r.c.dni, r.level, r.max,
    r.h.onTimeCount, r.h.lateCount, r.h.settledCount, r.estado,
    r.h.onTimeMaxPrincipal || 0,
  ]));
  sh.getRange(2, 5, n, 1).setNumberFormat(CFG.CURRENCY_FMT);
  sh.getRange(2, HEADERS.length, n, 1).setNumberFormat(CFG.CURRENCY_FMT);

  // Color por nivel (col D) y por estado de mora (col I).
  const lvl = sh.getRange(2, 4, n, 1), est = sh.getRange(2, 9, n, 1);
  sh.setConditionalFormatRules([
    ccContains_(lvl, 'Nivel', '#b6d7a8'),  // verde — cualquier nivel graduado (Nivel 1..7)
    cc_(lvl, 'Inicial', '#efefef'),  // gris
    cc_(est, 'Mora vigente', '#ea9999'), // rojo
    cc_(est, 'Nivel reducido por atraso', '#fce5cd'), // naranja — bajó de nivel, recuperable
    cc_(est, 'Al día', '#d9ead3'),       // verde claro
  ]);

  sh.getRange(1, HEADERS.length + 2).setValue('Última actualización: ' + fmtDateTime_(new Date())).setFontColor('#999');

  // Desde el menú: saltar a la hoja y avisar. Desde onOpen (silent): reconstruir
  // sin molestar (sin cambiar la hoja activa ni mostrar toast).
  if (!silent) {
    ss.setActiveSheet(sh);
    SpreadsheetApp.getActive().toast('Niveles actualizados para ' + n + ' cliente(s).', 'Gestor de Préstamos', 5);
  }
}

/**
 * V-09 + V-10 + V-12 + V-33 — valida un desembolso propuesto para un cliente.
 * Con `override = true` se omiten los topes de cantidad de préstamos y de capital
 * (para el botón "Anular límites" de Nuevos Prestatarios). El bloqueo de cliente
 * (V-33) es ABSOLUTO y se chequea SIEMPRE, aun con override. `ident` (opcional):
 * { email, cuil, phone } para ampliar la coincidencia del bloqueo más allá del DNI.
 * NOTA: V-38 (referencias-cliente) y V-39 (límite por dispositivo/ubicación) corren en
 * approveApplicantV2_ (Reactivar.gs), que tiene la fila de la solicitud (referencias,
 * dirección) y las señales de "Dispositivos"; esta función también se invoca desde
 * contextos solo-monto que no disponen de esos datos.
 */
function validateApprovalV2_(clientId, amount, override, dni, ident) {
  // V-33 — cliente bloqueado: primero y fuera del override (no se anula).
  const blk = findClienteBloqueado_(Object.assign({ clientId: clientId, dni: dni }, ident || {}));
  if (blk) return { ok: false, code: 'V-33',
    msg: 'V-33 — Cliente bloqueado (' + (blk.id || blk.dniNorm) + '). No se anula con «Anular límites».' +
      (blk.bloqueoMotivo ? ' Motivo: ' + blk.bloqueoMotivo : '') };
  const amt = Number(amount) || 0;
  const fs = fundStats_(), avail = fs.available; // avail (acotado ≥ 0) para los topes; fs.net para mostrar el sobregiro
  if (!override) {
    // Congelamiento previo: un cliente que congeló un préstamo tiene un tope muy bajo para futuros
    // préstamos (decisión de negocio). Se anula sólo con «Anular límites».
    if (clientFreezeCount_(clientId) > 0) {
      const topeFz = settingMoney_('Tope de préstamo tras congelamiento', 20000);
      if (amt > topeFz) return { ok: false, code: 'V-CONGELADO', msg: 'El cliente tiene un congelamiento en su historial; el monto (' + fmtMoney_(amt) + ') supera el tope para estos casos (' + fmtMoney_(topeFz) + '). Reducí el monto o usá «Anular límites».' };
    }
    // Tope de 2 préstamos por prestatario.
    if (clientLoanCount_(clientId) >= MAX_LOANS_PER_CLIENT)
      return { ok: false, code: 'V-25', msg: 'El prestatario ya tiene ' + MAX_LOANS_PER_CLIENT + ' préstamos (máximo permitido).' };
    // El nuevo préstamo no puede exceder el capital disponible (= "Efectivo disponible
    // para prestar" del Panel; el capital ya prestado no se descuenta dos veces).
    if (amt > avail)
      return { ok: false, code: 'V-09', msg: 'El préstamo (' + fmtMoney_(amt) + ') supera el capital disponible para prestar (' + fmtMoney_(fs.net) + (fs.net < 0 ? ' — sobregiro' : '') + ').' };
    // V-32 — escalera de graduación: el monto ≤ límite por historial de repago del
    // prestatario. Sin historial, o con mora vigente (préstamo VENCIDO sin pagar), o tras un
    // atraso grave → límite inicial; un atraso moderado baja un nivel (recuperable saldando a
    // tiempo). Clave por DNI (sobrevive a "Saldados").
    const gmax = graduationMax_(dni);
    if (gmax > 0 && amt > gmax) {
      const gstep = settingMoney_('Incremento de graduación', 50000);
      return { ok: false, code: 'V-32', msg: 'El monto (' + fmtMoney_(amt) + ') supera el límite por historial del prestatario (' + fmtMoney_(gmax) + '). Para subir al próximo tramo (+' + fmtMoney_(gstep) + ') debe DEVOLVER A TIEMPO un préstamo de al menos ' + fmtMoney_(gmax) + ' Y sumar un repago a tiempo más (no basta con muchos préstamos chicos ni con uno solo grande); los atrasos de 4–15 días bajan un nivel y los de más de 15 días (o un préstamo VENCIDO sin pagar) reinician la escalera. O usá «Anular límites».' };
    }
    // Tope de concentración por prestatario: % configurable del FONDO TOTAL
    // (Configuración ▸ "Tope de concentración…"). Base estable = fondo total (no el
    // efectivo disponible, que se agota al colocar y bloquearía todo préstamo). 0 = sin tope.
    const rate = concentrationRate_();
    if (rate > 0) {
      const base = fs.total > 0 ? fs.total : avail; // sin fondo configurado → cae a disponible
      const cap = round2_(base * rate);
      const exposure = clientExposure_(clientId, true) + amt; // incluye contactos compartidos (V-12)
      if (exposure > cap) return { ok: false, code: 'V-10', msg: 'Este cliente superaría el tope de concentración del ' + round2_(rate * 100) + '% del fondo total (' + fmtMoney_(cap) + ').' };
    }
  }
  return { ok: true, msg: '' };
}

/** Cantidad de congelamientos firmados del cliente (columna "Congelamientos" de "Clientes"); 0 si no hay. */
function clientFreezeCount_(clientId) {
  clientId = String(clientId || '').trim(); if (!clientId) return 0;
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS); if (!sh || sh.getLastRow() < 2) return 0;
  const m = headerMap_(sh), idC = m['ID Cliente'] || 1, fcC = m['Congelamientos'];
  if (!fcC) return 0;
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(idC, fcC)).getValues();
  for (let i = 0; i < data.length; i++) if (String(data[i][idC - 1]).trim() === clientId) return Number(data[i][fcC - 1]) || 0;
  return 0;
}

/** V-20 — verifica que un ID Cliente exista en "Clientes". */
function clientExists_(clientId) {
  return clientesRows_().some(o => o.id === String(clientId || '').trim());
}
/** V-24 — verifica que el correo del cliente esté marcado como válido antes de enviar. */
function clientEmailIsValid_(clientId) {
  const sh = getSS_().getSheetByName(CFG.SHEETS.CLIENTS), col = ccol_('Correo válido', 9);
  const c = clientesRows_().filter(o => o.id === String(clientId || '').trim())[0];
  if (!c) return false;
  if (col) { const flag = String(sh.getRange(c.row, col).getValue()).trim().toUpperCase(); return flag === 'SÍ' || flag === 'SI'; }
  return vEmail_(c.email).ok;
}

/* ================= SETUP / VALIDACIONES DE DATOS ================= */

/** Punto de entrada manual: instala validaciones y crea la hoja "Validaciones". */
function configurarValidaciones() {
  return guard_('configurarValidaciones', function () {
    const ss = getSS_();
    ensureClientesSchema_(ss);
    ensureClienteBloqueoColumns_(ss);
    ensureFraudeColumns_(ss);   // V-41 — marcado de fraude (casilla + columna de alerta)
    setupFeriados_(ss);         // V-42 — hoja «Feriados» (se siembra con 2026 si está vacía)
    applySheetValidations_(ss);
    buildValidacionesSheet_(ss);
    SpreadsheetApp.flush();
    try { SpreadsheetApp.getActive().toast('Validaciones instaladas y hoja "Validaciones" creada.', 'Listo', 5); } catch (e) { }
    return 'OK';
  });
}

/** Garantiza el esquema extendido de "Clientes" (encabezados) SIN borrar datos. */
function ensureClientesSchema_(ss) {
  ss = ss || getSS_();
  const sh = getOrCreate_(ss, CFG.SHEETS.CLIENTS);
  const head = sh.getRange(1, 1, 1, CLIENTES_HEADERS_V2.length).getValues()[0].map(h => String(h).trim());
  if (head.join('|') !== CLIENTES_HEADERS_V2.join('|')) {
    sh.getRange(1, 1, 1, CLIENTES_HEADERS_V2.length).setValues([CLIENTES_HEADERS_V2])
      .setFontWeight('bold').setBackground('#0b5394').setFontColor('#fff').setWrap(true);
    [90, 200, 230, 110, 140, 110, 220, 140, 100, 110, 260, 130, 240].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  sh.setFrozenRows(1);
  invalidateClientesHdrCache_();
  invalidateClientesRows_();
  return sh;
}

/**
 * V-33 — agrega (una sola vez) las columnas "Bloqueado" y "Motivo de bloqueo" AL FINAL
 * de "Clientes", por nombre de encabezado. NO se agregan a CLIENTES_HEADERS_V2: hojas
 * vivas pueden tener columnas extra al final (p. ej. "Forma de Pago" de Aplicar
 * novedades) y ensureClientesSchema_ reescribiría esos encabezados sobre los datos.
 */
function ensureClienteBloqueoColumns_(ss) {
  ss = ss || getSS_();
  const cl = ss.getSheetByName(CFG.SHEETS.CLIENTS);
  if (!cl) return;
  clientesHeaderCol_(cl, 'Bloqueado', true);
  clientesHeaderCol_(cl, 'Motivo de bloqueo', true);
  clientesHeaderCol_(cl, 'Recordatorios desactivados', true);   // interruptor por cliente (casilla)
  invalidateClientesHdrCache_();
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
}

/**
 * V-41 — INSTALADOR del marcado de fraude. Idempotente; resuelve columnas por nombre y NO
 * toca datos existentes. Agrupa en UN solo lugar todo lo que la función necesita:
 *   • «Clientes»: casilla «Fraude» (+ nota) y «Motivo de fraude» (texto libre).
 *   • «Nuevos Prestatarios»: columna informativa «Alerta de fraude» (ancho/ajuste/nota) donde
 *     el envío del formulario y la aprobación informan los clientes marcados conectados.
 * Lo llaman configurarValidaciones y reactivarFuncionalidad, y el menú (instalarMarcadoFraude).
 * Devuelve un resumen de lo instalado.
 */
function ensureFraudeColumns_(ss) {
  ss = ss || getSS_();
  const N = CFG.MAX_ROWS, done = [];
  // Clientes: casilla «Fraude» + «Motivo de fraude».
  const cl = ss.getSheetByName(CFG.SHEETS.CLIENTS);
  if (cl) {
    const cFraude = clientesHeaderCol_(cl, 'Fraude', true);
    if (cFraude) {
      cl.getRange(2, cFraude, N, 1).insertCheckboxes();
      cl.getRange(1, cFraude).setNote('Tildá para marcar al cliente como fraudulento. Al enviarse una nueva solicitud, todo solicitante conectado (domicilio, teléfono, correo/DNI o referencias) se informa al prestamista como advertencia (V-41). No bloquea.');
      done.push('Clientes: «Fraude» + «Motivo de fraude»');
    }
    clientesHeaderCol_(cl, 'Motivo de fraude', true); // texto libre, sin validación
    invalidateClientesHdrCache_();
    invalidateClientesRows_();
    if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
  }
  // Nuevos Prestatarios: columna informativa «Alerta de fraude».
  const nb = ss.getSheetByName(CFG.SHEETS.NEW);
  if (nb) {
    const cFr = clientesHeaderCol_(nb, 'Alerta de fraude', true);
    if (cFr > 0) {
      nb.setColumnWidth(cFr, 280);
      nb.getRange(2, cFr, N, 1).setWrap(true);
      nb.getRange(1, cFr).setNote('🚩 V-41 — clientes marcados como fraudulentos («Fraude» = SÍ en «Clientes») conectados con el solicitante por domicilio, teléfono, correo/DNI o referencias, con el estado de sus préstamos. Advertencia informativa; no bloquea.');
      done.push('Nuevos Prestatarios: «Alerta de fraude»');
    }
  }
  return done.length ? done.join(' · ') : 'sin cambios (hojas ausentes)';
}

/** Punto de entrada manual (menú/editor): instala el marcado de fraude (V-41). */
function instalarMarcadoFraude() {
  return guard_('instalarMarcadoFraude', function () {
    const res = ensureFraudeColumns_(getSS_());
    SpreadsheetApp.flush();
    try { SpreadsheetApp.getActive().toast('Marcado de fraude (V-41) instalado — ' + res, '🚩 Listo', 6); } catch (e) { }
    return res;
  });
}

/**
 * Punto de entrada manual (menú/editor): instala el control de feriados (V-42) y el recuento «⚠
 * Alertas». Crea/siembra la hoja «Feriados», aplica la migración de columnas de «Nuevos
 * Prestatarios» (badge junto al nombre + «Alerta de feriado») vía setupNew_ y el formato
 * condicional vía reactivateNew_. Idempotente.
 */
function instalarAlertasFeriado() {
  return guard_('instalarAlertasFeriado', function () {
    const ss = getSS_();
    setupFeriados_(ss);
    if (typeof setupNew_ === 'function') setupNew_(ss);          // migración de columnas (badge + feriado)
    if (typeof reactivateNew_ === 'function') reactivateNew_(ss); // formato condicional del badge
    SpreadsheetApp.flush();
    try { SpreadsheetApp.getActive().toast('Alertas de feriado (V-42) + recuento ⚠ instalados.', '📅 Listo', 6); } catch (e) { }
    return 'OK';
  });
}

/**
 * Punto de entrada manual (menú/editor): instala los controles ADVISORIOS nuevos
 * V-43 (velocidad de re-préstamo), V-44 (solicitud duplicada), V-46 (cuenta destino),
 * V-47 (correo desechable/typo) y V-49 (nombre casi igual). Crea la columna «Alertas
 * adicionales» en «Nuevos Prestatarios» y agrega sus ajustes en «Configuración» (sin
 * reconstruir hojas ni pisar valores existentes). Idempotente.
 */
function instalarValidacionesAdicionales() {
  return guard_('instalarValidacionesAdicionales', function () {
    const ss = getSS_();
    const done = [];
    // 1) Columna «Alertas adicionales» en «Nuevos Prestatarios» (V-43/44/46/47/49).
    const nb = ss.getSheetByName(CFG.SHEETS.NEW);
    if (nb) {
      const existed = clientesHeaderCol_(nb, 'Alertas adicionales', false) > 0;
      const cEx = clientesHeaderCol_(nb, 'Alertas adicionales', true); // crea al final sólo si falta
      if (cEx > 0) {
        nb.setColumnWidth(cEx, 260);
        nb.getRange(2, cEx, CFG.MAX_ROWS, 1).setWrap(true);
        nb.getRange(1, cEx).setNote('V-43 velocidad de re-préstamo · V-44 solicitud duplicada · V-46 cuenta destino (CBU/CVU/alias) · V-47 correo desechable/typo · V-49 nombre casi igual. Alertas informativas para el prestamista; no bloquean.');
        if (!existed) done.push('columna «Alertas adicionales» en «Nuevos Prestatarios»');
      }
    } else {
      throw new Error('No existe la hoja «' + CFG.SHEETS.NEW + '». Ejecutá ① Configurar primero.');
    }
    // 2) Ajustes en «Configuración» (los AGREGA si faltan; no pisa valores ya cargados).
    const stsh = ss.getSheetByName(CFG.SHEETS.SETTINGS);
    if (stsh) {
      if (ensureSettingRow_(stsh, 'Umbral de re-préstamo (días)', '7')) done.push('ajuste «Umbral de re-préstamo (días)» = 7');
      if (ensureSettingRow_(stsh, 'Dominios desechables', '')) done.push('ajuste «Dominios desechables» (vacío)');
    }
    SpreadsheetApp.flush();
    const msg = done.length ? ('Instalado: ' + done.join(' · ')) : 'Ya estaba todo instalado (sin cambios).';
    try { SpreadsheetApp.getActive().toast(msg, '🧩 Validaciones V-43/44/46/47/49', 7); } catch (e) { }
    return msg;
  });
}

/** Agrega una fila [clave, valor] a «Configuración» SOLO si la clave no existe aún
 *  (cotejo normalizado con hkey_). Devuelve true si la creó. No pisa valores existentes. */
function ensureSettingRow_(stsh, key, defaultVal) {
  const last = stsh.getLastRow();
  if (last >= 1) {
    const col = stsh.getRange(1, 1, last, 1).getValues();
    for (let i = 0; i < col.length; i++) if (hkey_(col[i][0]) === hkey_(key)) return false; // ya existe
  }
  stsh.appendRow([key, defaultVal]);
  if (typeof invalidateSettingsCache_ === 'function') invalidateSettingsCache_();
  return true;
}

/* ================= V-54 — MARCADO DE ALTO RIESGO (diario) ================= */
// Marca clientes como «Alto riesgo» según su HISTORIAL DE PAGO (y el BCRA cuando está cargado en
// «BCRA (comprimido)»): préstamos vencidos vigentes, en plan, congelados, impago previo o atrasos
// crónicos. ADVISORIO: la casilla suma al recuento «⚠ Alertas» y se informa al prestamista al
// solicitar (V-54); NUNCA bloquea. Lo corre un disparador diario (3am) o el ítem de menú.

/** Evalúa el riesgo de un cliente a partir de datos de la hoja. Devuelve {flag, reasons:[...]}.
 *  PERFORMANCE: usa el ctx de historial ya cargado + prestamosPorCliente_ memoizado; la lectura
 *  del BCRA comprimido es por cliente (sólo si la celda está completa) y tolerante a errores. */
function evaluarAltoRiesgo_(ctx, o, bcraComprimido) {
  const reasons = [];
  // 1) Estado actual de los préstamos (vencido / en plan / congelado).
  const loans = (typeof prestamosPorCliente_ === 'function') ? (prestamosPorCliente_()[o.id] || []) : [];
  const venc = loans.filter(l => l.estado === ST.OVERDUE).length;
  const plan = loans.filter(l => l.estado === ST.PLAN).length;
  const cong = loans.filter(l => l.estado === ST.FROZEN).length;
  if (venc) reasons.push(venc + ' préstamo(s) VENCIDO(s)');
  if (plan) reasons.push('en plan de pago (reestructurado)');
  if (cong) reasons.push('préstamo congelado (mora detenida)');
  // 2) Historial de repago (impago previo / atrasos crónicos).
  let h = null;
  try { h = computeRepaymentHistory_(ctx, o.id, o.dniNorm); } catch (e) { h = null; }
  if (h) {
    if (h.everDefaulted && !venc) reasons.push('historial con impago/mora');
    if (h.settledCount >= 2 && h.lateCount >= 2 && (h.lateCount / h.settledCount) >= 0.5)
      reasons.push('pagador crónicamente atrasado (' + h.lateCount + '/' + h.settledCount + ' tarde)');
  }
  // 3) BCRA (sólo si «BCRA (comprimido)» está completo) — mejor esfuerzo, no bloquea nada.
  const comp = String(bcraComprimido || '').trim();
  if (comp) {
    try {
      const obj = bcraDecompress_(comp);
      const r = bcraResultFromPeriodos_(obj.snapshot, obj.periodos, obj.nombre, obj.cuil);
      const worst = Number(r.peorSituacion) || 0;
      if (worst >= 3) reasons.push('BCRA: situación ' + worst + ' (' + bcraSituLabel_(worst) + ')');
    } catch (e) { /* comprimido ilegible → se ignora (fail-open) */ }
  }
  return { flag: reasons.length > 0, reasons: reasons };
}

/**
 * Recorre «Clientes», marca/actualiza «Alto riesgo» + «Motivo alto riesgo» según evaluarAltoRiesgo_,
 * y envía al prestamista un resumen por correo de los marcados (destacando los NUEVOS). Lecturas y
 * escrituras por LOTE (no por celda). Lo invoca el disparador diario y el instalador.
 */
function marcarAltoRiesgo_() {
  const ss = getSS_();
  const cl = ss.getSheetByName(CFG.SHEETS.CLIENTS);
  if (!cl || cl.getLastRow() < 2) return 'Sin clientes.';
  let H = headerMap_(cl);
  if (!H['Alto riesgo'] || !H['Motivo alto riesgo']) { ensureAltoRiesgoColumns_(ss); H = headerMap_(cl); }
  const cAlto = H['Alto riesgo'], cMot = H['Motivo alto riesgo'], cUpd = H['Alto riesgo (actualizado)'] || 0;
  const cComp = H[CLIENTE_BCRA_COMP_COL] || 0;
  const n = cl.getLastRow() - 1;
  // Estado previo de la casilla (para detectar NUEVOS) + BCRA comprimido (una lectura por lote).
  const prevFlags = cl.getRange(2, cAlto, n, 1).getValues();
  const compVals = cComp ? cl.getRange(2, cComp, n, 1).getValues() : null;
  const ctx = repaymentContext_(ss);
  const byRow = {}; clientesRows_().forEach(o => { byRow[o.row] = o; });
  const outFlag = new Array(n), outMot = new Array(n), outUpd = new Array(n);
  const now = new Date();
  const flaggedNow = [], newlyFlagged = [];
  for (let i = 0; i < n; i++) {
    const wasFlagged = prevFlags[i][0] === true;
    const o = byRow[i + 2];
    if (!o || !o.id) { outFlag[i] = [prevFlags[i][0] === true]; outMot[i] = ['']; outUpd[i] = [cUpd ? now : '']; continue; }
    const ev = evaluarAltoRiesgo_(ctx, o, compVals ? compVals[i][0] : '');
    outFlag[i] = [ev.flag];
    outMot[i] = [ev.flag ? ev.reasons.join(' · ') : ''];
    outUpd[i] = [cUpd ? now : ''];
    if (ev.flag) {
      const rec = { id: o.id, name: o.name, dni: o.dni, reasons: ev.reasons,
        loans: (typeof resumenPrestamos_ === 'function') ? resumenPrestamos_(o.id) : '' };
      flaggedNow.push(rec);
      if (!wasFlagged) newlyFlagged.push(rec);
    }
  }
  cl.getRange(2, cAlto, n, 1).setValues(outFlag);
  cl.getRange(2, cMot, n, 1).setValues(outMot);
  if (cUpd) cl.getRange(2, cUpd, n, 1).setValues(outUpd);
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
  try { enviarResumenAltoRiesgo_(flaggedNow, newlyFlagged); } catch (e) { logError_('marcarAltoRiesgo_:email', e); }
  return flaggedNow.length + ' cliente(s) de alto riesgo (' + newlyFlagged.length + ' nuevo(s)).';
}

/** Correo-resumen al prestamista con los clientes marcados ALTO RIESGO (destaca los nuevos). */
function enviarResumenAltoRiesgo_(flagged, nuevos) {
  const to = String(getSetting_('Correo del Prestamista') || '').trim();
  if (!to || !flagged.length) return;
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const nuevosIds = {}; (nuevos || []).forEach(r => { nuevosIds[r.id] = 1; });
  const rowHtml = r => '<tr>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee">' + (nuevosIds[r.id] ? '🆕 ' : '') + esc_(r.name || r.id) + '</td>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee">' + esc_(r.id) + (r.dni ? ' · DNI ' + esc_(String(r.dni)) : '') + '</td>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee">' + esc_(r.reasons.join(' · ')) + '</td>' +
    '<td style="padding:6px 8px;border-bottom:1px solid #eee">' + esc_(r.loans || '') + '</td></tr>';
  const inner =
    '<h2 style="color:#b45309">🔺 Clientes de ALTO RIESGO — ' + hoy + '</h2>' +
    '<p>' + flagged.length + ' cliente(s) marcados por historial de pago' +
    (nuevos && nuevos.length ? ' · <b>' + nuevos.length + ' nuevo(s)</b>' : '') + '. Señal ADVISORIA (no bloquea).</p>' +
    '<table style="border-collapse:collapse;width:100%;font-size:13px">' +
    '<tr style="background:#fff7ed"><th align="left" style="padding:6px 8px">Cliente</th>' +
    '<th align="left" style="padding:6px 8px">ID / DNI</th><th align="left" style="padding:6px 8px">Motivo</th>' +
    '<th align="left" style="padding:6px 8px">Préstamos</th></tr>' + flagged.map(rowHtml).join('') + '</table>';
  const plain = 'Clientes de alto riesgo (' + hoy + '): ' +
    flagged.map(r => (r.name || r.id) + ' — ' + r.reasons.join('; ')).join(' | ');
  sendBrandedEmail_(to, '🔺 Alto riesgo — ' + flagged.length + ' cliente(s) (' + hoy + ')', plain, inner);
}

/** Disparador diario (3am): marca el alto riesgo y envía el resumen. */
function marcarAltoRiesgoDiario() {
  return guard_('marcarAltoRiesgoDiario', function () { return marcarAltoRiesgo_(); });
}

/** Crea (si faltan) «Alto riesgo» (casilla) + «Motivo alto riesgo» + «Alto riesgo (actualizado)»
 *  en «Clientes». Idempotente. */
function ensureAltoRiesgoColumns_(ss) {
  ss = ss || getSS_();
  const cl = ss.getSheetByName(CFG.SHEETS.CLIENTS);
  if (!cl) return 'sin hoja Clientes';
  const c = clientesHeaderCol_(cl, 'Alto riesgo', true);
  if (c) {
    cl.getRange(2, c, CFG.MAX_ROWS, 1).insertCheckboxes();
    cl.getRange(1, c).setNote('ALTO RIESGO (V-54). Lo gestiona el marcado diario (3am) según historial de pago y BCRA. Al solicitar, el cliente marcado se informa al prestamista y suma al recuento «⚠ Alertas». No bloquea. No editar a mano: el marcado diario lo recalcula.');
  }
  clientesHeaderCol_(cl, 'Motivo alto riesgo', true);
  clientesHeaderCol_(cl, 'Alto riesgo (actualizado)', true);
  if (typeof invalidateClientesHdrCache_ === 'function') invalidateClientesHdrCache_();
  invalidateClientesRows_();
  if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
  return 'OK';
}

/** Punto de entrada manual (menú): instala columnas + disparador diario (3am) + corre una vez. */
function instalarMarcadoAltoRiesgo() {
  return guard_('instalarMarcadoAltoRiesgo', function () {
    const ss = getSS_();
    ensureAltoRiesgoColumns_(ss);
    if (!String(getSetting_('Hora de marcado de alto riesgo') || '').trim()) setSetting_('Hora de marcado de alto riesgo', '3');
    let hora = parseInt(String(getSetting_('Hora de marcado de alto riesgo') || '3'), 10);
    if (!isFinite(hora) || hora < 0 || hora > 23) hora = 3;
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'marcarAltoRiesgoDiario') ScriptApp.deleteTrigger(t); });
    ScriptApp.newTrigger('marcarAltoRiesgoDiario').timeBased().everyDays(1).atHour(hora).create();
    let res = '';
    try { res = marcarAltoRiesgo_(); } catch (e) { logError_('instalarMarcadoAltoRiesgo:run', e); res = '(no se pudo correr ahora: ' + (e && e.message) + ')'; }
    try { getSS_().toast('Marcado de ALTO RIESGO instalado (diario ~' + hora + ':00). ' + res, '🔺 Listo', 8); } catch (e) { }
    return res;
  });
}

/** Instala validaciones de datos (listas / casillas) consistentes con el catálogo. */
function applySheetValidations_(ss) {
  ss = ss || getSS_();
  const N = CFG.MAX_ROWS;

  // Clientes: "Correo válido" (SÍ/NO), "Duplicado" (''/REVISAR/DUPLICADO) y "Bloqueado" (''/SÍ).
  const cl = ss.getSheetByName(CFG.SHEETS.CLIENTS);
  if (cl) {
    const cValid = ccol_('Correo válido', 9), cDup = ccol_('Duplicado', 10), cBloq = ccol_('Bloqueado', 0);
    if (cValid) cl.getRange(2, cValid, N, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['SÍ', 'NO'], true).setAllowInvalid(true).build());
    if (cDup) cl.getRange(2, cDup, N, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['', 'REVISAR', 'DUPLICADO'], true).setAllowInvalid(true).build());
    if (cBloq) cl.getRange(2, cBloq, N, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['', 'SÍ'], true).setAllowInvalid(true)
        .setHelpText('SÍ = cliente bloqueado (no puede solicitar ni recibir préstamos). Vaciar = desbloquear.').build());
    // "Recordatorios desactivados": casilla (TRUE/FALSE). Tildada = no enviar ningún correo
    // automático (avisos de vencimiento/cuota/congelado/atraso, confirmaciones de pago ni
    // bienvenida) a este cliente. Se crea si falta (cubre reactivarFuncionalidad, que no pasa
    // por ensureClienteBloqueoColumns_).
    const cNoRec = clientesHeaderCol_(cl, 'Recordatorios desactivados', true);
    if (cNoRec) {
      cl.getRange(2, cNoRec, N, 1).insertCheckboxes();
      invalidateClientesHdrCache_();
      if (typeof invalidateClientesCache_ === 'function') invalidateClientesCache_();
    }
  }

  // V-13 — Plazo en DÍAS (15/30/60) en "Prestatarios" (col D) y "Nuevos Prestatarios" (col G).
  const plazoDv = SpreadsheetApp.newDataValidation().requireValueInList(['15', '30', '60', '90'], true)
    .setAllowInvalid(false).setHelpText('Elegí un plazo válido: 15, 30 o 60 días.').build();
  const bs = ss.getSheetByName(CFG.SHEETS.BORROWERS);
  if (bs) bs.getRange(2, PB.TERM, N, 1).setDataValidation(plazoDv);
  const nb = ss.getSheetByName(CFG.SHEETS.NEW);
  if (nb) nb.getRange(2, NB.indexOf('Plazo (meses)') + 1, N, 1).setDataValidation(plazoDv); // Plazo (por nombre)
}

/** Crea/actualiza la hoja "Validaciones" con el catálogo V-01…V-24. */
function buildValidacionesSheet_(ss) {
  ss = ss || getSS_();
  const name = 'Validaciones';
  const sh = getOrCreate_(ss, name);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  const H = ['ID', 'Dónde', 'Campo', 'Regla', 'Mensaje al usuario', 'Acción', 'Prioridad'];
  sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#0b5394').setFontColor('#fff').setWrap(true);
  sh.getRange(2, 1, VALIDATION_RULES.length, H.length).setValues(VALIDATION_RULES).setWrap(true).setVerticalAlignment('top');
  [60, 110, 110, 340, 300, 110, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  // Colorea la columna "Acción".
  const acc = sh.getRange(2, 6, VALIDATION_RULES.length, 1);
  acc.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['BLOQUEA', 'ADVIERTE', 'AUTOMÁTICO'], true).setAllowInvalid(true).build());
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('BLOQUEA').setBackground('#f4cccc').setRanges([acc]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ADVIERTE').setBackground('#fff2cc').setRanges([acc]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('AUTOMÁTICO').setBackground('#d9ead3').setRanges([acc]).build(),
  ];
  sh.setConditionalFormatRules(rules);
  return sh;
}

/* ==================== FORMULARIO INTELIGENTE (HTML) ==================== */

function intakeSmartHtml_(offer) {
  // OFERTA PRE-APROBADA (opcional): monto + plazo fijos y firmados. Sin oferta válida → formulario
  // normal, idéntico a siempre. Solo se activa con una firma HMAC válida (ver offerVerify_).
  offer = (offer && offerValidParams_(offer.amount, offer.term)) ? offer : null;
  const O_M = offer ? Number(offer.amount) : 0, O_P = offer ? Number(offer.term) : 0, O_S = offer ? String(offer.sig) : '';
  const O_RATE = offer ? termRateDays_(O_P) : 0;
  const lender = esc_(companyName_());
  const juris = esc_(getSetting_('Jurisdicción') || 'Buenos Aires, Argentina');
  const contractFooter = esc_(getSetting_('Pie del Contrato') || 'Este acuerdo es legalmente vinculante desde la firma de ambas partes.');
  const lateFeePct = Number(lateFeeRate_() * 100) || 5; // % de mora diario (para el popup de confirmación)
  const moraGrace = moraGraceDays_();                   // días de gracia antes de la mora
  const moraCapPct = round2_(moraCapFrac_() * 100);     // tope de mora como % del total a devolver
  const moraClause = esc_(getSetting_('Cláusula de Mora') ||
    ('se aplica un recargo del ' + lateFeePctText_() + ' diario sobre el total a devolver por cada día de atraso posterior a la fecha de vencimiento' + (moraGrace > 0 ? ', tras ' + moraGrace + ' día(s) de gracia' : '') + ', con un tope acumulado del ' + moraCapPct + '% del total a devolver.'));
  return `<!DOCTYPE html><html lang="es"><head><base target="_top"><style>
    :root{
      --brand:#1c4587;--brand-600:#16375f;--brand-050:#eaf1fb;
      --ok:#2e7d32;--ok-050:#e8f5e9;--danger:#c62828;--danger-050:#fdecec;
      --warn-bg:#fff8ec;--warn-bd:#f0b357;--warn-tx:#8a5300;
      --ink:#1f2733;--muted:#6b7686;--line:#e4e9f2;--field:#cfd6e4;
      --card:#fff;--radius:16px;--radius-sm:10px;
      --shadow:0 8px 30px rgba(23,55,95,.10),0 1px 3px rgba(23,55,95,.06);
      --ring:0 0 0 3px rgba(28,69,135,.18);
    }
    *{box-sizing:border-box}
    body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;
      background:linear-gradient(180deg,#e9eef7 0,#eef1f7 240px,#eef1f7 100%);margin:0;padding:24px 16px;color:var(--ink);
      -webkit-font-smoothing:antialiased;line-height:1.5}
    .card{max-width:600px;margin:0 auto;background:var(--card);border-radius:var(--radius);padding:22px;box-shadow:var(--shadow);border-top:4px solid var(--brand)}
    @media(min-width:560px){.card{padding:32px 34px}}
    img{max-width:100%;height:auto}
    h1{font-size:22px;font-weight:700;color:var(--brand);margin:0 0 4px;letter-spacing:-.01em}
    .sub{color:var(--muted);margin:0 0 18px;font-size:14px}
    label{display:block;font-weight:600;margin:14px 0 6px;font-size:13px;color:#39424f}
    .req{color:var(--danger);font-weight:700}
    input:not([type=checkbox]):not([type=radio]):not([type=file]),textarea,select{width:100%;padding:12px 14px;border:1px solid var(--field);
      border-radius:var(--radius-sm);font-size:15px;color:var(--ink);background:#fff;font-family:inherit;transition:border-color .15s,box-shadow .15s;appearance:none;-webkit-appearance:none}
    input::placeholder,textarea::placeholder{color:#aab2c0}
    textarea{min-height:66px;resize:vertical}
    select{background-image:url("data:image/svg+xml;charset=UTF-8,%3csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%236b7686' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3e%3cpath d='M6 9l6 6 6-6'/%3e%3c/svg%3e");background-repeat:no-repeat;background-position:right 12px center;background-size:18px;padding-right:40px}
    input:not([type=checkbox]):not([type=radio]):not([type=file]):focus,textarea:focus,select:focus{outline:none;border-color:var(--brand);box-shadow:var(--ring)}
    input[readonly]{background:#eef1f6;color:#5b6675;cursor:not-allowed}
    input[type=file]{width:100%;padding:9px 12px;border:1px dashed var(--field);border-radius:var(--radius-sm);background:#fff;font-size:13.5px;color:var(--muted)}
    input[type=file]::file-selector-button{margin-right:10px;border:0;background:var(--brand-050);color:var(--brand);font-weight:600;padding:8px 12px;border-radius:8px;cursor:pointer;font-size:13px}
    input[type=file]::file-selector-button:hover{background:#dbe7fa}
    .hint{font-weight:400;color:var(--muted);font-size:12px}
    .row2{display:flex;gap:12px}.row2>div{flex:1;min-width:0}
    @media(max-width:460px){.row2{flex-direction:column;gap:0}}
    #identity,#references,#photos,#loanData{border:1px solid var(--line);border-radius:12px;padding:4px 16px 16px;margin:16px 0;background:#fcfdff}
    .secTitle{font-size:15px;font-weight:700;color:var(--brand);margin:14px 0 2px}
    #calc{margin-top:10px;padding:12px 14px;background:var(--brand-050);border:1px solid #d5e3f7;border-radius:var(--radius-sm);font-size:14px;display:none}
    #calc b{color:var(--brand)}
    button{margin-top:20px;width:100%;background:var(--brand);color:#fff;border:0;border-radius:var(--radius-sm);
      padding:14px;font-size:16px;font-weight:700;cursor:pointer;transition:background .15s,transform .05s,box-shadow .15s;box-shadow:0 2px 10px rgba(28,69,135,.28)}
    button:hover{background:var(--brand-600)}
    button:active{transform:translateY(1px)}
    button:focus-visible{outline:none;box-shadow:var(--ring),0 2px 10px rgba(28,69,135,.28)}
    button:disabled{background:#9db4d6;box-shadow:none;cursor:default}
    .link{background:none;color:var(--brand);text-decoration:underline;font-weight:500;width:auto;padding:0;margin:8px 0 0;font-size:13px;box-shadow:none}
    .link:hover{background:none;color:var(--brand-600)}
    #msg{margin-top:16px;padding:12px 14px;border-radius:var(--radius-sm);display:none;font-size:14px;border-left:4px solid transparent}
    .ok{background:var(--ok-050);color:#1e5e22;border-left-color:var(--ok)}
    .err{background:var(--danger-050);color:#a01c1c;border-left-color:var(--danger)}
    .welcome{margin:8px 0 6px;padding:12px 14px;border-radius:12px;font-size:14px}
    .welcome.ret{background:var(--ok-050);color:#1e5e22;border:1px solid #cfe6d0}
    .welcome.newc{background:var(--brand-050);color:#28517f;border:1px solid #d5e3f7}
    .warnbox{margin:4px 0 8px;padding:11px 13px;background:var(--warn-bg);border:1px solid var(--warn-bd);border-left:4px solid #e8891d;border-radius:10px;font-size:13px;color:var(--warn-tx);line-height:1.45}
    .warnbox b{color:#a85800}
    #loadingView{display:none;text-align:center;padding:34px 12px}
    .pbar-track{width:100%;height:22px;background:#e3e9f4;border-radius:12px;overflow:hidden;margin:14px 0 8px}
    .pbar-fill{height:100%;width:0%;border-radius:12px;transition:width .45s ease;background-color:var(--brand);
      background-image:linear-gradient(45deg,rgba(255,255,255,.30) 25%,transparent 25%,transparent 50%,rgba(255,255,255,.30) 50%,rgba(255,255,255,.30) 75%,transparent 75%,transparent);
      background-size:28px 28px;animation:pbar-stripes 1s linear infinite}
    @keyframes pbar-stripes{from{background-position:0 0}to{background-position:28px 0}}
    @media(prefers-reduced-motion:reduce){.pbar-fill{animation:none}button:active{transform:none}}
    #successView{display:none}
    .check{width:76px;height:76px;line-height:76px;margin:6px auto 12px;border-radius:50%;background:var(--ok);color:#fff;font-size:42px;text-align:center;box-shadow:0 6px 18px rgba(46,125,50,.35)}
    .summary{width:100%;border-collapse:separate;border-spacing:0;margin:18px 0;border:1px solid var(--line);border-radius:12px;overflow:hidden}
    .summary td{padding:10px 13px;border-bottom:1px solid var(--line);font-size:14px}
    .summary tr:last-child td{border-bottom:0}
    .summary td.k{background:#f5f8fd;font-weight:600;width:46%;color:#39424f}
    .note{background:var(--brand-050);border-radius:12px;padding:12px 14px;font-size:13px;color:#28517f;margin-top:6px}
    .terms{margin-top:16px;border:1px solid var(--line);border-radius:12px;background:#fcfdff;overflow:hidden}
    .terms h2{font-size:14px;color:var(--brand);margin:0;padding:11px 14px;border-bottom:1px solid var(--line);background:#f5f8fd;font-weight:700}
    .terms .body{max-height:160px;overflow-y:auto;padding:10px 14px;font-size:12.5px;color:#4a5563;line-height:1.55}
    .terms ul{margin:6px 0 0;padding-left:18px}.terms li{margin:6px 0}
    .terms li.mora{color:#8a5300}.terms li.mora b{color:#b45309}
    .agree{display:flex;align-items:flex-start;gap:10px;margin:10px 0 0;padding:11px 13px;font-weight:400;font-size:13.5px;cursor:pointer;
      border:1px solid var(--line);border-radius:10px;background:#fff;transition:border-color .15s,background .15s}
    .agree:hover{border-color:#c3cfe2;background:#fbfcfe}
    .agree input{width:20px;height:20px;flex:0 0 auto;margin-top:0;accent-color:var(--brand);cursor:pointer}
    .terms .agree{margin:10px 12px}
    .fieldErr{display:none;color:var(--danger);font-weight:500;font-size:12px;margin:5px 0 0}
    .fieldErr.show{display:block}
    input.invalid,select.invalid,textarea.invalid{border-color:var(--danger);background:var(--danger-050)}
    input.invalid:focus,select.invalid:focus,textarea.invalid:focus{box-shadow:0 0 0 3px rgba(198,40,40,.15)}
    .agree.invalid{border-color:var(--danger);background:var(--danger-050);color:#a01c1c}
    /* ===== Asistente por pasos (wizard) ===== */
    .wstep{display:none;animation:stepIn .25s ease}.wstep.active{display:block}
    @keyframes stepIn{from{opacity:0;transform:translateY(5px)}to{opacity:1;transform:none}}
    #stepper{display:flex;gap:6px;margin:4px 0 8px;overflow-x:auto;-webkit-overflow-scrolling:touch;padding-bottom:2px}
    .schip{display:flex;align-items:center;gap:7px;padding:7px 12px;border:1px solid var(--line);border-radius:999px;background:#fff;font-size:12px;font-weight:600;color:var(--muted);cursor:pointer;white-space:nowrap;transition:background .15s,border-color .15s,color .15s}
    .schip .snum{display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;background:#e4e9f2;color:#5b6675;font-size:11px;font-weight:700;flex:0 0 auto}
    .schip:hover{border-color:#c3cfe2}
    .schip.done{color:#1e5e22;border-color:#cfe6d0;background:var(--ok-050)}.schip.done .snum{background:var(--ok);color:#fff}
    .schip.active{color:#fff;background:var(--brand);border-color:var(--brand)}.schip.active .snum{background:#fff;color:var(--brand)}
    @media(max-width:520px){.schip .slbl{display:none}.schip{padding:7px}}
    #progress{height:6px;background:#e4e9f2;border-radius:999px;overflow:hidden;margin:0 0 6px}
    #progressFill{height:100%;width:0;background:var(--brand);border-radius:999px;transition:width .3s ease}
    #stepHint{font-size:12px;color:var(--muted);font-weight:600;margin:2px 0 12px}
    #wnav{display:flex;gap:10px;margin-top:18px}
    #prevBtn{background:#fff;color:var(--brand);border:1px solid var(--field);box-shadow:none;flex:0 0 auto;width:auto;padding:14px 18px;margin-top:0}
    #prevBtn:hover{background:#f5f8fd}
    #nextBtn{margin-top:0}
    @media(prefers-reduced-motion:reduce){.wstep{animation:none}}
    /* ===== Splash: arranque seguro empresarial ===== */
    #splash{position:fixed;inset:0;z-index:9999;display:flex;flex-direction:column;
      align-items:center;justify-content:center;overflow:hidden;
      background:radial-gradient(130% 120% at 50% 40%,#20467f 0,#163a66 44%,#0f2744 80%,#0b1d35 100%);
      transition:opacity .55s cubic-bezier(.4,0,.2,1),transform .55s cubic-bezier(.4,0,.2,1)}
    #splash.hide{opacity:0;transform:scale(1.045);pointer-events:none}
    #splash .sb-field{position:absolute;inset:-28%;z-index:0;opacity:.42;pointer-events:none;
      background-image:radial-gradient(rgba(255,255,255,.13) 1px,transparent 1.4px);
      background-size:36px 36px;transform:translate3d(0,0,0);animation:sbDrift 32s linear infinite}
    #splash .sb-field.sb-near{opacity:.22;background-size:76px 76px;
      background-image:radial-gradient(rgba(232,163,61,.17) 1.4px,transparent 2px);animation:sbDriftNear 44s linear infinite}
    #splash .sb-vignette{position:absolute;inset:0;z-index:1;pointer-events:none;
      background:radial-gradient(72% 62% at 50% 46%,transparent 0,transparent 52%,rgba(8,20,38,.6) 100%)}
    .sb-stage{position:relative;z-index:2;display:flex;flex-direction:column;align-items:center;text-align:center;padding:0 24px}
    .sb-ring{position:relative;width:138px;height:138px;display:flex;align-items:center;justify-content:center;border-radius:50%}
    .sb-ring::before,.sb-ring::after{content:"";position:absolute;inset:0;border-radius:50%}
    .sb-ring::before{border:1px solid rgba(255,255,255,.16)}
    .sb-bloom{position:absolute;z-index:0;width:196px;height:196px;border-radius:50%;pointer-events:none;
      background:radial-gradient(closest-side,rgba(232,163,61,.4),rgba(232,163,61,.12) 55%,transparent 72%);
      opacity:0;transform:scale(.6);animation:sbBloom 1s cubic-bezier(.22,.9,.26,1) 300ms both}
    .sb-ring::after{
      background:conic-gradient(from -90deg,rgba(255,255,255,0) 0deg,rgba(255,255,255,0) 210deg,rgba(255,255,255,.22) 300deg,rgba(255,255,255,.78) 348deg,rgba(255,255,255,.78) 360deg);
      -webkit-mask:radial-gradient(farthest-side,transparent calc(100% - 2px),#000 calc(100% - 2px));
      mask:radial-gradient(farthest-side,transparent calc(100% - 2px),#000 calc(100% - 2px));
      opacity:0;transform:rotate(0deg);will-change:transform,opacity;animation:sbSweep 1150ms cubic-bezier(.3,.7,.2,1) 120ms both}
    .sb-logo{position:relative;z-index:2;display:inline-flex;align-items:center;justify-content:center;
      line-height:0;opacity:0;transform:scale(.92);filter:blur(5px);will-change:transform,opacity,filter;
      animation:sbLogoIn 560ms cubic-bezier(.2,.8,.2,1) 220ms both}
    .sb-logo>*{position:relative;z-index:1}
    .sb-logo img,.sb-logo span{display:block}
    .sb-sheen{position:absolute;top:-45%;left:-60%;width:52%;height:190%;z-index:2;pointer-events:none;
      border-radius:14px;opacity:0;transform:translateX(0) rotate(18deg);
      background:linear-gradient(90deg,rgba(255,255,255,0) 0,rgba(255,255,255,.12) 38%,rgba(255,255,255,.62) 50%,rgba(255,255,255,.12) 62%,rgba(255,255,255,0) 100%);
      mix-blend-mode:screen;animation:sbSheen 1s cubic-bezier(.42,0,.2,1) 980ms both}
    .sb-brk{position:absolute;width:24px;height:24px;border:1.6px solid rgba(255,255,255,.7);opacity:0;will-change:transform,opacity}
    .sb-brk.tl{top:-15px;left:-15px;border-right:0;border-bottom:0;transform:translate(-16px,-16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1180ms both}
    .sb-brk.tr{top:-15px;right:-15px;border-left:0;border-bottom:0;transform:translate(16px,-16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1240ms both}
    .sb-brk.bl{bottom:-15px;left:-15px;border-right:0;border-top:0;transform:translate(-16px,16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1300ms both}
    .sb-brk.br{bottom:-15px;right:-15px;border-left:0;border-top:0;transform:translate(16px,16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1360ms both}
    .sb-wordmark{margin-top:20px;opacity:0;transform:translateY(12px);animation:sbRise 560ms cubic-bezier(.2,.8,.2,1) 900ms both}
    .sb-wordmark span{color:#fff !important}
    .sb-wordmark span+span{color:#e8a33d !important}
    .sb-tag{margin-top:8px;font-size:13px;letter-spacing:.02em;color:rgba(234,241,251,.74);
      opacity:0;transform:translateY(10px);animation:sbRise 560ms cubic-bezier(.2,.8,.2,1) 1020ms both}
    .sb-track{margin-top:26px;width:216px;max-width:62vw;height:3px;border-radius:3px;
      background:rgba(255,255,255,.14);overflow:hidden;opacity:0;animation:sbFadeIn 420ms ease 1120ms both}
    .sb-fill{height:100%;width:100%;border-radius:3px;background:linear-gradient(90deg,#3f6fb0,#e8a33d);
      transform:scaleX(0);transform-origin:left center;will-change:transform}
    .sb-status{margin-top:13px;height:17px;display:flex;align-items:center;gap:8px;
      font-size:12.5px;font-weight:600;letter-spacing:.01em;color:rgba(234,241,251,.86);
      opacity:0;animation:sbFadeIn 420ms ease 1180ms both}
    .sb-glyph{position:relative;width:14px;height:14px;flex:0 0 14px}
    .sb-glyph svg{display:block;width:14px;height:14px}
    .sb-ico{opacity:0;transform:scale(.6);transition:opacity .22s ease,transform .22s cubic-bezier(.2,.9,.3,1);position:absolute;inset:0}
    .sb-ico.on{opacity:1;transform:scale(1)}
    .sb-ico path,.sb-ico rect{stroke:rgba(234,241,251,.9);stroke-width:1.7;fill:none;stroke-linecap:round;stroke-linejoin:round}
    .sb-tick path{stroke:#e8a33d;stroke-dasharray:22;stroke-dashoffset:22;transition:stroke-dashoffset .32s ease}
    .sb-ico.on .sb-tick-draw{stroke-dashoffset:0}
    .sb-label{transition:opacity .24s ease}
    .sb-status.swap .sb-label{opacity:0}
    .sb-sep{color:rgba(234,241,251,.4)}
    .sb-pct{color:#e8a33d;font-weight:700;font-variant-numeric:tabular-nums;min-width:36px;text-align:right}
    #card{opacity:0;transform:translateY(22px) scale(.986);
      transition:opacity .55s cubic-bezier(.22,.9,.26,1),transform .55s cubic-bezier(.22,.9,.26,1)}
    #card.sb-reveal{opacity:1;transform:translateY(0) scale(1)}
    @keyframes sbDrift{0%{transform:translate3d(0,0,0)}100%{transform:translate3d(-36px,-36px,0)}}
    @keyframes sbDriftNear{0%{transform:translate3d(0,0,0)}100%{transform:translate3d(76px,38px,0)}}
    @keyframes sbSweep{0%{opacity:0;transform:rotate(-20deg)}12%{opacity:1}88%{opacity:1}100%{opacity:0;transform:rotate(345deg)}}
    @keyframes sbBloom{0%{opacity:0;transform:scale(.6)}55%{opacity:1;transform:scale(1.04)}100%{opacity:.78;transform:scale(1)}}
    @keyframes sbLogoIn{0%{opacity:0;transform:scale(.92);filter:blur(5px)}60%{opacity:1;filter:blur(0)}100%{opacity:1;transform:scale(1);filter:blur(0)}}
    @keyframes sbSheen{0%{opacity:0;transform:translateX(0) rotate(18deg)}12%{opacity:1}88%{opacity:1}100%{opacity:0;transform:translateX(330%) rotate(18deg)}}
    @keyframes sbBrk{0%{opacity:0}100%{opacity:1;transform:translate(0,0)}}
    @keyframes sbRise{0%{opacity:0;transform:translateY(12px)}100%{opacity:1;transform:translateY(0)}}
    @keyframes sbFadeIn{0%{opacity:0}100%{opacity:1}}
    @media(prefers-reduced-motion:reduce){
      #splash{transition:opacity .3s ease;background:radial-gradient(120% 120% at 50% 42%,#20467f,#0f2744)}
      #splash.hide{transform:none}
      #splash .sb-field,.sb-bloom,.sb-ring::after,.sb-sheen,.sb-brk{animation:none}
      #splash .sb-field,#splash .sb-field.sb-near{opacity:0}
      .sb-ring::after,.sb-sheen{opacity:0}
      .sb-bloom{opacity:.55;transform:none}
      .sb-brk{opacity:1;transform:translate(0,0)}
      .sb-logo{animation:none;opacity:1;transform:none;filter:none}
      .sb-wordmark,.sb-tag,.sb-track,.sb-status{animation:none;opacity:1;transform:none}
      .sb-fill{transform:scaleX(1)}
      .sb-ico{transition:none}.sb-tick path{transition:none}.sb-label{transition:none}
      #card{transition:opacity .3s ease}
      #card,#card.sb-reveal{transform:none}
      button:active{transform:none}}
    </style></head><body>
    <div id="splash" role="presentation">
      <div class="sb-field" aria-hidden="true"></div>
      <div class="sb-field sb-near" aria-hidden="true"></div>
      <div class="sb-vignette" aria-hidden="true"></div>
      <div class="sb-stage">
        <div class="sb-ring">
          <div class="sb-bloom" aria-hidden="true"></div>
          <div class="sb-logo">
            <div class="sb-sheen" aria-hidden="true"></div>
            <span class="sb-brk tl" aria-hidden="true"></span>
            <span class="sb-brk tr" aria-hidden="true"></span>
            <span class="sb-brk bl" aria-hidden="true"></span>
            <span class="sb-brk br" aria-hidden="true"></span>
            ${brandBadge_(96, false)}
          </div>
        </div>
        <div class="sb-wordmark" aria-hidden="true">${brandWordmark_(28)}</div>
        <div class="sb-tag" aria-hidden="true">${esc_(BRAND.tag)}</div>
        <div class="sb-track" aria-hidden="true"><div class="sb-fill" id="sbFill"></div></div>
        <div class="sb-status" id="sbStatus">
          <span class="sb-glyph" aria-hidden="true">
            <span class="sb-ico sb-lock on" id="sbLock"><svg viewBox="0 0 16 16"><rect x="3.5" y="7" width="9" height="6.5" rx="1.3"></rect><path d="M5.3 7V5.2a2.7 2.7 0 0 1 5.4 0V7"></path></svg></span>
            <span class="sb-ico sb-tick" id="sbTick"><svg viewBox="0 0 16 16"><path class="sb-tick-draw" d="M3.5 8.4 L6.6 11.4 L12.4 5"></path></svg></span>
          </span>
          <span class="sb-label" id="sbLabel" role="status" aria-live="polite">Conexión segura</span>
          <span class="sb-sep" aria-hidden="true">/</span>
          <span class="sb-pct" id="sbPct" aria-hidden="true">00%</span>
        </div>
      </div>
    </div>
    <div class="card" id="card">${brandHeaderHtml_()}
    ${clientThemeCss_()}
    <div id="formView">
      <h1>Solicitud de Préstamo</h1>
      <p class="sub">${lender} — ingresá tu <b>correo</b> y <b>DNI</b> para empezar. Si ya sos cliente, completamos tus datos automáticamente (solo faltarán las fotos).</p>
      <form id="f" novalidate autocomplete="off">
        <div id="rest">
          <input type="hidden" name="mode" id="mode" value="new">
          <input type="hidden" name="clientId" id="clientId" value="">
          <input type="hidden" name="reuseRefs" id="reuseRefs" value="">
          <input type="hidden" name="deviceMeta" id="deviceMeta" value="">
          ${offer ? `<input type="hidden" name="offerM" id="offerM" value="${O_M}"><input type="hidden" name="offerP" id="offerP" value="${O_P}"><input type="hidden" name="offerS" id="offerS" value="${esc_(O_S)}">` : ''}
          <div id="stepper">
            <div class="schip active" data-goto="1"><span class="snum">1</span><span class="slbl">Identificación</span></div>
            <div class="schip" data-goto="2"><span class="snum">2</span><span class="slbl">Tus datos</span></div>
            <div class="schip" data-goto="3"><span class="snum">3</span><span class="slbl">Referencias</span></div>
            <div class="schip" data-goto="4"><span class="snum">4</span><span class="slbl">El préstamo</span></div>
            <div class="schip" data-goto="5"><span class="snum">5</span><span class="slbl">Documentación</span></div>
            <div class="schip" data-goto="6"><span class="snum">6</span><span class="slbl">Confirmación</span></div>
          </div>
          <div id="progress"><div id="progressFill"></div></div>
          <div id="stepHint"></div>

          <!-- Paso 1: Identificación -->
          <div class="wstep active" data-step="1">
            <div class="secTitle">Identificación</div>
          <div class="welcome newc" style="margin:4px 0 10px">💳 <b>Pagá a tiempo.</b> Devolver en la fecha acordada mejora tu historial y tu límite. Recordá que, una vez que tomás un préstamo <b>a tu nombre, es tuyo y es tu responsabilidad pagarlo</b> — aunque el dinero lo use o lo reciba otra persona.</div>
          <div class="warnbox">⚠️ Verificá que tu <b>correo</b> y <b>DNI</b> sean correctos: si tienen un error, no podremos completar el proceso.</div>
          <label>Correo electrónico <span class="req">*</span><input name="email" id="email" type="email" required></label>
          <small class="fieldErr" id="e_email"></small>
          <label>DNI <span class="req">*</span><input name="dni" id="dni" required placeholder="XX.XXX.XXX" inputmode="numeric"></label>
          <small class="fieldErr" id="e_dni"></small>
          <div id="lookupMsg" style="display:none;margin-top:12px;padding:10px;border-radius:8px;font-size:13.5px"></div>
          </div><!-- /paso 1 -->

          <!-- Paso 2: Tus datos -->
          <div class="wstep" data-step="2">
          <div id="welcome" class="welcome"></div>

          <div id="identity">
            <div class="secTitle">Tus datos</div>
            <label>Correo electrónico <span class="req">*</span><input type="email" id="email2" autocomplete="email" placeholder="tucorreo@ejemplo.com"></label>
            <small class="fieldErr" id="e_email2"></small>
            <label>Nombre completo <span class="req" id="rqName">*</span><input name="fullName" id="fullName" minlength="10" autocomplete="off"></label>
            <small class="fieldErr" id="e_fullName"></small>
            <div class="row2">
              <div><label>Teléfono <span class="req" id="rqPhone">*</span><input name="phone" id="phone" inputmode="tel" autocomplete="off" placeholder="11 XXXX XXXX"></label>
                <small class="fieldErr" id="e_phone"></small></div>
              <div><label>CUIL <span class="req" id="rqCuil">*</span><input name="cuil" id="cuil" autocomplete="off" placeholder="XX-XXXXXXXX-X" inputmode="numeric"></label>
                <small class="fieldErr" id="e_cuil"></small></div>
            </div>
            <label>Dirección <span class="req" id="rqAddr">*</span><input name="address" id="address" autocomplete="off" placeholder="Calle, número, localidad, provincia"></label>
            <small class="fieldErr" id="e_address"></small>
          </div>
          </div><!-- /paso 2 -->

          <!-- Paso 3: Referencias -->
          <div class="wstep" data-step="3">
          <!-- Referencias registradas (clientes que vuelven): se reutilizan, no se re-piden -->
          <div id="refsNote" class="welcome ret" style="display:none;margin:6px 0"></div>
          <!-- Referencias (obligatorias para nuevos o existentes sin referencias en archivo) -->
          <div id="references">
            <div class="secTitle">Referencias</div>
            <div class="hint" style="margin-bottom:6px">Tres personas que puedan confirmar tus datos. La 1.ª debe ser un familiar directo que <b>no viva con vos</b>; la 2.ª, alguien no familiar (laboral o de confianza); la 3.ª, otra persona de confianza (familiar o no). Como máximo <b>una</b> de las tres puede ser cliente de Impulso Crédito.</div>
            <div class="warnbox">⚠️ La información de las referencias debe ser <b>válida y verificable</b> (nombre y teléfono reales). Cada referencia debe ser <b>mayor de 18 años</b> y tener un <b>WhatsApp válido</b> donde podamos contactarla. Si no podemos confirmarlas, <b>no se aprobará el préstamo</b>. Si no logramos comunicarnos con vos, nos <b>comunicaremos con tus referencias</b>.</div>
            <label>Referencia 1 — Nombre y apellido <span class="req">*</span><input name="ref1Name" id="ref1Name" minlength="10" autocomplete="off" placeholder="Nombre del familiar"></label>
            <small class="fieldErr" id="e_ref1Name"></small>
            <div class="row2">
              <div><label>Vínculo <span class="req">*</span><select name="ref1Rel" id="ref1Rel">
                <option value="">— elegir —</option>
                <option value="Padre/Madre">Padre / Madre</option>
                <option value="Hermano/a">Hermano/a</option>
                <option value="Hijo/a">Hijo/a</option>
                <option value="Otro familiar">Otro familiar (no conviviente)</option></select></label>
                <small class="fieldErr" id="e_ref1Rel"></small></div>
              <div><label>Teléfono (WhatsApp) <span class="req">*</span><input name="ref1Phone" id="ref1Phone" inputmode="tel" autocomplete="off" placeholder="11 XXXX XXXX"></label>
                <small class="fieldErr" id="e_ref1Phone"></small></div>
            </div>
            <label>Referencia 2 — Nombre y apellido <span class="req">*</span><input name="ref2Name" id="ref2Name" minlength="10" autocomplete="off" placeholder="Nombre de la referencia"></label>
            <small class="fieldErr" id="e_ref2Name"></small>
            <div class="row2">
              <div><label>Vínculo <span class="req">*</span><select name="ref2Rel" id="ref2Rel">
                <option value="">— elegir —</option>
                <option value="Empleador/Jefe">Empleador / Jefe</option>
                <option value="Compañero de trabajo">Compañero de trabajo</option>
                <option value="Vecino/a">Vecino/a</option>
                <option value="Amigo/a de larga data">Amigo/a de larga data</option>
                <option value="Otro">Otro (no familiar)</option></select></label>
                <small class="fieldErr" id="e_ref2Rel"></small></div>
              <div><label>Teléfono (WhatsApp) <span class="req">*</span><input name="ref2Phone" id="ref2Phone" inputmode="tel" autocomplete="off" placeholder="11 XXXX XXXX"></label>
                <small class="fieldErr" id="e_ref2Phone"></small></div>
            </div>
            <label>Referencia 3 — Nombre y apellido <span class="req">*</span><input name="ref3Name" id="ref3Name" minlength="10" autocomplete="off" placeholder="Nombre de la referencia"></label>
            <small class="fieldErr" id="e_ref3Name"></small>
            <div class="row2">
              <div><label>Vínculo <span class="req">*</span><select name="ref3Rel" id="ref3Rel">
                <option value="">— elegir —</option>
                <option value="Padre/Madre">Padre / Madre</option>
                <option value="Hermano/a">Hermano/a</option>
                <option value="Hijo/a">Hijo/a</option>
                <option value="Otro familiar">Otro familiar (no conviviente)</option>
                <option value="Pareja">Pareja</option>
                <option value="Empleador/Jefe">Empleador / Jefe</option>
                <option value="Compañero de trabajo">Compañero de trabajo</option>
                <option value="Vecino/a">Vecino/a</option>
                <option value="Amigo/a de larga data">Amigo/a de larga data</option>
                <option value="Otro">Otro</option></select></label>
                <small class="fieldErr" id="e_ref3Rel"></small></div>
              <div><label>Teléfono (WhatsApp) <span class="req">*</span><input name="ref3Phone" id="ref3Phone" inputmode="tel" autocomplete="off" placeholder="11 XXXX XXXX"></label>
                <small class="fieldErr" id="e_ref3Phone"></small></div>
            </div>
          </div>
          </div><!-- /paso 3 -->

          <!-- Paso 4: Datos del préstamo -->
          <div class="wstep" data-step="4">
          <!-- Datos del préstamo (todos) -->
          <div id="loanData">
          <div class="secTitle">Datos del préstamo</div>
          <div style="font-size:13px;line-height:1.6;margin:2px 0 10px">
            <div style="margin-bottom:5px">El plazo se calcula según el monto:</div>
            <ul id="tierList" style="margin:0;padding-left:18px">
              <li id="tierLi1">Hasta <b>${fmtMoney_(tier1Max_())}</b>: elegís <b class="thl">15 días (25%)</b> o <b class="thl">30 días (50%)</b> — <b>1 pago</b>.</li>
              <li id="tierLi2">De <b>${fmtMoney_(tier1Max_())}</b> a <b>${fmtMoney_(tier2Max_())}</b>: <b class="thl">30 días (50%)</b> — <b>1 pago</b>.</li>
              <li id="tierLi3">Más de <b>${fmtMoney_(tier2Max_())}</b> a <b>${fmtMoney_(loanMax_())}</b>: <b class="thl">90 días (100%)</b> — <b>3 cuotas mensuales</b>.</li>
            </ul>
            <div id="maxBanner" style="margin-top:7px;padding:7px 11px;background:#fff4e5;border:1px solid #f0b357;border-radius:8px;color:#7a4a00">⚠️ <b>Monto máximo por préstamo: ${fmtMoney_(loanMax_())}</b></div>
            <div id="levelInfo" style="display:none;margin-top:7px"></div>
            <div id="levelTeaser" style="margin-top:7px;border-radius:12px;padding:12px 14px;font-size:13px;line-height:1.45;background:var(--ok-050);color:var(--ok);border:1px solid var(--ok)">
              ⭐ <b>Pagá a tiempo y subís de nivel:</b> tu límite puede crecer de ${fmtMoney_(settingMoney_('Límite inicial (préstamo nuevo)', 150000))} hasta ${fmtMoney_(loanMax_())}. Muchos préstamos chicos no suben de nivel — contá con devolver a tiempo.
            </div>
          </div>
          ${offer ? `<div id="offerBanner" style="margin:10px 0;padding:12px 14px;border-radius:12px;background:var(--ok-050);border:1px solid var(--ok);color:var(--ok);font-weight:600">✅ <b>Oferta pre-aprobada:</b> ${esc_(fmtMoney_(O_M))} a ${O_P} días. El monto y el plazo ya están fijados para vos.</div>` : ''}
          <label>Monto solicitado (ARS) <span class="req">*</span><input name="amount" id="amount" type="text" inputmode="numeric" autocomplete="off" placeholder="Ej: 100.000" required ${offer ? `value="${O_M}" readonly` : ''} style="font-size:20px;font-weight:bold;height:auto;padding:12px"></label>
          <div id="amountWords" style="display:none;margin:6px 0 2px;font-size:19px;font-weight:bold;color:#f0c070;line-height:1.35"></div>
          <small class="fieldErr" id="e_amount"></small>
          <input type="hidden" name="term" id="term" value="">
          <label>Plazo <span class="hint">— según el monto (en montos chicos podés elegir)</span></label>
          <div id="termView" style="padding:12px 14px;border:1px solid rgba(255,255,255,.18);border-radius:10px;background:rgba(255,255,255,.05);color:#9fb2d0;font-weight:600">Ingresá el monto para ver el plazo y las cuotas.</div>
          <div id="termChoice" style="display:none;margin-top:8px">
            <span style="font-weight:600;font-size:13px;color:#cdd9ee">Elegí el plazo:</span>
            <select id="term15o30" style="width:auto;display:inline-block;margin-left:8px">
              <option value="15">15 días (25% de interés)</option>
              <option value="30">30 días (50% de interés)</option>
            </select>
          </div>
          <small class="fieldErr" id="e_term"></small>
          <div id="calc"></div>
          <label>Notas / Motivo <span class="req">*</span><textarea name="notes" id="notes" rows="2" required></textarea></label>
          <small class="fieldErr" id="e_notes"></small>

          <label>Forma de pago preferida <span class="req">*</span><select name="payMethod" id="payMethod" required>
            <option value="Mercado Pago" selected>Mercado Pago</option>
            <option value="Transferencia bancaria">Transferencia bancaria</option>
            <option value="Efectivo">Efectivo</option>
            <option value="Otro">Otro</option></select></label>
          <div id="payAcctWrap">
            <label>Datos de la cuenta / alias <span class="req" id="rqPayDetails">*</span> <small style="font-weight:normal;color:#888">— alias, CBU o CVU donde vas a recibir el dinero</small>
              <input name="payDetails" id="payDetails" type="text" autocomplete="off" placeholder="Ej: alias.mercadopago o CBU"></label>
            <small class="fieldErr" id="e_payDetails"></small>
            <label style="margin-top:6px">¿La cuenta donde vas a recibir el dinero está a tu nombre? <span class="req">*</span></label>
            <div style="display:flex;gap:18px;flex-wrap:wrap;margin:4px 0 2px">
              <label class="agree" style="margin:0;width:auto"><input type="radio" name="acctOwn" value="si" checked> <span>Sí, es mi cuenta</span></label>
              <label class="agree" style="margin:0;width:auto"><input type="radio" name="acctOwn" value="no"> <span>No, es de otra persona</span></label>
            </div>
            <small class="fieldErr" id="e_acctOwn"></small>
            <div id="thirdParty" style="display:none">
              <div style="margin:10px 0;padding:11px 13px;background:#fff4e5;border:1px solid #f0b357;border-left:4px solid #e08600;border-radius:8px;color:#7a4a00;font-size:13px;line-height:1.55">
                <div style="font-weight:bold;font-size:14px;margin-bottom:4px">👤 Datos de la OTRA persona (el titular de la cuenta)</div>
                Completá los datos de la <b>persona dueña de la cuenta</b> donde vas a recibir el dinero — <b>NO los tuyos</b>.
                Esa persona <b>será notificada y recibirá una copia del contrato</b>.
                <b style="color:#ff9a9a">La información debe ser EXACTA y verdadera: si es incorrecta, el préstamo NO se aprueba.</b>
                Sin estos datos, la solicitud no puede procesarse.</div>
              <label>Nombre y apellido del titular <span class="hint">— la OTRA persona, dueña de la cuenta</span> <span class="req">*</span><input name="holderName" id="holderName" autocomplete="off" placeholder="Nombre y apellido de la otra persona"></label>
              <small class="fieldErr" id="e_holderName"></small>
              <div class="row2">
                <div><label>DNI del titular <span class="req">*</span><input name="holderDni" id="holderDni" inputmode="numeric" autocomplete="off" placeholder="DNI de la otra persona"></label>
                  <small class="fieldErr" id="e_holderDni"></small></div>
                <div><label>Correo del titular <span class="req">*</span><input name="holderEmail" id="holderEmail" type="email" autocomplete="off" placeholder="correo de la otra persona"></label>
                  <small class="fieldErr" id="e_holderEmail"></small></div>
              </div>
              <label>Teléfono del titular (WhatsApp) <span class="req">*</span><input name="holderPhone" id="holderPhone" inputmode="tel" autocomplete="off" placeholder="WhatsApp de la otra persona"></label>
              <small class="fieldErr" id="e_holderPhone"></small>
              <label>Foto del frente del DNI del titular <span class="req">*</span> <span class="hint">— el DNI de la OTRA persona, imagen o PDF nítida</span><input name="holderDniFront" id="holderDniFront" type="file" accept="image/*,.pdf" capture="environment"></label>
              <small class="fieldErr" id="e_holderDniFront"></small>
              <label>Foto del dorso del DNI del titular <span class="req">*</span> <span class="hint">— el DNI de la OTRA persona, imagen o PDF nítida</span><input name="holderDniBack" id="holderDniBack" type="file" accept="image/*,.pdf" capture="environment"></label>
              <small class="fieldErr" id="e_holderDniBack"></small>
            </div>
          </div>
          </div>
          </div><!-- /paso 4 -->

          <!-- Paso 5: Documentación -->
          <div class="wstep" data-step="5">
          <!-- Fotos (obligatorias para nuevos) -->
          <div id="photos">
            <div class="secTitle">Documentación</div>
            <label>Foto del frente del DNI <span class="req" id="rqDni">*</span> <span class="hint">— imagen o PDF, nítida</span><input name="dniPhoto" id="dniPhoto" type="file" accept="image/*,.pdf" capture="environment"></label>
            <small class="fieldErr" id="e_dniPhoto"></small>
            <label>Foto del dorso del DNI <span class="req" id="rqDorso">*</span> <span class="hint">— imagen o PDF, nítida</span><input name="cuilPhoto" id="cuilPhoto" type="file" accept="image/*,.pdf" capture="environment"></label>
            <small class="fieldErr" id="e_cuilPhoto"></small>
          </div>
          </div><!-- /paso 5 -->

          <!-- Paso 6: Confirmación -->
          <div class="wstep" data-step="6">
          <div class="terms">
            <h2>Términos y Condiciones del Préstamo</h2>
            <div class="body"><ul>
              <li><b>Intereses según el plazo:</b> 15 días = 25%, 30 días = 50%, 60 días = 100% sobre el capital.</li>
              <li><b>Devolución:</b> el capital más los intereses se devuelven en su totalidad en la fecha de vencimiento.</li>
              <li class="mora">⚠️ <b>Recargo por mora:</b> ${moraClause}</li>
              <li><b>Verificación:</b> la solicitud está sujeta a revisión y verificación de identidad (DNI y CUIL).</li>
              <li><b>Declaración:</b> declaro que los datos y documentos aportados son verídicos y de mi titularidad.</li>
              <li><b>Jurisdicción:</b> ${juris}. ${contractFooter}</li>
            </ul></div>
          </div>
          <div class="terms" style="border-color:#b45309">
            <h2 style="color:#b45309">Compromiso de pago</h2>
            <label class="agree" id="agreeRepayLabel"><input type="checkbox" name="agreeRepay" id="agreeRepay" required>
              <span>Me comprometo a devolver el <b>monto total (capital + interés)</b> en la fecha de vencimiento. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeRepay"></small>
            <label class="agree" id="agreeMoraLabel"><input type="checkbox" name="agreeMora" id="agreeMora" required>
              <span>Entiendo el <b>recargo por mora (${lateFeePctText_()} por día${moraGrace > 0 ? `, tras ${moraGrace} día(s) de gracia` : ''}, con tope del ${moraCapPct}% del total a devolver)</b> si pago después del vencimiento. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeMora"></small>
            <label class="agree" id="agreeConseqLabel"><input type="checkbox" name="agreeConseq" id="agreeConseq" required>
              <span>Entiendo que, ante el impago, se iniciarán <b>acciones legales</b> para el cobro de la deuda. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeConseq"></small>
            <label class="agree" id="agreeContactLabel"><input type="checkbox" name="agreeContact" id="agreeContact" required>
              <span>Entiendo que si me atraso y <b>no me comunico</b> ni <b>acuerdo un plan de pago</b>, <b>no se me otorgarán préstamos futuros</b>. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeContact"></small>
            <label class="agree" id="agreeOwnLoanLabel"><input type="checkbox" name="agreeOwnLoan" id="agreeOwnLoan" required>
              <span>Entiendo que este préstamo es <b>a mi nombre</b> y que <b>es mi responsabilidad pagarlo</b>, aunque el dinero lo use o lo reciba otra persona. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeOwnLoan"></small>
            <label class="agree" id="agreeRefsLabel"><input type="checkbox" name="agreeRefs" id="agreeRefs" required>
              <span>Confirmo que mis <b>referencias son mayores de 18 años</b> y tienen un <b>WhatsApp válido</b>, y entiendo que si <b>no logran comunicarse conmigo</b> podrán <b>comunicarse con mis referencias</b>. <span class="req">*</span></span></label>
            <small class="fieldErr" id="e_agreeRefs"></small>
          </div>
          <label class="agree" id="agreeLabel"><input type="checkbox" name="agree" id="agree" required>
            <span>He leído y acepto los <b>Términos y Condiciones</b> del préstamo. <span class="req">*</span></span></label>
          <small class="fieldErr" id="e_agree"></small>
          <label class="agree" id="agreeDataLabel"><input type="checkbox" name="agreeData" id="agreeData" required>
            <span>Autorizo a ${lender} a <b>capturar, almacenar y tratar mi información personal</b> y la documentación aportada para evaluar, otorgar y gestionar este préstamo, conforme a la Ley 25.326 de Protección de Datos Personales. <span class="req">*</span></span></label>
          <small class="fieldErr" id="e_agreeData"></small>
          ${honeypotTrapHtml_()}
          <button type="submit" id="btn">Enviar solicitud</button>
          </div><!-- /paso 6 -->

          <!-- Navegación del asistente -->
          <div id="wnav">
            <button type="button" id="prevBtn">← Anterior</button>
            <button type="button" id="nextBtn">Siguiente →</button>
          </div>
        </div>
      </form>
      <div id="msg"></div>
    </div>
    <div id="confirmOverlay" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:50;align-items:center;justify-content:center;padding:16px">
      <div style="background:#fff;border-radius:10px;max-width:460px;width:100%;padding:22px 24px;box-shadow:0 6px 30px rgba(0,0,0,.25)">
        <h2 style="margin:0 0 10px;color:#1c4587;font-size:18px">Confirmá tu solicitud</h2>
        <div id="confirmBody" style="font-size:14px;color:#333;line-height:1.55"></div>
        <div style="display:flex;gap:10px;margin-top:18px">
          <button type="button" id="confirmCancel" style="flex:1;background:#e0e0e0;color:#333">Cancelar</button>
          <button type="button" id="confirmOk" style="flex:1">Confirmar y enviar</button>
        </div>
      </div>
    </div>
    <div id="loadingView">
      <p id="loadPhase" style="font-weight:bold;color:#1c4587;margin:0;font-size:16px">Enviando su solicitud…</p>
      <div class="pbar-track"><div class="pbar-fill" id="pbarFill"></div></div>
      <p id="loadPct" style="color:#1c4587;font-weight:bold;margin:0;font-size:20px">0%</p></div>
    <div id="successView"></div>
    ${socialRowHtml_()}
    </div>
    <script>
      ${deviceCaptureJs_()}
      var f=document.getElementById('f'),btn=document.getElementById('btn'),msg=document.getElementById('msg'),calc=document.getElementById('calc');
      // PERF: captura de dispositivo PRE-ENCENDIDA. collectDeviceInfo() tarda hasta ~4 s (geo-IP + GPS);
      // antes se lanzaba RECIÉN al tocar "Confirmar y enviar", bloqueando el envío. Ahora se arranca
      // apenas el usuario llega al último paso / abre la confirmación, de modo que al enviar ya está
      // (casi) lista. Se guarda la PROMESA una sola vez (idempotente); nunca se vuelve a llamar.
      var devCapP=null;
      function warmDeviceCapture(){ try{ if(!devCapP && typeof collectDeviceInfo==='function') devCapP=collectDeviceInfo(); }catch(e){} }
      // PERF: comprime/achica cada foto en el navegador ANTES de subir (canvas → JPEG). Un DNI de
      // teléfono de ~5 MB baja a ~0,3 MB → la subida y el guardado en Drive son mucho más rápidos.
      function compressImageFile(file, maxEdge, quality){
        return new Promise(function(resolve){
          try{
            if(!file || !file.type || file.type.indexOf('image/')!==0){ resolve(file); return; } // PDF/otros: sin cambios
            var url=URL.createObjectURL(file), img=new Image();
            img.onload=function(){
              try{
                var w=img.naturalWidth||img.width, h=img.naturalHeight||img.height;
                var scale=Math.min(1, maxEdge/Math.max(w, h||1));
                var nw=Math.max(1,Math.round(w*scale)), nh=Math.max(1,Math.round(h*scale));
                var cv=document.createElement('canvas'); cv.width=nw; cv.height=nh;
                cv.getContext('2d').drawImage(img,0,0,nw,nh);
                try{ URL.revokeObjectURL(url); }catch(e){}
                cv.toBlob(function(blob){
                  if(!blob || blob.size>=file.size){ resolve(file); return; } // no mejoró → original
                  var nm=(file.name||'foto').replace(/\.[^.]+$/,'')+'.jpg';
                  try{ resolve(new File([blob], nm, {type:'image/jpeg'})); }catch(e){ resolve(file); }
                },'image/jpeg', quality);
              }catch(e){ try{URL.revokeObjectURL(url);}catch(_){ } resolve(file); }
            };
            img.onerror=function(){ try{URL.revokeObjectURL(url);}catch(e){} resolve(file); };
            img.src=url;
          }catch(e){ resolve(file); }
        });
      }
      function compressFormImages(ids){
        return Promise.all(ids.map(function(id){
          var input=document.getElementById(id);
          if(!input || !input.files || !input.files.length) return Promise.resolve();
          return compressImageFile(input.files[0], 1600, 0.72).then(function(out){
            try{
              if(out && (out instanceof File) && out!==input.files[0] && typeof DataTransfer!=='undefined'){
                var dt=new DataTransfer(); dt.items.add(out); input.files=dt.files;
              }
            }catch(e){}
          }).catch(function(){});
        })).catch(function(){ return null; });
      }
      var formView=document.getElementById('formView'),loadingView=document.getElementById('loadingView'),successView=document.getElementById('successView');
      var step1=document.getElementById('step1'),rest=document.getElementById('rest'),lookupMsg=document.getElementById('lookupMsg');
      var emailEl=document.getElementById('email'),dniEl=document.getElementById('dni'),modeEl=document.getElementById('mode'),clientIdEl=document.getElementById('clientId');
      var identity=document.getElementById('identity'),photos=document.getElementById('photos'),welcome=document.getElementById('welcome');
      var amountEl=document.getElementById('amount'),termEl=document.getElementById('term');
      // Tramos por monto (el monto determina plazo/tasa/cuotas; se calcula, no se elige).
      var T1MAX=${tier1Max_()}, T2MAX=${tier2Max_()}, LOANMAX=${loanMax_()};
      var CUOTA_TARGET=${settingMoney_('Cuota manejable objetivo (tramo grande)', 150000)}; // cuota manejable del tramo grande
      // Umbrales de la escalera graduada (Configuración) para explicar los atrasos en el formulario.
      var LVL_FREEZE=${settingDays_('Atraso que congela el nivel (días)', 3)}, LVL_RESET=Math.max(${settingDays_('Atraso que reinicia el nivel (días)', 15)}, ${settingDays_('Atraso que congela el nivel (días)', 3)});
      // Límite del prestatario (escalera de graduación, V-32). Arranca en el tope global y se
      // ajusta al identificarse (según su historial de repago). Nunca supera LOANMAX.
      var MAXAMT=LOANMAX;
      // OFERTA pre-aprobada: {m:monto, p:plazo, s:firma} o null. En modo oferta el monto y el plazo
      // quedan FIJOS (el campo monto es readonly y el plazo no se deriva ni se elige).
      var OFFER=${offer ? `{m:${O_M},p:${O_P},s:${JSON.stringify(O_S)}}` : 'null'};
      function esc(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
      function fmt(n){try{return n.toLocaleString('es-AR',{style:'currency',currency:'ARS'});}catch(e){return '$'+n.toFixed(2);}}
      function groupNum(d){var out='',c=0;for(var i=d.length-1;i>=0;i--){out=d.charAt(i)+out;c++;if(c%3===0&&i>0){out='.'+out;}}return out;}
      // Fechas de las cuotas PROYECTADAS desde hoy (la fecha real corre desde la firma).
      function fmtDateJS(d){try{return d.toLocaleDateString('es-AR',{day:'2-digit',month:'2-digit',year:'numeric'});}catch(e){return d.getDate()+'/'+(d.getMonth()+1)+'/'+d.getFullYear();}}
      function addDaysJS(base,n){var x=new Date(base.getTime());x.setDate(x.getDate()+n);return x;}
      function cuotaDatesTxt(nc,days){var t=new Date();t.setHours(0,0,0,0);
        if(nc<=1){return 'vence el '+fmtDateJS(addDaysJS(t,days))+' (aprox., '+days+' días desde la firma)';}
        var parts=[];for(var k=1;k<=nc;k++){parts.push('cuota '+k+': '+fmtDateJS(addDaysJS(t,30*k)));}
        return 'vencen '+parts.join(' · ')+' (aprox., desde la firma)';}
      function capFirst(s){return s?s.charAt(0).toUpperCase()+s.slice(1):s;}
      // Número entero (pesos) a letras en español (0..999.999.999).
      function numeroALetras(n){
        n=Math.floor(Math.abs(Number(n)||0)); if(n===0)return 'cero';
        var U=['','uno','dos','tres','cuatro','cinco','seis','siete','ocho','nueve','diez','once','doce','trece','catorce','quince','dieciséis','diecisiete','dieciocho','diecinueve','veinte','veintiuno','veintidós','veintitrés','veinticuatro','veinticinco','veintiséis','veintisiete','veintiocho','veintinueve'];
        var D=['','','','treinta','cuarenta','cincuenta','sesenta','setenta','ochenta','noventa'];
        var C=['','ciento','doscientos','trescientos','cuatrocientos','quinientos','seiscientos','setecientos','ochocientos','novecientos'];
        function sec(x){ if(x===100)return 'cien'; var c=Math.floor(x/100),r=x%100,s=''; if(c)s+=C[c]+' '; if(r<30)s+=U[r]; else{var d=Math.floor(r/10),u=r%10;s+=D[d]+(u?' y '+U[u]:'');} return s.trim(); }
        function apoc(s){ return s.replace(/veintiuno$/,'veintiún').replace(/(^|\s)uno$/,'$1un'); }
        var partes=[], mill=Math.floor(n/1000000), miles=Math.floor((n%1000000)/1000), resto=n%1000;
        if(mill)partes.push(mill===1?'un millón':apoc(sec(mill))+' millones');
        if(miles)partes.push(miles===1?'mil':apoc(sec(miles))+' mil');
        if(resto)partes.push(apoc(sec(resto)));
        return partes.join(' ').replace(/\s+/g,' ').trim();
      }
      function updateAmountWords(){var a=parseAmount(amountEl.value),w=document.getElementById('amountWords'); if(!w)return;
        if(a>0){w.style.display='block';w.textContent=capFirst(numeroALetras(a))+(a===1?' peso':' pesos');}else{w.style.display='none';w.textContent='';}}
      function digitsOnly(s){return String(s==null?'':s).replace(/[^0-9]/g,'');}
      function pad8(s){s=String(s);while(s.length<8)s='0'+s;return s;}
      function isNew(){return modeEl.value!=='existing';}

      /* ===== Validadores del lado del cliente (espejo del servidor, sin backslash en regex) ===== */
      function vEmailC(v){var n=String(v==null?'':v).trim().toLowerCase();
        if(!n)return 'El correo electrónico es obligatorio.';
        if(!/^[^ @]+@[^ @]+[.][a-z]{2,}$/i.test(n))return 'El correo no es válido. Verificá que termine en .com, .ar, etc.';return '';}
      function vDniC(v){var n=digitsOnly(v);if(!n)return 'El DNI es obligatorio.';
        if(n.length<7||n.length>8)return 'Ingresá un DNI válido (7 u 8 dígitos, sin puntos).';return '';}
      function normPhoneC(v){var d=digitsOnly(v);if(!d)return '';
        if(d.length>10&&d.indexOf('54')===0)d=d.slice(2);
        if(d.length===11&&d.charAt(0)==='9')d=d.slice(1);
        if(d.length!==10)return '';
        if('123'.indexOf(d.charAt(0))<0)return '';  // cód. de área argentino: 11 / 2… / 3…
        var same=true;for(var i=1;i<d.length;i++){if(d.charAt(i)!==d.charAt(0)){same=false;break;}}
        if(same)return '';                          // rechaza números falsos (todos iguales)
        return '+54'+d;}
      function vPhoneC(v){if(!String(v==null?'':v).trim())return 'El teléfono es obligatorio.';
        if(!normPhoneC(v))return 'Ingresá un teléfono argentino válido (10 dígitos: código de área + número, sin 0 ni 15).';return '';}
      function vNameC(v){var s=String(v==null?'':v).trim();if(!s)return 'El nombre completo es obligatorio.';
        if(s.length<10)return 'El nombre completo debe tener al menos 10 caracteres.';return '';}
      function cuilDvC(fb){var m=[5,4,3,2,7,6,5,4,3,2],s=0;for(var i=0;i<10;i++)s+=parseInt(fb.charAt(i),10)*m[i];var r=11-(s%11);if(r===11)r=0;if(r===10)r=9;return r;}
      function vCuilC(v,dni){var c=digitsOnly(v);if(!c)return 'El CUIL es obligatorio.';
        if(c.length!==11)return 'El CUIL debe tener 11 dígitos.';
        if(['20','23','24','27'].indexOf(c.slice(0,2))<0)return 'El CUIL no es válido o no corresponde al DNI ingresado.';
        if(cuilDvC(c.slice(0,10))!==parseInt(c.charAt(10),10))return 'El CUIL no es válido o no corresponde al DNI ingresado.';
        var dn=digitsOnly(dni);if(dn&&c.slice(2,10)!==pad8(dn))return 'El CUIL no es válido o no corresponde al DNI ingresado.';return '';}
      function vAmountC(v){var n=digitsOnly(v);if(!n||parseInt(n,10)<=0)return 'Ingresá un monto de préstamo válido.';
        if(parseInt(n,10)>MAXAMT)return (MAXAMT<LOANMAX?'Tu límite actual es ':'El monto máximo por préstamo es ')+fmt(MAXAMT)+'.';return '';}
      function vTermC(v){if(['15','30','60','90'].indexOf(String(v))<0)return 'El plazo se calcula según el monto. Ingresá un monto válido.';return '';}
      function vNotesC(v){if(!String(v==null?'':v).trim())return 'Las notas / motivo son obligatorias.';return '';}
      function vAddressC(v){if(!String(v==null?'':v).trim())return 'La dirección es obligatoria.';return '';}
      function vPhotoC(input,required){var fs=input&&input.files;if(!fs||!fs.length)return required?'Subí la foto del DNI (imagen o PDF).':'';return '';}
      function vRefNameC(v){var s=String(v==null?'':v).trim();if(!s)return 'El nombre de la referencia es obligatorio.';
        if(s.length<10)return 'El nombre de la referencia debe tener al menos 10 caracteres.';return '';}
      function vRefRelC(v){if(!String(v==null?'':v).trim())return 'Elegí el vínculo de la referencia.';return '';}
      function vRefPhoneC(v){if(!String(v==null?'':v).trim())return 'El teléfono de la referencia es obligatorio.';
        if(!normPhoneC(v))return 'Ingresá un teléfono argentino válido (10 dígitos: código de área + número, sin 0 ni 15).';return '';}
      // V-28: además de ser válido, el teléfono de la referencia no puede ser el del solicitante
      // ni repetirse entre las tres referencias.
      function vRefPhoneDistinctC(v,otherA,otherB){var m=vRefPhoneC(v);if(m)return m;
        var n=normPhoneC(v),ap=normPhoneC(el_('phone').value),oa=normPhoneC(otherA),ob=normPhoneC(otherB);
        if(n&&ap&&n===ap)return 'El teléfono de una referencia no puede ser el del solicitante.';
        if(n&&((oa&&n===oa)||(ob&&n===ob)))return 'Las referencias no pueden repetir el mismo teléfono.';return '';}
      // Titular de la cuenta de destino (cuenta de terceros): nombre completo, mín. 10 caracteres.
      function vHolderNameC(v){var s=String(v==null?'':v).trim();if(!s)return 'Ingresá el nombre completo del titular de la cuenta.';
        if(s.length<10)return 'El nombre del titular debe tener al menos 10 caracteres.';return '';}

      /* ===== Muestra/oculta el error de un campo de inmediato ===== */
      function setErr(key,m,el){var e=document.getElementById('e_'+key);
        if(e){e.textContent=m||'';if(m)e.classList.add('show');else e.classList.remove('show');}
        if(el){if(m)el.classList.add('invalid');else el.classList.remove('invalid');}
        return !m;}
      function el_(id){return document.getElementById(id);}
      function checkField(key){
        switch(key){
          case 'email':return setErr('email',vEmailC(emailEl.value),emailEl);
          case 'email2':{var v2=String(el_('email2').value||'').trim();emailEl.value=v2;return setErr('email2',vEmailC(v2),el_('email2'));}
          case 'dni':return setErr('dni',vDniC(dniEl.value),dniEl);
          case 'fullName':return setErr('fullName',vNameC(el_('fullName').value),el_('fullName'));
          case 'phone':return setErr('phone',vPhoneC(el_('phone').value),el_('phone'));
          case 'cuil':return setErr('cuil',vCuilC(el_('cuil').value,dniEl.value),el_('cuil'));
          case 'address':return setErr('address',vAddressC(el_('address').value),el_('address'));
          case 'amount':return setErr('amount',vAmountC(amountEl.value),amountEl);
          case 'term':return setErr('term',vTermC(termEl.value),termEl);
          case 'notes':return setErr('notes',vNotesC(el_('notes').value),el_('notes'));
          case 'dniPhoto':return setErr('dniPhoto',vPhotoC(el_('dniPhoto'),true),el_('dniPhoto'));
          case 'cuilPhoto':return setErr('cuilPhoto',vPhotoC(el_('cuilPhoto'),true),el_('cuilPhoto'));
          case 'ref1Name':return setErr('ref1Name',vRefNameC(el_('ref1Name').value),el_('ref1Name'));
          case 'ref1Rel':return setErr('ref1Rel',vRefRelC(el_('ref1Rel').value),el_('ref1Rel'));
          case 'ref1Phone':return setErr('ref1Phone',vRefPhoneDistinctC(el_('ref1Phone').value,el_('ref2Phone').value,el_('ref3Phone').value),el_('ref1Phone'));
          case 'ref2Name':return setErr('ref2Name',vRefNameC(el_('ref2Name').value),el_('ref2Name'));
          case 'ref2Rel':return setErr('ref2Rel',vRefRelC(el_('ref2Rel').value),el_('ref2Rel'));
          case 'ref2Phone':return setErr('ref2Phone',vRefPhoneDistinctC(el_('ref2Phone').value,el_('ref1Phone').value,el_('ref3Phone').value),el_('ref2Phone'));
          case 'ref3Name':return setErr('ref3Name',vRefNameC(el_('ref3Name').value),el_('ref3Name'));
          case 'ref3Rel':return setErr('ref3Rel',vRefRelC(el_('ref3Rel').value),el_('ref3Rel'));
          case 'ref3Phone':return setErr('ref3Phone',vRefPhoneDistinctC(el_('ref3Phone').value,el_('ref1Phone').value,el_('ref2Phone').value),el_('ref3Phone'));
          case 'agreeRepay':{var okR=el_('agreeRepay').checked;setErr('agreeRepay',okR?'':'Debe aceptar el compromiso de devolución.');el_('agreeRepayLabel').classList.toggle('invalid',!okR);return okR;}
          case 'agreeMora':{var okM=el_('agreeMora').checked;setErr('agreeMora',okM?'':'Debe aceptar el recargo por mora.');el_('agreeMoraLabel').classList.toggle('invalid',!okM);return okM;}
          case 'agreeConseq':{var okC=el_('agreeConseq').checked;setErr('agreeConseq',okC?'':'Debe aceptar las consecuencias del impago.');el_('agreeConseqLabel').classList.toggle('invalid',!okC);return okC;}
          case 'agreeContact':{var okK=el_('agreeContact').checked;setErr('agreeContact',okK?'':'Debe aceptar la condición sobre comunicación y préstamos futuros.');el_('agreeContactLabel').classList.toggle('invalid',!okK);return okK;}
          case 'agreeOwnLoan':{var okO=el_('agreeOwnLoan').checked;setErr('agreeOwnLoan',okO?'':'Debe confirmar que el préstamo es a su nombre y es su responsabilidad pagarlo.');el_('agreeOwnLoanLabel').classList.toggle('invalid',!okO);return okO;}
          case 'agreeRefs':{var okRf=el_('agreeRefs').checked;setErr('agreeRefs',okRf?'':'Debe confirmar que sus referencias son mayores de 18 años, tienen WhatsApp válido y autoriza su contacto.');el_('agreeRefsLabel').classList.toggle('invalid',!okRf);return okRf;}
          case 'agree':{var ok=el_('agree').checked;setErr('agree',ok?'':'Debe aceptar los Términos y Condiciones para enviar la solicitud.');el_('agreeLabel').classList.toggle('invalid',!ok);return ok;}
          case 'agreeData':{var okD=el_('agreeData').checked;setErr('agreeData',okD?'':'Debe autorizar la captura y el almacenamiento de su información para enviar la solicitud.');el_('agreeDataLabel').classList.toggle('invalid',!okD);return okD;}
          case 'payDetails':{var needP=payNeedsAccount();return setErr('payDetails', needP && !String(el_('payDetails').value).trim() ? 'Ingresá la cuenta (alias, CBU o CVU) donde vas a recibir el dinero.' : '', el_('payDetails'));}
          case 'acctOwn':return setErr('acctOwn', document.querySelector('input[name="acctOwn"]:checked') ? '' : 'Indicá si la cuenta está a tu nombre.');
          case 'holderName':return setErr('holderName',vHolderNameC(el_('holderName').value),el_('holderName'));
          case 'holderDni':{var hDnM=vDniC(el_('holderDni').value);
            if(!hDnM){var hDnN=digitsOnly(el_('holderDni').value),apDnN=digitsOnly(dniEl.value);
              if(hDnN&&apDnN&&hDnN===apDnN)hDnM='El DNI del titular no puede ser el mismo que el del solicitante.';}
            return setErr('holderDni',hDnM,el_('holderDni'));}
          case 'holderEmail':{var hEmM=vEmailC(el_('holderEmail').value);
            if(!hEmM){var hEmN=String(el_('holderEmail').value||'').trim().toLowerCase(),apEmN=String(emailEl.value||'').trim().toLowerCase();
              if(hEmN&&apEmN&&hEmN===apEmN)hEmM='El correo del titular no puede ser el mismo que el del solicitante.';}
            return setErr('holderEmail',hEmM,el_('holderEmail'));}
          case 'holderPhone':{var hPhM=vPhoneC(el_('holderPhone').value);
            if(!hPhM){var hPhN=normPhoneC(el_('holderPhone').value),apPhN=normPhoneC(el_('phone').value);
              if(hPhN&&apPhN&&hPhN===apPhN)hPhM='El teléfono del titular no puede ser el mismo que el del solicitante.';}
            return setErr('holderPhone',hPhM,el_('holderPhone'));}
          case 'holderDniFront':return setErr('holderDniFront',vPhotoC(el_('holderDniFront'),true),el_('holderDniFront'));
          case 'holderDniBack':return setErr('holderDniBack',vPhotoC(el_('holderDniBack'),true),el_('holderDniBack'));
        }
        return true;
      }
      // Validación en vivo: revisa al salir del campo (blur/change) y mientras se corrige un error visible.
      function bindLive(key,el){if(!el)return;
        el.addEventListener('blur',function(){checkField(key);});
        el.addEventListener('change',function(){checkField(key);});
        el.addEventListener('input',function(){var e=document.getElementById('e_'+key);if(e&&e.classList.contains('show'))checkField(key);});}
      ['email','dni'].forEach(function(k){bindLive(k,el_(k==='email'?'email':'dni'));});
      bindLive('email2',el_('email2'));
      (function(){var e2=el_('email2');if(e2)e2.addEventListener('input',function(){emailEl.value=e2.value;});})(); // "Tus datos" → mantiene sincronizado el correo que se envía (#email)
      bindLive('fullName',el_('fullName'));bindLive('phone',el_('phone'));bindLive('cuil',el_('cuil'));bindLive('address',el_('address'));
      bindLive('amount',amountEl);bindLive('term',termEl);bindLive('notes',el_('notes'));
      bindLive('dniPhoto',el_('dniPhoto'));bindLive('cuilPhoto',el_('cuilPhoto'));
      ['ref1Name','ref1Rel','ref1Phone','ref2Name','ref2Rel','ref2Phone','ref3Name','ref3Rel','ref3Phone'].forEach(function(k){bindLive(k,el_(k));});
      ['agreeRepay','agreeMora','agreeConseq','agreeContact','agreeOwnLoan','agreeRefs','agree','agreeData'].forEach(function(k){el_(k).addEventListener('change',function(){checkField(k);});});
      function clearErrors(keys){keys.forEach(function(k){setErr(k,'',el_(k));});}

      // Cuenta de destino: por defecto es la del solicitante; si elige la de un tercero, los
      // datos del titular pasan a ser obligatorios. "Efectivo" no requiere cuenta ni titular.
      var THIRD_KEYS=['holderName','holderDni','holderEmail','holderPhone','holderDniFront','holderDniBack'];
      function payNeedsAccount(){var pm=el_('payMethod');return !!pm&&pm.value!=='Efectivo';}
      function isThirdParty(){var r=document.querySelector('input[name="acctOwn"]:checked');return !!r&&r.value==='no';}
      function applyAcct(){
        var wrap=el_('payAcctWrap'),tp=el_('thirdParty'),need=payNeedsAccount();
        if(wrap)wrap.style.display=need?'':'none';
        setRequired(el_('payDetails'),need);
        var star=el_('rqPayDetails');if(star)star.style.display=need?'inline':'none';
        if(!need)clearErrors(['payDetails','acctOwn']);
        var third=need&&isThirdParty();
        if(tp)tp.style.display=third?'':'none';
        THIRD_KEYS.forEach(function(k){setRequired(el_(k),third);});
        if(!third)clearErrors(THIRD_KEYS);
      }
      bindLive('payDetails',el_('payDetails'));
      ['holderName','holderDni','holderEmail','holderPhone','holderDniFront','holderDniBack'].forEach(function(k){bindLive(k,el_(k));});
      (function(){var pm=el_('payMethod');if(pm)pm.addEventListener('change',applyAcct);
        Array.prototype.forEach.call(document.querySelectorAll('input[name="acctOwn"]'),function(r){r.addEventListener('change',applyAcct);});
        applyAcct();})();

      // Requerido dinámico por modo.
      function setRequired(el,on){if(!el)return;if(on)el.setAttribute('required','required');else el.removeAttribute('required');}
      function markReqStars(on){['rqName','rqPhone','rqCuil','rqAddr','rqDni','rqDorso'].forEach(function(id){var e=document.getElementById(id);if(e)e.style.display=on?'inline':'none';});}
      // Referencias: pre-rellena los campos con los datos guardados; siempre editables.
      function applyRefs(r){
        var refs=el_('references'),note=el_('refsNote');
        refs.style.display='';el_('reuseRefs').value='';
        if(r&&r.found&&r.hasRefs&&r.client){
          var c=r.client;
          el_('ref1Name').value=c.ref1Name||'';el_('ref1Rel').value=c.ref1Rel||'';el_('ref1Phone').value=c.ref1Phone||'';
          el_('ref2Name').value=c.ref2Name||'';el_('ref2Rel').value=c.ref2Rel||'';el_('ref2Phone').value=c.ref2Phone||'';
          el_('ref3Name').value=c.ref3Name||'';el_('ref3Rel').value=c.ref3Rel||'';el_('ref3Phone').value=c.ref3Phone||'';
          note.style.display='block';
          note.innerHTML=r.hasRef3
            ?'<b>Referencias en archivo</b> — podés actualizarlas si cambiaron.'
            :'<b>Referencias en archivo</b> — agregá una <b>tercera referencia</b> para continuar; las dos primeras podés actualizarlas si cambiaron.';
        }else{
          el_('ref1Name').value='';el_('ref1Rel').value='';el_('ref1Phone').value='';
          el_('ref2Name').value='';el_('ref2Rel').value='';el_('ref2Phone').value='';
          el_('ref3Name').value='';el_('ref3Rel').value='';el_('ref3Phone').value='';
          note.style.display='none';
        }
      }
      // El correo se fija en el paso 1 (identificación); en "Tus datos" se muestra de solo lectura.
      function beforeAdvance_(s){ return true; }

      // Paso 1 (Identificación): valida correo+DNI y consulta el cliente en el servidor.
      var identified=false;
      [emailEl,dniEl].forEach(function(el){ if(el) el.addEventListener('input',function(){ identified=false; }); });
      function runLookup(){
        lookupMsg.style.display='none';
        var okE=checkField('email'),okD=checkField('dni');
        if(!okE||!okD){(okE?dniEl:emailEl).focus();return;}
        var nb=document.getElementById('nextBtn'); if(nb){nb.disabled=true;nb.textContent='Verificando…';}
        google.script.run.withSuccessHandler(onLookup).withFailureHandler(function(e){
          if(nb){nb.disabled=false;nb.textContent='Verificar y continuar →';}
          lookupMsg.style.background='#fdecec';lookupMsg.style.color='#a01c1c';lookupMsg.textContent=(e.message||e);lookupMsg.style.display='block';
        }).lookupClienteForIntake(emailEl.value.trim(),dniEl.value.trim());
      }
      function onLookup(r){
        var nb=document.getElementById('nextBtn'); if(nb){nb.disabled=false;nb.textContent='Verificar y continuar →';}
        // El servidor revalida el formato; si algo falla, mostralo junto al campo (seguimos en el paso 1).
        if(!r.dniValid){setErr('dni',r.dniMsg,dniEl);dniEl.focus();return;}
        if(!r.emailValid){setErr('email',r.emailMsg,emailEl);emailEl.focus();return;}
        if(r.blocked){ // V-33 — cliente bloqueado: mensaje genérico, no se avanza del paso 1
          lookupMsg.style.background='#fdecec';lookupMsg.style.color='#a01c1c';
          lookupMsg.textContent=r.blockedMsg||'No es posible procesar solicitudes para este cliente.';
          lookupMsg.style.display='block';
          return;
        }
        if(r.conflict){
          if(r.conflictField==='dni'){setErr('dni','Este DNI ya está registrado con otro correo. Ingresá el correo registrado.',dniEl);dniEl.focus();}
          else{setErr('email','Este correo ya está registrado con otro DNI.',emailEl);emailEl.focus();}
          return;
        }
        clearErrors(['email','dni']);
        var cuilWrap=el_('cuil').closest('div');
        if(r.found){
          modeEl.value='existing';clientIdEl.value=r.client.clientId;
          welcome.className='welcome ret';
          (function(){
            var nm=esc(r.client.name);
            var lvl=r.level||'Inicial',isIni=(lvl==='Inicial');
            var total=(r.maxLevelNum>0)?r.maxLevelNum:0;                      // una estrella por nivel de la escalera (p. ej. 7)
            var filled=isIni?0:Math.max(0,Math.min(total,r.levelNum||0));     // llenas = nivel actual (sin comprimir a 5)
            var starCol=r.hasArrears?'#fca5a5':r.atMaxLevel&&!isIni?'#86efac':'#fbbf24';
            var stars='';for(var si=1;si<=total;si++)stars+='<span style="color:'+(si<=filled?starCol:'rgba(255,255,255,0.18)')+';font-size:15px;line-height:1">'+(si<=filled?'★':'☆')+'</span>';
            var badge='<span style="display:inline-flex;align-items:center;gap:4px;vertical-align:middle"><span style="font-size:11px;color:'+starCol+';font-weight:600">'+esc(lvl)+'</span><span style="display:inline-flex;gap:1px;letter-spacing:1px">'+stars+'</span></span>';
            var ps='font-size:12px;padding:3px 9px;border-radius:8px;background:rgba(255,255,255,0.09)';
            var limitP='<span style="'+ps+'">💰 '+esc(r.maxAmountFmt)+'</span>';
            var sc=r.settledCount||0,hist;
            if(r.hasArrears)            hist='<span style="'+ps+';color:#fca5a5">⚠ Deuda vencida</span>';
            else if(sc===0)             hist='<span style="'+ps+';color:#94a3b8">Primera solicitud</span>';
            else if(r.levelDropped||r.levelReset) hist='<span style="'+ps+';color:#fcd34d">'+(sc===1?'1 pago':sc+' pagos')+' · atraso</span>';
            else                        hist='<span style="'+ps+';color:#86efac">✓ '+(sc===1?'1 pago':sc+' pagos')+'</span>';
            var ac=r.activeLoans||0;
            var actP=ac>0?'<span style="'+ps+'">'+(ac===1?'1 activo':ac+' activos')+'</span>':'<span style="'+ps+';color:#94a3b8">Sin activos</span>';
            // Línea de incentivo: vincula el pago puntual con el próximo límite concreto.
            var nx=r.nextMax>0?fmt(r.nextMax):'',tip='',tipCol='#a5f3fc';
            if(r.hasArrears){
              tip='⚠ Regularizá tu deuda para recuperar tu límite.'; tipCol='#fca5a5';
            } else if(r.atMaxLevel&&!isIni){
              tip='🏆 Tenés el límite máximo. Seguí pagando a tiempo para conservarlo.'; tipCol='#86efac';
            } else if((r.levelDropped||r.levelReset)&&nx){
              tip='↑ Un pago a tiempo te recupera un nivel → '+nx+'.'; tipCol='#fcd34d';
            } else if(sc===0&&nx){
              tip='⭐ Pagá a tiempo y tu próximo límite sube a '+nx+'.';
            } else if(nx&&nx!==esc(r.maxAmountFmt)){
              tip='⭐ Pagá a tiempo y tu próximo límite sube a '+nx+'.';
            }
            welcome.innerHTML=
              '<div style="display:flex;align-items:center;gap:7px;margin-bottom:5px"><b>¡Hola de nuevo, '+nm+'!</b>'+badge+'</div>'+
              '<div style="display:flex;gap:5px;flex-wrap:wrap;margin-bottom:'+(tip?'4':'0')+'px">'+limitP+hist+actP+'</div>'+
              (tip?'<div style="font-size:12px;color:'+tipCol+';line-height:1.4">'+tip+'</div>':'');
          })();
          el_('fullName').value=r.client.name||'';
          el_('phone').value=r.client.phone||'';
          el_('cuil').value=r.client.cuil||'';cuilWrap.style.display='';el_('address').value=r.client.address||'';
          (function(){var ei2=document.getElementById('email2');if(ei2)ei2.value=emailEl.value;})();
          // Precarga alias/CBU/CVU de la última solicitud para que el cliente no lo reingrese.
          (function(){
            var pm=r.client&&r.client.payMethod?r.client.payMethod:'';
            if(!pm)return;
            var sep=pm.indexOf(' — '),pmSel=sep>=0?pm.slice(0,sep).trim():pm,pmDet=sep>=0?pm.slice(sep+3).trim():'';
            var pmEl=el_('payMethod');
            if(pmEl&&pmSel){for(var i=0;i<pmEl.options.length;i++){if(pmEl.options[i].value===pmSel){pmEl.selectedIndex=i;break;}}pmEl.dispatchEvent(new Event('change'));}
            var pdEl=el_('payDetails');if(pdEl&&pmDet){pdEl.value=pmDet;}
          })();
          applyRefs(r);
        }else{
          modeEl.value='new';clientIdEl.value='';
          welcome.className='welcome newc';
          welcome.innerHTML='<b>Cliente nuevo.</b> Completá todos los datos para procesar tu primera solicitud.'+
            '<div style="margin-top:5px;font-size:12.5px;line-height:1.4">⭐ Pagá a tiempo y en tu próxima solicitud vas a poder pedir más: así arranca la escalera de niveles.</div>';
          el_('fullName').value='';el_('phone').value='';el_('cuil').value='';cuilWrap.style.display='';el_('address').value='';
          (function(){var ei2=document.getElementById('email2');if(ei2)ei2.value=emailEl.value;})();
          applyRefs(r);
        }
        ['fullName','phone','address','cuil','dniPhoto','cuilPhoto'].forEach(function(id){ setRequired(el_(id),true); });
        markReqStars(true);
        renderLimit(r); // V-32 — muestra y aplica el límite del prestatario según su historial
        identified=true;
        showStep(2); // identificación OK → avanzar a "Tus datos"
      }

      // Monto: agrupación de miles + cálculo.
      amountEl.addEventListener('input',function(){
        if(OFFER)return; // monto fijo por la oferta (readonly); no recalcular ni reescribir
        var d=amountEl.value.replace(/[^0-9]/g,'').replace(/^0+/,'');
        amountEl.value=d?groupNum(d):'';recalc();updateAmountWords();
      });
      function parseAmount(v){var d=String(v==null?'':v).replace(/[^0-9]/g,'');return d?parseInt(d,10):0;}
      // Info fija por plazo (réplica de termInfoForDays_ del servidor).
      // Cuotas manejables del tramo grande (réplica de bigTierCuotas_): clamp(ceil(total/objetivo),3,6).
      function bigCuotas(total){ var n=Math.ceil((total||0)/CUOTA_TARGET); return Math.min(6,Math.max(3,n||3)); }
      // Info por plazo (réplica de termInfoForDays_). El cronograma sigue el PLAZO, no el monto:
      // 15/30 días = 1 pago; 90 días = 3 cuotas mensuales. Los planes se agregan sólo explícitamente.
      function infoForDays(d,a){ d=parseInt(d,10);
        if(d===15) return {days:15,rate:0.25,cuotas:1,cadence:'once'};
        if(d===30) return {days:30,rate:0.5,cuotas:1,cadence:'once'};
        return {days:90,rate:1,cuotas:3,cadence:'monthly'}; }
      // Plazos permitidos por monto: ≤T1MAX → [15,30] (elige); ≤T2MAX → [30] (1 pago); >T2MAX → [90] (3 cuotas).
      function allowedDays(a){ if(!(a>0)) return []; if(a>MAXAMT) return null; if(a<=T1MAX) return [15,30]; if(a<=T2MAX) return [30]; return [90]; }
      function recalc(){
        // "term" es un campo OCULTO que fija el monto/elección; al setearlo por código no dispara
        // eventos, así que su error no se limpia solo. Tras recalcular, si el error está visible lo
        // revalidamos (se limpia al corregir el monto; se actualiza si sigue inválido).
        try {
        if(OFFER){ // monto/plazo FIJOS por la oferta: no se deriva ni se elige el plazo
          try{ amountEl.value=groupNum(String(OFFER.m)); }catch(e){}
          termEl.value=String(OFFER.p);
          var tvO=el_('termView'), tcO=el_('termChoice'), tiO=infoForDays(OFFER.p,OFFER.m);
          if(tcO) tcO.style.display='none';
          if(tvO){ tvO.style.display='block'; tvO.style.color='#7bd389';
            tvO.textContent='Plazo: '+OFFER.p+' días ('+Math.round(tiO.rate*100)+'% de interés) — fijado por tu oferta'; }
          var totO=OFFER.m*(1+tiO.rate), cuoO=totO/tiO.cuotas;
          calc.style.display='block';
          calc.innerHTML='Interés: <b>'+fmt(OFFER.m*tiO.rate)+'</b><br>Total a devolver: <b>'+fmt(totO)+'</b><br>Repago: <b>'+(tiO.cuotas===1?('1 pago de '+fmt(totO)):(tiO.cuotas+' cuotas de '+fmt(cuoO)))+'</b>';
          return;
        }
        var a=parseAmount(amountEl.value), tv=el_('termView'), tc=el_('termChoice'), sel=el_('term15o30');
        var al=allowedDays(a);
        if(al&&al.length===0){ termEl.value=''; tc.style.display='none'; tv.style.display='block'; calc.style.display='none'; tv.textContent='Ingresá el monto para ver el plazo y las cuotas.'; tv.style.color='#9fb2d0'; return; }
        if(al===null){ termEl.value=''; tc.style.display='none'; tv.style.display='block'; calc.style.display='none'; tv.textContent=(MAXAMT<LOANMAX?'Tu límite actual es ':'El monto máximo por préstamo es ')+fmt(MAXAMT)+'.'; tv.style.color='#ff8f8f'; return; }
        var days;
        if(al.length>1){ // tramo chico: el cliente elige 15 o 30
          tc.style.display='block'; tv.style.display='none';
          if(al.indexOf(parseInt(sel.value,10))<0) sel.value=String(al[0]);
          days=parseInt(sel.value,10);
        } else { // forzado
          tc.style.display='none'; tv.style.display='block';
          days=al[0];
          tv.textContent='Plazo: '+days+' días ('+Math.round(infoForDays(days).rate*100)+'% de interés)'; tv.style.color='#f0c070';
        }
        termEl.value=String(days);
        var ti=infoForDays(days, a), total=a*(1+ti.rate), cuota=total/ti.cuotas;
        var sched=ti.cuotas===1 ? ('1 pago de '+fmt(total)+' — '+cuotaDatesTxt(1,ti.days))
          : (ti.cuotas+' cuotas de '+fmt(cuota)+' — '+cuotaDatesTxt(ti.cuotas,90));
        calc.style.display='block';
        calc.innerHTML='Interés: <b>'+fmt(a*ti.rate)+'</b><br>Total a devolver: <b>'+fmt(total)+'</b><br>Repago: <b>'+sched+'</b>';
        } finally {
          var et=document.getElementById('e_term'); if(et&&et.classList.contains('show')) checkField('term');
        }
      }
      // Al cambiar la elección de plazo (tramo chico), recalcular.
      (function(){ var s=document.getElementById('term15o30'); if(s) s.addEventListener('change',recalc); })();
      // Oferta pre-aprobada: fija y muestra monto/plazo apenas carga (campo monto ya es readonly).
      if(OFFER){ try{ amountEl.readOnly=true; }catch(e){} recalc(); }

      // V-32 — refleja el límite del prestatario (escalera de graduación) en el formulario:
      // banner con su tope actual, tarjeta de nivel explicativa, y atenúa los tramos por encima.
      function renderLimit(r){
        if(OFFER){ recalc(); return; } // en modo oferta el tope lo fija la oferta, no la graduación
        MAXAMT=(r&&r.maxAmount>0)?r.maxAmount:LOANMAX;
        var banner=document.getElementById('maxBanner');
        if(banner){
          // Identificado → la tarjeta de nivel (abajo) muestra límite + motivo + cómo subir, así
          // que ocultamos el aviso naranja genérico para no repetir el monto.
          if(r){ banner.style.display='none'; }
          else { banner.style.display=''; banner.innerHTML='⚠️ <b>Monto máximo por préstamo: '+fmt(LOANMAX)+'</b>'; }
        }
        renderLevelInfo(r);
        function dim(id,off){var li=document.getElementById(id); if(!li)return; li.style.opacity=off?'0.4':'';
          var tag=li.querySelector('.tierTag');
          if(off&&!tag){tag=document.createElement('span');tag.className='tierTag';tag.style.cssText='color:#a06000;font-style:italic;font-weight:normal';tag.textContent=' — disponible al ampliar tu límite';li.appendChild(tag);}
          else if(!off&&tag){tag.parentNode.removeChild(tag);}
        }
        dim('tierLi2', MAXAMT<=T1MAX);
        dim('tierLi3', MAXAMT<=T2MAX);
        recalc();
      }

      // Tarjeta de nivel: explica de forma breve y amable en qué nivel está el cliente, por qué
      // (subió por buen historial, bajó por un atraso, o llegó al máximo) y qué hacer para subir.
      // Discreta: aparece recién al identificarse y trae un desplegable con "cómo funcionan".
      function renderLevelInfo(r){
        var box=document.getElementById('levelInfo'); if(!box) return;
        if(!r){ box.style.display='none'; return; }
        var lvl=r.level||'Inicial', isIni=(lvl==='Inicial'), maxN=r.maxLevelNum||0;
        var badge=isIni?'Nivel inicial':(lvl+(maxN?(' de '+maxN):''));
        var nextTxt=(r.nextMax>0)?fmt(r.nextMax):'', proveTxt=fmt(MAXAMT);
        // tone: good (verde) · warn (ámbar) · bad (rojo) · max (verde) · neutral (gris)
        var tone, status, action;
        if(r.hasArrears){
          tone='bad';
          status='Tenés una deuda vencida.';
          action='Mientras no la regularices, tu límite vuelve al inicial. Saldala para recuperar tu nivel.';
        } else if(r.atMaxLevel && !isIni){
          tone='max';
          status='¡Llegaste al nivel máximo!';
          action='Tenés el límite más alto disponible ('+fmt(MAXAMT)+'). No hay niveles por encima: seguí pagando a tiempo para conservarlo.';
        } else if(r.levelDropped){
          tone='warn';
          status='Bajaste de nivel por un atraso de pago.';
          action='Para volver a subir, devolvé a tiempo tus próximos préstamos: cada repago puntual te recupera un nivel.';
        } else if(r.levelReset){
          tone='warn';
          status='Un atraso de más de '+LVL_RESET+' días reinició tu escalera al nivel inicial.';
          action='Reconstruí tu historial devolviendo a tiempo; cada préstamo puntual te hace subir de nuevo.';
        } else if(!isIni){
          tone='good';
          status='Tu límite está ampliado por tu buen historial de pagos.';
          action='Para pasar al próximo tramo'+(nextTxt?(' (hasta '+nextTxt+')'):'')+': devolvé a tiempo un préstamo de al menos '+proveTxt+' y sumá un repago puntual más.';
        } else {
          tone='neutral';
          status=(r.found?'Estás en el nivel inicial.':'¡Bienvenido/a! Empezás en el nivel inicial.');
          action='Devolviendo a tiempo un préstamo de al menos '+proveTxt+' subís de nivel y accedés a montos y plazos mayores (muchos préstamos chicos no suman).';
        }
        var pal={bad:['rgba(255,107,107,.18)','#ff9a9a'],warn:['rgba(232,163,61,.18)','#f0c070'],good:['rgba(53,199,90,.18)','#7ee29a'],max:['rgba(53,199,90,.18)','#7ee29a'],neutral:['rgba(255,255,255,.1)','#cdd9ee']};
        var p=pal[tone]||pal.neutral;
        var rules='Tu <b>límite</b> crece con tu historial: devolvé a tiempo y subís de nivel (más monto y mejores plazos). '+
          'Si pagás tarde, tu nivel cambia según cuánto te atrases: hasta <b>'+LVL_FREEZE+' días</b> se <b>congela</b>, de <b>'+(LVL_FREEZE+1)+' a '+LVL_RESET+' días</b> <b>baja uno</b> (recuperable), '+
          'más de <b>'+LVL_RESET+' días</b> o una <b>deuda vencida</b> te devuelven al <b>inicial</b>. El recargo por mora corre aparte, desde el primer día.';
        box.innerHTML=
          '<div style="border:1px solid rgba(255,255,255,.12);background:rgba(255,255,255,.05);border-radius:10px;padding:9px 12px">'+
            '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap">'+
              '<span style="display:inline-block;padding:2px 10px;border-radius:999px;background:'+p[0]+';color:'+p[1]+';font-weight:700;font-size:12px">'+esc(badge)+'</span>'+
              '<span style="color:#9fb2d0;font-size:13px">Límite actual: <b style="color:#e8a33d">'+fmt(MAXAMT)+'</b></span>'+
            '</div>'+
            '<div style="margin-top:6px;font-size:13px;line-height:1.5;color:'+p[1]+';font-weight:600">'+esc(status)+'</div>'+
            '<div style="margin-top:2px;font-size:13px;line-height:1.5;color:#c7d4e8">'+esc(action)+'</div>'+
            '<details style="margin-top:7px"><summary style="cursor:pointer;color:#e8a33d;font-weight:600;font-size:12px">¿Cómo funcionan los niveles?</summary>'+
              '<div style="margin-top:5px;font-size:12.5px;line-height:1.55;color:#9fb2d0">'+rules+'</div>'+
            '</details>'+
          '</div>';
        box.style.display='block';
      }

      // Valida todo el formulario y enfoca el primer error.
      function validateAll(){
        // Todos los campos son obligatorios, sea cliente nuevo o existente.
        var reusing=el_('reuseRefs')&&el_('reuseRefs').value==='1';
        var refKeys=reusing?[]:['ref1Name','ref1Rel','ref1Phone','ref2Name','ref2Rel','ref2Phone','ref3Name','ref3Rel','ref3Phone'];
        var keys=['email2','dni','fullName','phone','cuil','address'].concat(refKeys)
          .concat(['amount','term','notes','agreeRepay','agreeMora','agreeConseq','agreeContact','agreeOwnLoan','agreeRefs','agree','agreeData','dniPhoto','cuilPhoto']);
        if(payNeedsAccount()){ keys=keys.concat(['payDetails','acctOwn']); if(isThirdParty()) keys=keys.concat(THIRD_KEYS); } // cuenta de destino / titular
        var firstBad=null;
        keys.forEach(function(k){if(!checkField(k)&&!firstBad)firstBad=k;});
        if(firstBad){var t=el_(firstBad)||document.getElementById('e_'+firstBad);
          if(t){if(t.focus)try{t.focus();}catch(_){}if(t.scrollIntoView)t.scrollIntoView({block:'center',behavior:'smooth'});}}
        return !firstBad;
      }

      /* ===== Barra de progreso (muestra la acción y el porcentaje) ===== */
      var pbarFill=document.getElementById('pbarFill'),loadPhase=document.getElementById('loadPhase'),loadPct=document.getElementById('loadPct'),progTimer=null,progVal=0;
      function setProgress(pct,phase){progVal=Math.max(0,Math.min(100,Math.round(pct)));if(pbarFill)pbarFill.style.width=progVal+'%';if(loadPct)loadPct.textContent=progVal+'%';if(phase&&loadPhase)loadPhase.textContent=phase;}
      function startProgress(){var phases=[[8,'Validando los datos…'],[30,'Subiendo las fotos del DNI…'],[58,'Guardando la solicitud…'],[80,'Registrando al cliente…'],[92,'Enviando los correos…']],i=1;setProgress(phases[0][0],phases[0][1]);clearInterval(progTimer);
        progTimer=setInterval(function(){if(i<phases.length){setProgress(phases[i][0],phases[i][1]);i++;}else if(progVal<96){setProgress(progVal+1);}},700);}
      function stopProgress(){clearInterval(progTimer);progTimer=null;}
      function finishProgress(cb){stopProgress();setProgress(100,'¡Listo!');setTimeout(cb,400);}

      function onSuccess(r){ finishProgress(function(){
        loadingView.style.display='none';
        if(!r||!r.ok){successView.innerHTML='<div style="text-align:center"><div class="check">✓</div><h1 style="color:#38761d">¡Solicitud recibida!</h1><p class="sub">'+esc(r&&r.message?r.message:r)+'</p></div>';successView.style.display='block';return;}
        successView.innerHTML=
          '<div style="text-align:center"><div class="check">&#10003;</div>'+
          '<h1 style="color:#38761d">¡Solicitud recibida!</h1>'+
          '<p class="sub">Gracias, <b>'+esc(r.name)+'</b>'+(r.returning?' — nos alegra tenerte de vuelta':'')+'. Tu solicitud quedó registrada y está pendiente de revisión.</p></div>'+
          '<table class="summary">'+
          '<tr><td class="k">Solicitante</td><td>'+esc(r.name)+' ('+esc(r.clientId)+')</td></tr>'+
          '<tr><td class="k">Correo</td><td>'+esc(r.email)+'</td></tr>'+
          '<tr><td class="k">DNI</td><td>'+esc(r.dni)+'</td></tr>'+
          '<tr><td class="k">Teléfono</td><td>'+esc(r.phone)+'</td></tr>'+
          '<tr><td class="k">Monto solicitado</td><td>'+esc(r.amountFmt)+'</td></tr>'+
          '<tr><td class="k">Plazo</td><td>'+esc(r.termLabel)+' ('+esc(r.ratePct)+' de interés)</td></tr>'+
          '<tr><td class="k">Interés</td><td>'+esc(r.interestFmt)+'</td></tr>'+
          '<tr><td class="k">Total a devolver</td><td><b>'+esc(r.totalFmt)+'</b></td></tr>'+
          '</table>'+
          '<div class="note">Enviamos un correo de confirmación a <b>'+esc(r.email)+'</b>. Revisaremos tu solicitud y nos pondremos en contacto. Podés cerrar esta ventana.</div>'+
          '<div class="note" style="margin-top:8px">⭐ Pagá a tiempo y en tu próxima solicitud vas a poder pedir más. Así funciona la escalera de niveles.</div>';
        successView.style.display='block';
      }); }
      function onFail(err){stopProgress();loadingView.style.display='none';formView.style.display='block';btn.disabled=false;btn.textContent='Enviar solicitud';msg.className='err';msg.style.display='block';msg.textContent=(err.message||err);}
      // Fila de la tabla del popup de confirmación.
      function crow(k,v){return '<tr><td style="padding:5px 8px;border:1px solid #eee;background:#f7f9fc;font-weight:bold;width:42%">'+k+'</td><td style="padding:5px 8px;border:1px solid #eee">'+v+'</td></tr>';}
      var confirmOverlay=document.getElementById('confirmOverlay');
      function showConfirm(){
        var a=parseAmount(amountEl.value),t=parseInt(termEl.value,10);
        if(!(a>0)||!t)return false; // recalc setea termEl.value sólo si el monto es válido
        var ti=infoForDays(t,a),r=ti.rate;
        var interes=a*r,total=a*(1+r),feePct=${lateFeePct},feeDay=total*feePct/100,pct=Math.round(r*100);
        var grace=${moraGrace},capPct=${moraCapPct},feeCap=total*capPct/100;
        function lateTotal(d){return total+Math.min(feeDay*Math.max(0,d-grace),feeCap);} // recargo tras la gracia, con tope
        var d1=grace+1,d2=grace+3,d3=grace+7;
        var cuota=total/ti.cuotas;
        var schedTxt=ti.cuotas===1?('1 pago de <b>'+fmt(total)+'</b> — '+cuotaDatesTxt(1,t)):(ti.cuotas+' cuotas de <b>'+fmt(cuota)+'</b> — '+cuotaDatesTxt(ti.cuotas,90));
        document.getElementById('confirmBody').innerHTML=
          '<p>Estás por solicitar un préstamo de:</p>'+
          '<table style="width:100%;border-collapse:collapse;font-size:13.5px">'+
          crow('Monto','<b>'+fmt(a)+'</b><br><span style="color:#666;font-size:12px;font-style:italic">'+capFirst(numeroALetras(a))+(a===1?' peso':' pesos')+'</span>')+
          crow('Plazo',t+' días')+
          crow('Interés',fmt(interes)+' ('+pct+'%)')+
          crow('Total a devolver','<b>'+fmt(total)+'</b>')+
          crow('Repago',schedTxt)+
          crow('⚠️ Recargo por mora','<span style="color:#7a5200"><b style="color:#b45309">'+feePct+'% por día</b> sobre el total a devolver ('+fmt(feeDay)+' por día) de atraso posterior al vencimiento'+(grace>0?', tras '+grace+' día(s) de gracia':'')+', con tope del '+capPct+'% del total a devolver</span>')+
          crow('Si pagás tarde','<span style="color:#7a5200">'+d1+' días → <b>'+fmt(lateTotal(d1))+'</b><br>'+d2+' días → <b>'+fmt(lateTotal(d2))+'</b><br>'+d3+' días → <b>'+fmt(lateTotal(d3))+'</b></span>')+
          '</table>'+
          '<p style="margin-top:10px;color:#2e7d32;font-size:13px">✅ Si pagás a tiempo, subís de nivel y tu próximo límite crece.</p>'+
          '<p style="margin-top:12px">¿Confirmás que querés pedir este préstamo por <b>'+t+' días</b> a <b>'+pct+'%</b> de interés?</p>';
        warmDeviceCapture(); // PERF: arranca la captura mientras el usuario lee y confirma (se espera menos al enviar)
        confirmOverlay.style.display='flex';
        return true;
      }
      document.getElementById('confirmCancel').addEventListener('click',function(){confirmOverlay.style.display='none';});
      document.getElementById('confirmOk').addEventListener('click',function(){
        confirmOverlay.style.display='none';
        msg.style.display='none';btn.disabled=true;btn.textContent='Subiendo…';formView.style.display='none';loadingView.style.display='block';
        startProgress();
        // PERF: la compresión de fotos y la captura de dispositivo corren EN PARALELO (antes iban en
        // serie: primero la espera de hasta 4 s del dispositivo y RECIÉN DESPUÉS la compresión). La
        // compresión se arranca YA; la captura suele venir pre-encendida (warmDeviceCapture) desde el
        // último paso / la confirmación, así que al llegar acá ya está (casi) lista.
        try{ setProgress(45,'Optimizando las fotos…'); }catch(e){}
        var imgP = compressFormImages(['dniPhoto','cuilPhoto','holderDniFront','holderDniBack']);
        // El envío NUNCA debe quedar colgado por la captura de dispositivo: se corre con un tope de
        // 4 s y, pase lo que pase, se envía (con los datos que haya o vacío). Si la llamada al
        // servidor falla al serializar el formulario, se MUESTRA el error en vez de quedar en 96%.
        var sent=false;
        function enviar(device){ if(sent)return; sent=true;
          try{ var meta = { userAgent: navigator.userAgent, ip: CLIENT_IP, device: device||{}, dwellMs: Date.now()-PAGE_OPEN };
            var dm=document.getElementById('deviceMeta'); if(dm) dm.value=JSON.stringify(meta); }catch(e){}
          // Espera a que la compresión (ya en curso) termine; luego el formulario (con archivos) se
          // envía SOLO (sin 2º parámetro), con deviceMeta/honeypot dentro del propio form.
          imgP.then(function(){
            try{ setProgress(62,'Subiendo la solicitud…'); }catch(e){}
            try{ google.script.run.withSuccessHandler(onSuccess).withFailureHandler(onFail).submitIntakeSmart(f); }
            catch(err){ onFail(err); }
          });
        }
        Promise.race([
          (devCapP || collectDeviceInfo()).catch(function(){ return DEV_INFO||{}; }), // reutiliza la captura pre-encendida
          new Promise(function(res){ setTimeout(function(){ res(DEV_INFO||{}); }, 4000); }) // al vencer, manda lo ya recolectado (no {})
        ]).then(enviar);
      });
      f.addEventListener('submit',function(e){
        e.preventDefault();
        if(!validateAll()){msg.className='err';msg.style.display='block';msg.textContent='Revisá los campos marcados en rojo antes de enviar.';return;}
        msg.style.display='none';
        showConfirm(); // muestra el popup; el envío real ocurre al tocar "Confirmar y enviar"
      });

      /* ===== Asistente por pasos ===== */
      var STEP_KEYS={1:['email','dni'],2:['email2','fullName','phone','cuil','address'],3:['ref1Name','ref1Rel','ref1Phone','ref2Name','ref2Rel','ref2Phone','ref3Name','ref3Rel','ref3Phone'],4:['amount','term','notes'],5:['dniPhoto','cuilPhoto'],6:['agreeRepay','agreeMora','agreeConseq','agreeContact','agreeOwnLoan','agreeRefs','agree','agreeData']};
      var STEP_LABELS={1:'Identificación',2:'Tus datos',3:'Referencias',4:'El préstamo',5:'Documentación',6:'Confirmación'};
      var MAXSTEP=6, curStep=1;
      function stepValid(n){
        var keys=STEP_KEYS[n]||[];
        if(n===3 && el_('reuseRefs') && el_('reuseRefs').value==='1') keys=[]; // referencias en archivo → nada que validar
        if(n===4 && payNeedsAccount()){ keys=keys.concat(['payDetails','acctOwn']); if(isThirdParty()) keys=keys.concat(THIRD_KEYS); } // cuenta de destino / titular
        var firstBad=null;
        keys.forEach(function(k){ if(!checkField(k)&&!firstBad) firstBad=k; });
        if(firstBad){var t=el_(firstBad); if(t){ if(t.focus)try{t.focus();}catch(_){}
          if(t.scrollIntoView)t.scrollIntoView({block:'center',behavior:'smooth'});}}
        return !firstBad;
      }
      function showStep(n){
        n=Math.max(1,Math.min(MAXSTEP,n)); curStep=n;
        if(n===MAXSTEP) warmDeviceCapture(); // PERF: en el último paso ya se enciende la captura de dispositivo
        var steps=document.querySelectorAll('.wstep');
        for(var i=0;i<steps.length;i++){ steps[i].classList.toggle('active', String(steps[i].getAttribute('data-step'))===String(n)); }
        var chips=document.querySelectorAll('#stepper .schip');
        for(var j=0;j<chips.length;j++){ var s=Number(chips[j].getAttribute('data-goto'));
          chips[j].classList.toggle('active', s===n); chips[j].classList.toggle('done', s<n); }
        var sh=document.getElementById('stepHint'); if(sh) sh.textContent='Paso '+n+' de '+MAXSTEP+' — '+STEP_LABELS[n];
        var pf=document.getElementById('progressFill'); if(pf) pf.style.width=Math.round((n-1)/(MAXSTEP-1)*100)+'%';
        var prev=document.getElementById('prevBtn'), next=document.getElementById('nextBtn');
        if(prev) prev.style.display = n>1 ? 'inline-block':'none';
        if(next){ next.style.display = n<MAXSTEP ? 'inline-block':'none'; next.textContent = (n===1 ? 'Verificar y continuar →' : 'Siguiente →'); }
        // El botón "Enviar solicitud" vive dentro del paso 6, así que sólo se ve ahí.
        try{ card.scrollIntoView({block:'start',behavior:'smooth'}); }catch(_){ window.scrollTo(0,0); }
      }
      function goStep(target){
        if(target===curStep) return;
        if(target<=curStep){ showStep(target); return; }          // atrás: siempre permitido
        if(!identified){ showStep(1); return; }                   // sin identificar → sólo el paso 1
        for(var s=curStep;s<target;s++){ if(!stepValid(s)){ showStep(s); return; } } // adelante: valida lo previo
        showStep(target);
      }
      (function(){
        var nb=document.getElementById('nextBtn'), pb=document.getElementById('prevBtn');
        if(nb) nb.addEventListener('click',function(){ if(curStep===1){ runLookup(); } else if(beforeAdvance_(curStep)&&stepValid(curStep)){ showStep(curStep+1); } });
        if(pb) pb.addEventListener('click',function(){ showStep(curStep-1); });
        var chips=document.querySelectorAll('#stepper .schip');
        for(var i=0;i<chips.length;i++){ (function(c){ c.addEventListener('click',function(){ goStep(Number(c.getAttribute('data-goto'))); }); })(chips[i]); }
        showStep(1); // inicia el asistente en "Identificación"
      })();
      /* ===== Splash: arranque seguro empresarial -> handoff al formulario (ES5, autocontenido) ===== */
      (function(){
        function g(id){return document.getElementById(id);}
        var splash=g('splash'), card=g('card');
        var reduce=false;
        try{reduce=window.matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){}
        var fill=g('sbFill'),status=g('sbStatus'),label=g('sbLabel'),lock=g('sbLock'),tick=g('sbTick'),pct=g('sbPct');
        var phrases=['Conexión segura','Verificando','Preparando tu espacio'];
        var done=false;
        function clearWC(){ if(!splash)return;
          var n=splash.querySelectorAll('.sb-ring,.sb-logo,.sb-brk,.sb-field,.sb-fill');
          for(var k=0;k<n.length;k++){n[k].style.willChange='auto';} }
        function reveal(){
          if(done)return; done=true;
          clearWC();
          if(card)card.classList.add('sb-reveal');          // la tarjeta sube a su lugar
          if(splash){ splash.classList.add('hide');
            setTimeout(function(){splash.style.display='none';},reduce?300:560); }
        }
        setTimeout(reveal,6000);                             // FAIL-SAFE: el formulario SIEMPRE se revela
        if(!splash){ reveal(); return; }                     // sin splash -> mostrar el formulario igual
        function pad(v){return v<10?('0'+v):(''+v);}
        if(reduce){
          if(fill)fill.style.transform='scaleX(1)';
          if(label)label.textContent='Listo';
          if(pct)pct.textContent='100%';
          if(lock)lock.className='sb-ico sb-lock';
          if(tick)tick.className='sb-ico sb-tick on';
          setTimeout(reveal,560);
          return;
        }
        var raf=window.requestAnimationFrame||function(cb){return setTimeout(function(){cb(Date.now());},16);};
        var railStart=0,railDur=1500;
        function ramp(now){
          if(!railStart)railStart=now;
          var p=(now-railStart)/railDur;if(p>1)p=1;
          var eased=1-Math.pow(1-p,2);
          if(fill)fill.style.transform='scaleX('+eased.toFixed(3)+')';
          if(pct)pct.textContent=pad(Math.round(eased*100))+'%';
          if(p<1)raf(ramp);
        }
        setTimeout(function(){raf(ramp);},1180);
        function swap(next){
          if(status)status.className='sb-status swap';
          setTimeout(function(){
            if(label)label.textContent=next;
            if(status)status.className='sb-status';
          },240);
        }
        setTimeout(function(){swap(phrases[1]);},1280);
        setTimeout(function(){swap(phrases[2]);},2060);
        setTimeout(function(){
          if(pct)pct.textContent='100%';
          if(label)label.textContent='Listo';
          if(lock)lock.className='sb-ico sb-lock';
          if(tick)tick.className='sb-ico sb-tick on';
        },2720);
        setTimeout(reveal,2800);
      })();
    </script></body></html>`;
}

/**
 * Formulario público de PROSPECTOS (interesados). Se comparte SIEMPRE, haya fondos o no
 * (?page=prospecto, sin pasar por acceptingApplications_). Capta Nombre, CUIL y Teléfono,
 * muestra una animación del logo antes de revelar el formulario, y al enviar replica la
 * captura de dispositivo/antifraude de la firma (logDeviceInfo_ → hoja "Dispositivos").
 * Reutiliza el tema, el encabezado de marca, el honeypot y deviceCaptureJs_().
 */
function prospectoFormHtml_() {
  const lender = esc_(companyName_());
  return `<!DOCTYPE html><html lang="es"><head><base target="_top"><style>
    :root{
      --brand:#1c4587;--brand-600:#16375f;--brand-050:#eaf1fb;
      --ok:#2e7d32;--ok-050:#e8f5e9;--danger:#c62828;--danger-050:#fdecec;
      --ink:#1f2733;--muted:#6b7686;--line:#e4e9f2;--field:#cfd6e4;
      --card:#fff;--radius:16px;--radius-sm:10px;
      --shadow:0 8px 30px rgba(23,55,95,.10),0 1px 3px rgba(23,55,95,.06);
      --ring:0 0 0 3px rgba(28,69,135,.18);
    }
    *{box-sizing:border-box}
    body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;
      background:linear-gradient(180deg,#e9eef7 0,#eef1f7 240px,#eef1f7 100%);margin:0;padding:24px 16px;color:var(--ink);
      -webkit-font-smoothing:antialiased;line-height:1.5}
    .card{max-width:520px;margin:0 auto;background:var(--card);border-radius:var(--radius);padding:22px;box-shadow:var(--shadow);border-top:4px solid var(--brand)}
    @media(min-width:560px){.card{padding:32px 34px}}
    img{max-width:100%;height:auto}
    h1{font-size:22px;font-weight:700;color:var(--brand);margin:0 0 4px;letter-spacing:-.01em}
    .sub{color:var(--muted);margin:0 0 14px;font-size:14px}
    label{display:block;font-weight:600;margin:14px 0 6px;font-size:13px;color:#39424f}
    .req{color:var(--danger);font-weight:700}
    input:not([type=checkbox]):not([type=radio]){width:100%;padding:12px 14px;border:1px solid var(--field);
      border-radius:var(--radius-sm);font-size:15px;color:var(--ink);background:#fff;font-family:inherit;transition:border-color .15s,box-shadow .15s;appearance:none;-webkit-appearance:none}
    input::placeholder{color:#aab2c0}
    input:focus{outline:none;border-color:var(--brand);box-shadow:var(--ring)}
    button{margin-top:22px;width:100%;background:var(--brand);color:#fff;border:0;border-radius:var(--radius-sm);
      padding:14px;font-size:16px;font-weight:700;cursor:pointer;transition:background .15s,transform .05s,box-shadow .15s;box-shadow:0 2px 10px rgba(28,69,135,.28)}
    button:hover{background:var(--brand-600)}
    button:active{transform:translateY(1px)}
    button:disabled{background:#9db4d6;box-shadow:none;cursor:default}
    #msg{margin-top:16px;padding:12px 14px;border-radius:var(--radius-sm);display:none;font-size:14px;border-left:4px solid transparent}
    .err{background:var(--danger-050);color:#a01c1c;border-left-color:var(--danger)}
    .note{background:var(--brand-050);border:1px solid #d5e3f7;border-radius:12px;padding:12px 14px;font-size:13.5px;color:#28517f;margin:4px 0 2px;line-height:1.5}
    .fieldErr{display:none;color:var(--danger);font-weight:500;font-size:12px;margin:5px 0 0}
    .fieldErr.show{display:block}
    input.invalid{border-color:var(--danger);background:var(--danger-050)}
    input.invalid:focus{box-shadow:0 0 0 3px rgba(198,40,40,.15)}
    #successView{display:none;text-align:center}
    .check{width:76px;height:76px;line-height:76px;margin:6px auto 12px;border-radius:50%;background:var(--ok);color:#fff;font-size:42px;text-align:center;box-shadow:0 6px 18px rgba(46,125,50,.35)}
    /* ===== Splash: arranque seguro empresarial ===== */
    #splash{position:fixed;inset:0;z-index:9999;display:flex;flex-direction:column;
      align-items:center;justify-content:center;overflow:hidden;
      background:radial-gradient(130% 120% at 50% 40%,#20467f 0,#163a66 44%,#0f2744 80%,#0b1d35 100%);
      transition:opacity .55s cubic-bezier(.4,0,.2,1),transform .55s cubic-bezier(.4,0,.2,1)}
    #splash.hide{opacity:0;transform:scale(1.045);pointer-events:none}
    #splash .sb-field{position:absolute;inset:-28%;z-index:0;opacity:.42;pointer-events:none;
      background-image:radial-gradient(rgba(255,255,255,.13) 1px,transparent 1.4px);
      background-size:36px 36px;transform:translate3d(0,0,0);animation:sbDrift 32s linear infinite}
    #splash .sb-field.sb-near{opacity:.22;background-size:76px 76px;
      background-image:radial-gradient(rgba(232,163,61,.17) 1.4px,transparent 2px);animation:sbDriftNear 44s linear infinite}
    #splash .sb-vignette{position:absolute;inset:0;z-index:1;pointer-events:none;
      background:radial-gradient(72% 62% at 50% 46%,transparent 0,transparent 52%,rgba(8,20,38,.6) 100%)}
    .sb-stage{position:relative;z-index:2;display:flex;flex-direction:column;align-items:center;text-align:center;padding:0 24px}
    .sb-ring{position:relative;width:138px;height:138px;display:flex;align-items:center;justify-content:center;border-radius:50%}
    .sb-ring::before,.sb-ring::after{content:"";position:absolute;inset:0;border-radius:50%}
    .sb-ring::before{border:1px solid rgba(255,255,255,.16)}
    .sb-bloom{position:absolute;z-index:0;width:196px;height:196px;border-radius:50%;pointer-events:none;
      background:radial-gradient(closest-side,rgba(232,163,61,.4),rgba(232,163,61,.12) 55%,transparent 72%);
      opacity:0;transform:scale(.6);animation:sbBloom 1s cubic-bezier(.22,.9,.26,1) 300ms both}
    .sb-ring::after{
      background:conic-gradient(from -90deg,rgba(255,255,255,0) 0deg,rgba(255,255,255,0) 210deg,rgba(255,255,255,.22) 300deg,rgba(255,255,255,.78) 348deg,rgba(255,255,255,.78) 360deg);
      -webkit-mask:radial-gradient(farthest-side,transparent calc(100% - 2px),#000 calc(100% - 2px));
      mask:radial-gradient(farthest-side,transparent calc(100% - 2px),#000 calc(100% - 2px));
      opacity:0;transform:rotate(0deg);will-change:transform,opacity;animation:sbSweep 1150ms cubic-bezier(.3,.7,.2,1) 120ms both}
    .sb-logo{position:relative;z-index:2;display:inline-flex;align-items:center;justify-content:center;
      line-height:0;opacity:0;transform:scale(.92);filter:blur(5px);will-change:transform,opacity,filter;
      animation:sbLogoIn 560ms cubic-bezier(.2,.8,.2,1) 220ms both}
    .sb-logo>*{position:relative;z-index:1}
    .sb-logo img,.sb-logo span{display:block}
    .sb-sheen{position:absolute;top:-45%;left:-60%;width:52%;height:190%;z-index:2;pointer-events:none;
      border-radius:14px;opacity:0;transform:translateX(0) rotate(18deg);
      background:linear-gradient(90deg,rgba(255,255,255,0) 0,rgba(255,255,255,.12) 38%,rgba(255,255,255,.62) 50%,rgba(255,255,255,.12) 62%,rgba(255,255,255,0) 100%);
      mix-blend-mode:screen;animation:sbSheen 1s cubic-bezier(.42,0,.2,1) 980ms both}
    .sb-brk{position:absolute;width:24px;height:24px;border:1.6px solid rgba(255,255,255,.7);opacity:0;will-change:transform,opacity}
    .sb-brk.tl{top:-15px;left:-15px;border-right:0;border-bottom:0;transform:translate(-16px,-16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1180ms both}
    .sb-brk.tr{top:-15px;right:-15px;border-left:0;border-bottom:0;transform:translate(16px,-16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1240ms both}
    .sb-brk.bl{bottom:-15px;left:-15px;border-right:0;border-top:0;transform:translate(-16px,16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1300ms both}
    .sb-brk.br{bottom:-15px;right:-15px;border-left:0;border-top:0;transform:translate(16px,16px);animation:sbBrk 600ms cubic-bezier(.2,.8,.2,1) 1360ms both}
    .sb-wordmark{margin-top:20px;opacity:0;transform:translateY(12px);animation:sbRise 560ms cubic-bezier(.2,.8,.2,1) 900ms both}
    .sb-wordmark span{color:#fff !important}
    .sb-wordmark span+span{color:#e8a33d !important}
    .sb-tag{margin-top:8px;font-size:13px;letter-spacing:.02em;color:rgba(234,241,251,.74);
      opacity:0;transform:translateY(10px);animation:sbRise 560ms cubic-bezier(.2,.8,.2,1) 1020ms both}
    .sb-track{margin-top:26px;width:216px;max-width:62vw;height:3px;border-radius:3px;
      background:rgba(255,255,255,.14);overflow:hidden;opacity:0;animation:sbFadeIn 420ms ease 1120ms both}
    .sb-fill{height:100%;width:100%;border-radius:3px;background:linear-gradient(90deg,#3f6fb0,#e8a33d);
      transform:scaleX(0);transform-origin:left center;will-change:transform}
    .sb-status{margin-top:13px;height:17px;display:flex;align-items:center;gap:8px;
      font-size:12.5px;font-weight:600;letter-spacing:.01em;color:rgba(234,241,251,.86);
      opacity:0;animation:sbFadeIn 420ms ease 1180ms both}
    .sb-glyph{position:relative;width:14px;height:14px;flex:0 0 14px}
    .sb-glyph svg{display:block;width:14px;height:14px}
    .sb-ico{opacity:0;transform:scale(.6);transition:opacity .22s ease,transform .22s cubic-bezier(.2,.9,.3,1);position:absolute;inset:0}
    .sb-ico.on{opacity:1;transform:scale(1)}
    .sb-ico path,.sb-ico rect{stroke:rgba(234,241,251,.9);stroke-width:1.7;fill:none;stroke-linecap:round;stroke-linejoin:round}
    .sb-tick path{stroke:#e8a33d;stroke-dasharray:22;stroke-dashoffset:22;transition:stroke-dashoffset .32s ease}
    .sb-ico.on .sb-tick-draw{stroke-dashoffset:0}
    .sb-label{transition:opacity .24s ease}
    .sb-status.swap .sb-label{opacity:0}
    .sb-sep{color:rgba(234,241,251,.4)}
    .sb-pct{color:#e8a33d;font-weight:700;font-variant-numeric:tabular-nums;min-width:36px;text-align:right}
    #card{opacity:0;transform:translateY(22px) scale(.986);
      transition:opacity .55s cubic-bezier(.22,.9,.26,1),transform .55s cubic-bezier(.22,.9,.26,1)}
    #card.sb-reveal{opacity:1;transform:translateY(0) scale(1)}
    @keyframes sbDrift{0%{transform:translate3d(0,0,0)}100%{transform:translate3d(-36px,-36px,0)}}
    @keyframes sbDriftNear{0%{transform:translate3d(0,0,0)}100%{transform:translate3d(76px,38px,0)}}
    @keyframes sbSweep{0%{opacity:0;transform:rotate(-20deg)}12%{opacity:1}88%{opacity:1}100%{opacity:0;transform:rotate(345deg)}}
    @keyframes sbBloom{0%{opacity:0;transform:scale(.6)}55%{opacity:1;transform:scale(1.04)}100%{opacity:.78;transform:scale(1)}}
    @keyframes sbLogoIn{0%{opacity:0;transform:scale(.92);filter:blur(5px)}60%{opacity:1;filter:blur(0)}100%{opacity:1;transform:scale(1);filter:blur(0)}}
    @keyframes sbSheen{0%{opacity:0;transform:translateX(0) rotate(18deg)}12%{opacity:1}88%{opacity:1}100%{opacity:0;transform:translateX(330%) rotate(18deg)}}
    @keyframes sbBrk{0%{opacity:0}100%{opacity:1;transform:translate(0,0)}}
    @keyframes sbRise{0%{opacity:0;transform:translateY(12px)}100%{opacity:1;transform:translateY(0)}}
    @keyframes sbFadeIn{0%{opacity:0}100%{opacity:1}}
    @media(prefers-reduced-motion:reduce){
      #splash{transition:opacity .3s ease;background:radial-gradient(120% 120% at 50% 42%,#20467f,#0f2744)}
      #splash.hide{transform:none}
      #splash .sb-field,.sb-bloom,.sb-ring::after,.sb-sheen,.sb-brk{animation:none}
      #splash .sb-field,#splash .sb-field.sb-near{opacity:0}
      .sb-ring::after,.sb-sheen{opacity:0}
      .sb-bloom{opacity:.55;transform:none}
      .sb-brk{opacity:1;transform:translate(0,0)}
      .sb-logo{animation:none;opacity:1;transform:none;filter:none}
      .sb-wordmark,.sb-tag,.sb-track,.sb-status{animation:none;opacity:1;transform:none}
      .sb-fill{transform:scaleX(1)}
      .sb-ico{transition:none}.sb-tick path{transition:none}.sb-label{transition:none}
      #card{transition:opacity .3s ease}
      #card,#card.sb-reveal{transform:none}
      button:active{transform:none}}
    </style></head><body>
    <div id="splash" role="presentation">
      <div class="sb-field" aria-hidden="true"></div>
      <div class="sb-field sb-near" aria-hidden="true"></div>
      <div class="sb-vignette" aria-hidden="true"></div>
      <div class="sb-stage">
        <div class="sb-ring">
          <div class="sb-bloom" aria-hidden="true"></div>
          <div class="sb-logo">
            <div class="sb-sheen" aria-hidden="true"></div>
            <span class="sb-brk tl" aria-hidden="true"></span>
            <span class="sb-brk tr" aria-hidden="true"></span>
            <span class="sb-brk bl" aria-hidden="true"></span>
            <span class="sb-brk br" aria-hidden="true"></span>
            ${brandBadge_(96, false)}
          </div>
        </div>
        <div class="sb-wordmark" aria-hidden="true">${brandWordmark_(28)}</div>
        <div class="sb-tag" aria-hidden="true">${esc_(BRAND.tag)}</div>
        <div class="sb-track" aria-hidden="true"><div class="sb-fill" id="sbFill"></div></div>
        <div class="sb-status" id="sbStatus">
          <span class="sb-glyph" aria-hidden="true">
            <span class="sb-ico sb-lock on" id="sbLock"><svg viewBox="0 0 16 16"><rect x="3.5" y="7" width="9" height="6.5" rx="1.3"></rect><path d="M5.3 7V5.2a2.7 2.7 0 0 1 5.4 0V7"></path></svg></span>
            <span class="sb-ico sb-tick" id="sbTick"><svg viewBox="0 0 16 16"><path class="sb-tick-draw" d="M3.5 8.4 L6.6 11.4 L12.4 5"></path></svg></span>
          </span>
          <span class="sb-label" id="sbLabel" role="status" aria-live="polite">Conexión segura</span>
          <span class="sb-sep" aria-hidden="true">/</span>
          <span class="sb-pct" id="sbPct" aria-hidden="true">00%</span>
        </div>
      </div>
    </div>
    <div class="card" id="card">${brandHeaderHtml_()}
      ${clientThemeCss_()}
      <div id="formView">
        <style>
          /* --- Productos: plazos e interés --- */
          .pprod{margin:14px 0 2px;padding:14px 16px;border:1px solid rgba(255,255,255,.12);border-radius:14px;background:rgba(255,255,255,.04)}
          .pprod-h{font-size:14px;font-weight:800;color:#fff;margin-bottom:4px}
          .prow{display:flex;justify-content:space-between;align-items:center;padding:9px 0;border-top:1px solid rgba(255,255,255,.08);font-size:15px;color:#eaf1fb}
          .prow:first-of-type{border-top:0}
          .prow b{color:#f0c070;font-size:17px;font-weight:800}
          .pprod-f{margin-top:8px;font-size:11.5px;color:#9fb2d0;line-height:1.45}
          /* --- Niveles: tu límite crece (versión simple) --- */
          .phow{margin:12px 0 2px;padding:14px 16px;border:1px solid rgba(232,163,61,.3);border-radius:14px;background:rgba(232,163,61,.06)}
          .phow-h{font-size:14px;font-weight:800;color:#fff;margin-bottom:10px}
          .pladder{display:flex;align-items:stretch;gap:8px;flex-wrap:wrap}
          .prung{flex:1;min-width:120px;text-align:center;padding:10px 8px;border-radius:12px;font-weight:800;font-size:17px;line-height:1.1}
          .prung small{display:block;font-weight:700;font-size:10px;margin-top:3px;letter-spacing:.04em}
          .prung.start{background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.18);color:#eaf1fb}
          .prung.start small{color:#9fb2d0}
          .prung.max{background:#e8a33d;color:#0b1d35}
          .prung.max small{color:rgba(11,29,53,.72)}
          .parrow{display:flex;flex-direction:column;align-items:center;justify-content:center;min-width:78px;font-size:11.5px;font-weight:800;color:#f0c070;text-align:center;line-height:1.2}
          .phow-f{margin-top:10px;font-size:12.5px;color:#f0d9b0;line-height:1.5}
          .phow-f b{color:#ffcf87}
          /* --- Calculadora (colapsable, cerrada por defecto) --- */
          details.pcalc-wrap{margin:16px 0 2px;border:1px solid rgba(255,255,255,.12);border-radius:14px;background:rgba(255,255,255,.04);overflow:hidden}
          summary.pcalc-sum{list-style:none;cursor:pointer;padding:14px 16px;display:flex;align-items:center;justify-content:space-between;font-weight:700;font-size:15px;color:#fff;user-select:none}
          summary.pcalc-sum::-webkit-details-marker{display:none}
          summary.pcalc-sum .pchev{color:#9fb2d0;font-size:13px;transition:transform .2s}
          details[open] summary.pcalc-sum .pchev{transform:rotate(180deg)}
          .pcbody{padding:0 16px 16px}
          .phint{font-size:12.5px;color:#9fb2d0;margin:0 0 10px;line-height:1.45}
          .pcbody .q{font-weight:600;font-size:13px;color:#cdd9ee;margin:14px 0 6px}
          #pamt{padding:14px;font-size:24px;font-weight:800;text-align:center;letter-spacing:.3px;color:#f0c070!important}
          .pterms{display:flex;gap:8px;margin-top:2px}
          .pterm{flex:1;padding:12px 4px;border:2px solid rgba(255,255,255,.16);border-radius:12px;background:rgba(255,255,255,.04);
            color:#eaf1fb;font-weight:700;font-size:15px;text-align:center;cursor:pointer;user-select:none;line-height:1.15;
            transition:border-color .15s,background .15s,transform .05s}
          .pterm small{display:block;font-weight:700;font-size:12px;color:#9fb2d0;margin-top:3px}
          .pterm:hover{background:rgba(232,163,61,.12);border-color:rgba(232,163,61,.55)}
          .pterm:active{transform:translateY(1px)}
          .pterm.sel{background:#e8a33d;border-color:#e8a33d;color:#0b1d35}
          .pterm.sel small{color:rgba(11,29,53,.72)}
          .pterm:focus-visible{outline:2px solid #e8a33d;outline-offset:2px}
          .pres{display:none;margin-top:14px;padding:14px 16px;border-radius:12px;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.12)}
          .pres .r{display:flex;justify-content:space-between;align-items:baseline;font-size:14px;color:#cdd9ee;padding:3px 0}
          .pres .r b{color:#eaf1fb;font-variant-numeric:tabular-nums}
          .pres .tot{border-top:1px dashed rgba(255,255,255,.18);margin-top:8px;padding-top:10px}
          .pres .tot span{font-size:15px;font-weight:700;color:#fff}
          .pres .tot b{font-size:20px;font-weight:800;color:#f0c070}
          .psched{margin-top:9px;font-size:12.5px;color:#9fb2d0;line-height:1.45}
          .pmax{display:none;margin-top:12px;padding:10px 12px;border-radius:10px;background:rgba(232,163,61,.12);
            border:1px solid rgba(232,163,61,.5);color:#f0c070;font-size:13px;font-weight:600}
          .pmax b{color:#ffcf87}
          .pfine{margin-top:11px;font-size:11.5px;color:#8ea2c2;line-height:1.45}
        </style>
        <h1>Pedí tu préstamo</h1>
        <p class="sub">Rápido y simple. <b>Cuanto mejor pagás, más te prestamos.</b> 🚀</p>

        <div class="pprod">
          <div class="pprod-h">⏱️ Nuestros plazos</div>
          <div class="prow"><span>15 días</span><b>25%</b></div>
          <div class="prow"><span>30 días</span><b>50%</b></div>
          <div class="prow"><span>Más de 30 días</span><b>100%</b></div>
          <div class="pprod-f">El interés es sobre lo que pedís. Más de 30 días son 90 días, en 3 cuotas.</div>
        </div>

        <div class="phow">
          <div class="phow-h">🚀 Tu límite crece pagando a tiempo</div>
          <div class="pladder">
            <span class="prung start">${fmtMoney_(settingMoney_('Límite inicial (préstamo nuevo)', 150000))}<small>EMPEZÁS</small></span>
            <span class="parrow">+${fmtMoney_(settingMoney_('Incremento de graduación', 50000))}<br>por nivel ▸</span>
            <span class="prung max">${fmtMoney_(loanMax_())}<small>TU TECHO</small></span>
          </div>
          <div class="phow-f">Pagá a tiempo y subís de nivel. Si te atrasás, <b>bajás</b> y se suma <b>mora</b>.</div>
        </div>

        <details class="pcalc-wrap">
          <summary class="pcalc-sum"><span>🧮 Calculá cuánto pagarías</span><span class="pchev">▾</span></summary>
          <div class="pcbody">
            <div class="phint">Cálculo orientativo. Monto máximo: <b style="color:#f0c070">${fmtMoney_(loanMax_())}</b>.</div>
            <div class="q">1) ¿Cuánto querés? 💰</div>
            <input id="pamt" type="text" inputmode="numeric" autocomplete="off" placeholder="Ej: 100.000">
            <div class="q">2) ¿En cuánto tiempo lo devolvés? 📅</div>
            <div class="pterms">
              <div class="pterm" role="button" tabindex="0" data-days="15">15 días<small>+ 25%</small></div>
              <div class="pterm" role="button" tabindex="0" data-days="30">30 días<small>+ 50%</small></div>
              <div class="pterm" role="button" tabindex="0" data-days="90">90 días<small>+ 100%</small></div>
            </div>
            <div class="pres" id="pres">
              <div class="r"><span>Te damos</span><b id="pGiven">—</b></div>
              <div class="r"><span id="pIntLbl">Interés</span><b id="pInt">—</b></div>
              <div class="r tot"><span>👉 Devolvés</span><b id="pTot">—</b></div>
              <div class="psched" id="pSched"></div>
            </div>
            <div class="pmax" id="pmax"></div>
            <div class="pfine">💡 Cuanto más corto el plazo, menos interés pagás. El plazo final puede depender del monto; lo confirmamos al revisar tu solicitud.</div>
          </div>
        </details>

        <p class="sub" style="margin-top:16px">Dejanos tus datos y <b>te decimos si calificás</b>. 👇</p>
        <form id="f" novalidate autocomplete="off">
          <label>Nombre y apellido <span class="req">*</span>
            <input name="name" id="name" autocomplete="off" placeholder="Nombre completo"></label>
          <div class="fieldErr" id="e_name"></div>
          <label>CUIL <span class="req">*</span>
            <input name="cuil" id="cuil" inputmode="numeric" autocomplete="off" placeholder="XX-XXXXXXXX-X"></label>
          <div class="fieldErr" id="e_cuil"></div>
          <label>Teléfono (WhatsApp) <span class="req">*</span>
            <input name="phone" id="phone" type="tel" inputmode="numeric" autocomplete="off" placeholder="+54 11 2398 0264"></label>
          <div class="fieldErr" id="e_phone"></div>
          <input type="hidden" name="deviceMeta" id="deviceMeta" value="">
          ${honeypotTrapHtml_()}
          <button id="btn" type="submit">Quiero que me evalúen</button>
        </form>
        <div id="msg"></div>
        ${instagramFollowHtml_(false)}
      </div>
      <div id="successView"></div>
    </div>
    <script>
      ${deviceCaptureJs_()}
      var $=function(id){return document.getElementById(id);};
      var IG_FOLLOW=${JSON.stringify(instagramFollowHtml_(true))};
      function escHtml(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
      function digitsOnly(s){return String(s==null?'':s).replace(/[^0-9]/g,'');}
      function pad8(s){s=String(s);while(s.length<8)s='0'+s;return s;}
      /* ===== Validadores: LOS MISMOS que el formulario de solicitud (espejo del servidor) ===== */
      function cuilDvC(fb){var m=[5,4,3,2,7,6,5,4,3,2],s=0;for(var i=0;i<10;i++)s+=parseInt(fb.charAt(i),10)*m[i];var r=11-(s%11);if(r===11)r=0;if(r===10)r=9;return r;}
      function vNameC(v){return String(v||'').trim().length<3?'Ingresá tu nombre y apellido.':'';}
      function vCuilC(v,dni){var c=digitsOnly(v);if(!c)return 'El CUIL es obligatorio.';
        if(c.length!==11)return 'El CUIL debe tener 11 dígitos.';
        if(['20','23','24','27'].indexOf(c.slice(0,2))<0)return 'El CUIL no es válido o no corresponde al DNI ingresado.';
        if(cuilDvC(c.slice(0,10))!==parseInt(c.charAt(10),10))return 'El CUIL no es válido o no corresponde al DNI ingresado.';
        var dn=digitsOnly(dni);if(dn&&c.slice(2,10)!==pad8(dn))return 'El CUIL no es válido o no corresponde al DNI ingresado.';return '';}
      function normPhoneC(v){var d=digitsOnly(v);if(!d)return '';
        if(d.length>10&&d.indexOf('54')===0)d=d.slice(2);
        if(d.length===11&&d.charAt(0)==='9')d=d.slice(1);
        if(d.length!==10)return '';
        if('123'.indexOf(d.charAt(0))<0)return '';
        var same=true;for(var i=1;i<d.length;i++){if(d.charAt(i)!==d.charAt(0)){same=false;break;}}
        if(same)return '';
        return '+54'+d;}
      function vPhoneC(v){if(!String(v==null?'':v).trim())return 'El teléfono es obligatorio.';
        if(!normPhoneC(v))return 'Ingresá un teléfono argentino válido (10 dígitos: código de área + número, sin 0 ni 15).';return '';}
      /* ===== Máscaras en vivo ===== */
      function maskPhone(){var el=$('phone');var d=digitsOnly(el.value);
        if(d.indexOf('54')===0)d=d.slice(2);            // quita mi prefijo inyectado o el código de país
        if(d.length===11&&d.charAt(0)==='9')d=d.slice(1); // quita el "9" móvil
        d=d.slice(0,10);
        if(!d){el.value='';return;}
        var out='+54 '+d.slice(0,2);
        if(d.length>2)out+=' '+d.slice(2,6);
        if(d.length>6)out+=' '+d.slice(6,10);
        el.value=out;}
      function maskCuil(){var el=$('cuil');var d=digitsOnly(el.value).slice(0,11);
        var out=d.slice(0,2);
        if(d.length>2)out+='-'+d.slice(2,10);
        if(d.length>10)out+='-'+d.slice(10,11);
        el.value=out;}
      $('phone').addEventListener('input',maskPhone);
      $('cuil').addEventListener('input',maskCuil);
      /* ===== Validación + errores en línea ===== */
      function setErr(id,m){var e=$('e_'+id),inp=$(id);
        if(e){e.textContent=m||'';e.className='fieldErr'+(m?' show':'');}
        if(inp){if(m)inp.classList.add('invalid');else inp.classList.remove('invalid');}
        return !m;}
      function validateAll(){var ok=true;
        if(!setErr('name',vNameC($('name').value)))ok=false;
        if(!setErr('cuil',vCuilC($('cuil').value,'')))ok=false;
        if(!setErr('phone',vPhoneC($('phone').value)))ok=false;
        return ok;}
      $('name').addEventListener('blur',function(){setErr('name',vNameC($('name').value));});
      $('cuil').addEventListener('blur',function(){setErr('cuil',vCuilC($('cuil').value,''));});
      $('phone').addEventListener('blur',function(){setErr('phone',vPhoneC($('phone').value));});
      /* ===== Envío (replica la captura de dispositivo de la firma) ===== */
      var f=$('f'),btn=$('btn'),msg=$('msg');
      function onSuccess(r){
        $('formView').style.display='none';
        var sv=$('successView');
        sv.innerHTML='<div class="check">✓</div><h1>¡Gracias'+(r&&r.name?(', '+escHtml(r.name)):'')+'!</h1>'+
          '<p class="sub">'+escHtml((r&&r.message)||'Recibimos tus datos. Te contactamos para decirte si calificás.')+'</p>'+IG_FOLLOW;
        sv.style.display='block';
        try{$('card').scrollIntoView({block:'start',behavior:'smooth'});}catch(_){}}
      function onFail(err){
        btn.disabled=false;btn.textContent='Quiero que me evalúen';
        msg.className='err';msg.style.display='block';
        msg.textContent=(err&&err.message)?err.message:'No se pudo enviar. Recargá la página e intentá de nuevo.';}
      f.addEventListener('submit',function(e){
        e.preventDefault();
        if(!validateAll()){msg.className='err';msg.style.display='block';msg.textContent='Revisá los campos marcados en rojo.';return;}
        msg.style.display='none';btn.disabled=true;btn.textContent='Enviando…';
        var sent=false;
        function enviar(device){if(sent)return;sent=true;
          try{var m={userAgent:navigator.userAgent,ip:CLIENT_IP,device:device||{},dwellMs:Date.now()-PAGE_OPEN};
            $('deviceMeta').value=JSON.stringify(m);}catch(e){}
          try{google.script.run.withSuccessHandler(onSuccess).withFailureHandler(onFail).submitProspecto(f);}
          catch(err){onFail(err);}}
        Promise.race([
          collectDeviceInfo().catch(function(){return DEV_INFO||{};}),
          new Promise(function(res){setTimeout(function(){res(DEV_INFO||{});},4000);}) // al vencer, manda lo ya recolectado (no {})
        ]).then(enviar);
      });
      /* ===== Calculadora orientativa (15/30/90 días) — NO toca el envío del formulario ===== */
      (function(){
        var MAXAMT=${loanMax_()};
        var amt=$('pamt'), res=$('pres'), pmax=$('pmax'), terms=document.querySelectorAll('.pterm'), days=0;
        if(!amt)return;
        function fmt(n){try{return n.toLocaleString('es-AR',{style:'currency',currency:'ARS'});}catch(e){return '$'+Math.round(n);}}
        function groupNum(d){var o='',c=0;for(var i=d.length-1;i>=0;i--){o=d.charAt(i)+o;c++;if(c%3===0&&i>0)o='.'+o;}return o;}
        function parseAmt(v){var d=String(v==null?'':v).replace(/[^0-9]/g,'');return d?parseInt(d,10):0;}
        function rateFor(d){return d===15?0.25:d===30?0.5:1;}
        function cuotasFor(d){return d===90?3:1;}
        function addDays(base,n){var t=new Date(base.getTime());t.setDate(t.getDate()+n);return t;}
        function fmtD(dt){return ('0'+dt.getDate()).slice(-2)+'/'+('0'+(dt.getMonth()+1)).slice(-2)+'/'+dt.getFullYear();}
        function recalc(){
          var a=parseAmt(amt.value);
          if(a>MAXAMT){res.style.display='none';pmax.style.display='block';
            pmax.innerHTML='El monto máximo por préstamo es <b>'+fmt(MAXAMT)+'</b>. Probá con un monto menor.';return;}
          pmax.style.display='none';
          if(!(a>0)||!days){res.style.display='none';return;}
          var rate=rateFor(days),nc=cuotasFor(days),total=a*(1+rate),cuota=total/nc;
          $('pGiven').textContent=fmt(a);
          $('pIntLbl').textContent='Interés ('+Math.round(rate*100)+'%)';
          $('pInt').textContent='+ '+fmt(a*rate);
          $('pTot').textContent=fmt(total);
          var t=new Date();t.setHours(0,0,0,0);
          if(nc===1){$('pSched').innerHTML='En <b style="color:#eaf1fb">1 pago</b> — aprox. el '+fmtD(addDays(t,days))+' ('+days+' días desde la aprobación).';}
          else{$('pSched').innerHTML='En <b style="color:#eaf1fb">'+nc+' cuotas de '+fmt(cuota)+'</b> — aprox. '+fmtD(addDays(t,30))+' · '+fmtD(addDays(t,60))+' · '+fmtD(addDays(t,90))+'.';}
          res.style.display='block';
        }
        amt.addEventListener('input',function(){var d=amt.value.replace(/[^0-9]/g,'').replace(/^0+/,'');amt.value=d?groupNum(d):'';recalc();});
        function pick(el){for(var i=0;i<terms.length;i++)terms[i].classList.remove('sel');el.classList.add('sel');days=parseInt(el.getAttribute('data-days'),10);recalc();}
        for(var i=0;i<terms.length;i++){(function(el){
          el.addEventListener('click',function(){pick(el);});
          el.addEventListener('keydown',function(ev){var k=ev.keyCode||ev.which;if(ev.key===' '||ev.key==='Enter'||k===13||k===32){ev.preventDefault();pick(el);}});
        })(terms[i]);}
      })();
      /* ===== Splash: arranque seguro empresarial -> handoff al formulario (ES5) ===== */
      (function(){
        var splash=$('splash'), card=$('card');
        var reduce=false;
        try{reduce=window.matchMedia('(prefers-reduced-motion: reduce)').matches;}catch(e){}
        var fill=$('sbFill'),status=$('sbStatus'),label=$('sbLabel'),lock=$('sbLock'),tick=$('sbTick'),pct=$('sbPct');
        var phrases=['Conexión segura','Verificando','Preparando tu espacio'];
        var done=false;
        function clearWC(){ if(!splash)return;
          var n=splash.querySelectorAll('.sb-ring,.sb-logo,.sb-brk,.sb-field,.sb-fill');
          for(var k=0;k<n.length;k++){n[k].style.willChange='auto';} }
        function reveal(){
          if(done)return; done=true;
          clearWC();
          if(card)card.classList.add('sb-reveal');          // la tarjeta sube a su lugar
          if(splash){ splash.classList.add('hide');
            setTimeout(function(){splash.style.display='none';},reduce?300:560); }
        }
        setTimeout(reveal,6000);                             // FAIL-SAFE: el formulario SIEMPRE se revela
        if(!splash){ reveal(); return; }                     // sin splash -> mostrar el formulario igual
        function pad(v){return v<10?('0'+v):(''+v);}
        if(reduce){
          if(fill)fill.style.transform='scaleX(1)';
          if(label)label.textContent='Listo';
          if(pct)pct.textContent='100%';
          if(lock)lock.className='sb-ico sb-lock';
          if(tick)tick.className='sb-ico sb-tick on';
          setTimeout(reveal,560);
          return;
        }
        var raf=window.requestAnimationFrame||function(cb){return setTimeout(function(){cb(Date.now());},16);};
        var railStart=0,railDur=1500;
        function ramp(now){
          if(!railStart)railStart=now;
          var p=(now-railStart)/railDur;if(p>1)p=1;
          var eased=1-Math.pow(1-p,2);
          if(fill)fill.style.transform='scaleX('+eased.toFixed(3)+')';
          if(pct)pct.textContent=pad(Math.round(eased*100))+'%';
          if(p<1)raf(ramp);
        }
        setTimeout(function(){raf(ramp);},1180);
        function swap(next){
          if(status)status.className='sb-status swap';
          setTimeout(function(){
            if(label)label.textContent=next;
            if(status)status.className='sb-status';
          },240);
        }
        setTimeout(function(){swap(phrases[1]);},1280);
        setTimeout(function(){swap(phrases[2]);},2060);
        setTimeout(function(){
          if(pct)pct.textContent='100%';
          if(label)label.textContent='Listo';
          if(lock)lock.className='sb-ico sb-lock';
          if(tick)tick.className='sb-ico sb-tick on';
        },2720);
        setTimeout(reveal,2800);
      })();
    </script></body></html>`;
}

/**
 * Guarda un prospecto (interesado). No requiere préstamo ni fotos: valida Nombre/CUIL/Teléfono,
 * agrega la fila a "Prospectos" y, replicando la firma del contrato, registra la huella de
 * dispositivo/antifraude en "Dispositivos" vía logDeviceInfo_ (loanId:'(prospecto)').
 */
function submitProspecto(form) {
  return guard_('submitProspecto', function () {
    let meta = {};
    try { meta = JSON.parse(String(form.deviceMeta || '{}')) || {}; } catch (e) { meta = {}; }
    if (looksLikeBot_(form && form.website, meta && meta.dwellMs)) throw new Error(BOT_FAIL_MSG); // anti-bot (honeypot)

    const name = String(form.name || '').trim();
    if (name.length < 3) throw new Error('Ingresá tu nombre y apellido.');
    const cuV = vCuil_(form.cuil, '');   // dni vacío → valida el CUIL por sí solo (11 díg., prefijo, DV módulo 11)
    if (!cuV.ok) throw new Error(cuV.msg);
    const phV = vPhone_(form.phone);     // → +54 + 10 dígitos
    if (!phV.ok) throw new Error(phV.msg);

    // El CUIL embebe el DNI (dígitos 3 a 10): es la identidad canónica para V-39/V-40.
    const dniPros = normDni_(cuV.norm.slice(2, 10));

    // V-40 (ADVIERTE) — conexiones por teléfono del prospecto (no tiene referencias → refs=[]).
    // Se calcula ANTES de agregar su fila para que no se detecte a sí mismo. Nunca bloquea.
    let v40 = null;
    try { v40 = conexionesPorTelefono_(phV.norm, [], dniPros); }
    catch (e) { logError_('submitProspecto:v40', e); }

    const ss = getSS_();
    const sh = ss.getSheetByName(CFG.SHEETS.PROSPECTS) || setupProspectos_(ss);
    // Orden EXACTO de PROSPECTOS_HEADERS: Fecha, Nombre(col B), CUIL, Teléfono, Estado, Contactado?, Nota.
    const row = nbAppend_(sh, [new Date(), safeCell_(name), safeCell_(cuV.norm), safeCell_(phV.norm), 'NUEVO', 'No', '']);
    try { sh.getRange(row, 1).setNumberFormat('yyyy-mm-dd hh:mm'); } catch (e) { }

    // Dispositivo/antifraude: EXACTO como submitIntakeSmart, con loanId:'(prospecto)' y el DNI
    // derivado del CUIL (así la fila participa de V-39 y se excluye como propia). Nunca
    // debe interrumpir la captura → best-effort en try/catch.
    try {
      const devMeta = meta || {};
      devMeta.deviceFp = (typeof deviceFingerprint_ === 'function') ? deviceFingerprint_(devMeta.device || {}) : '';
      if (typeof logDeviceInfo_ === 'function')
        logDeviceInfo_({ loanId: '(prospecto)', clientId: '', dni: dniPros, name: name, email: '', direccion: '' }, '', devMeta);
    } catch (e) { logError_('submitProspecto:dispositivo', e); }

    // V-39 — SOLO ADVERTENCIA para prospectos (nunca se bloquea el registro de un interesado):
    // mismas señales que el formulario de solicitud (IP / huella / token / GPS; sin domicilio).
    // La propia fila recién registrada en "Dispositivos" se excluye por el DNI del CUIL.
    let w39 = '';
    try {
      const devFp39 = (typeof deviceFingerprint_ === 'function') ? deviceFingerprint_((meta && meta.device) || {}) : '';
      const dloc = (meta && meta.device && meta.device.loc) || {};
      const r39 = checkUbicacionV39_({
        dniNorm: dniPros, clientId: '',
        ip: String((meta && meta.ip) || ''), deviceFp: devFp39,
        token: String((meta && meta.device && meta.device.token) || ''),
        gps: String(dloc.gps || ''), address: '',
      });
      if (r39 && !r39.ok) w39 = v39MensajePrestamista_(r39.exceeded, true);
      else if (r39 && r39.alertas && r39.alertas.length) w39 = r39.alertas.join(' · ');
    } catch (e) { logError_('submitProspecto:v39', e); }

    // Resumen de alertas en la hoja "Prospectos" (columna «Alertas (V-39/V-40)», si existe).
    try {
      const alertTxt = [(w39 ? '⚠ ' + w39 : ''), ((v40 && v40.items.length) ? '🔗 ' + v40.items.join(' · ') : '')]
        .filter(String).join('  |  ');
      const mAl = headerMap_(sh);
      if (alertTxt && mAl['Alertas (V-39/V-40)']) sh.getRange(row, mAl['Alertas (V-39/V-40)']).setValue(safeCell_(alertTxt));
    } catch (e) { logError_('submitProspecto:alertas', e); }

    // Aviso al prestamista con los datos del prospecto (similar al aviso de nuevas solicitudes).
    // El prospecto NO deja correo, así que el aviso va a «Correo del Prestamista» + adicionales.
    try {
      const recipients = noticeRecipients_();
      if (recipients.length) {
        const waNum = (typeof waNumberAR_ === 'function') ? waNumberAR_(phV.norm) : '';
        const waContact = waNum ? 'https://web.whatsapp.com/send?phone=' + waNum : '';
        sendBrandedEmail_(recipients.join(','), 'Nuevo prospecto — ' + name,
          'Nuevo prospecto: ' + name + ' · CUIL ' + cuV.norm + ' · Tel ' + phV.norm + '.',
          '<p>Se registró un <b>nuevo prospecto</b> (interesado) desde el formulario público.</p>' +
          '<table style="border-collapse:collapse">' +
          row_('Fecha de captura', esc_(fmtDateTime_(new Date()))) +
          row_('Nombre', esc_(name)) +
          row_('CUIL', esc_(cuV.norm)) +
          row_('Teléfono', esc_(phV.norm)) +
          row_('Estado', 'NUEVO') +
          // Emojis astrales (📲/🔗) van como entidades HTML (&#…;): algunos clientes de
          // correo los rompen («������») si viajan como bytes crudos.
          (waContact ? row_('WhatsApp', '<a href="' + waContact + '">&#128242; Escribir al prospecto</a>') : '') +
          // SIEMPRE presente (espejo de la columna «Alertas (V-39/V-40)»): con alertas
          // muestra el detalle; sin alertas lo dice — así «revisado y limpio» se
          // distingue de «sin revisar».
          row_('Alertas (V-39/V-40)', (function () {
            const partes = [];
            if (w39) partes.push('⚠ ' + esc_(w39));
            if (v40 && v40.items.length) partes.push('&#128279; ' + esc_(v40.items.join(' · ')));
            return partes.length ? partes.join('<br>') : '<i>— sin alertas</i>';
          })()) +
          '</table>' +
          '<p>Revisalo en la hoja <b>Prospectos</b>. Si califica, tildá <b>Aprobar y avisar &#128242;</b> para enviarle el enlace del formulario de solicitud, o <b>Rechazar?</b> para descartarlo.</p>');
      }
    } catch (e) { logError_('submitProspecto:lenderEmail', e); }

    return { ok: true, name: name, message: '¡Gracias! Recibimos tus datos. Te contactamos para decirte si calificás.' };
  });
}