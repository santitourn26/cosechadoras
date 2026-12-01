// ===== CONFIGURACIÓN MECATECH - Cosechadoras de campo =====
// Completar después de registrar la app en Microsoft Entra ID (ver INSTRUCCIONES.md).
window.MECATECH_CONFIG = {
  // "Id. de aplicación (cliente)" del registro en Entra ID
  clientId: 'PEGAR_CLIENT_ID',
  // "Id. de directorio (inquilino)" del registro en Entra ID
  tenantId: 'PEGAR_TENANT_ID',

  // Vínculo para compartir de la carpeta "Cosechadoras" (OneDrive > Compartir > Copiar vínculo).
  // Es lo que usan los técnicos que NO son dueños de la carpeta.
  enlaceCarpeta: '',

  // Ruta de la carpeta dentro del OneDrive del dueño (se usa si enlaceCarpeta está vacío o falla).
  rutaCarpeta: '4. Trabajos Realizados_nuevo/Cosechadoras',

  // Prefijo de las carpetas de cliente
  prefijoCliente: 'Cosechadora ',

  // Tamaño máximo de las fotos (lado mayor, en píxeles). Achica la subida desde el campo.
  fotoMaxPx: 2400,
};
