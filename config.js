// ===== CONFIGURACIÓN MECATECH - Cosechadoras de campo =====
// Completar después de registrar la app en Microsoft Entra ID (ver INSTRUCCIONES.md).
window.MECATECH_CONFIG = {
  // "Id. de aplicación (cliente)" del registro en Entra ID
  clientId: '5c5c35f6-76b6-4390-b5f6-191920f290f8',
  // "Id. de directorio (inquilino)" del registro en Entra ID
  tenantId: '4a41f1c0-ed76-432a-833a-d966b4383c08',

  // Vínculo para compartir de la carpeta "Cosechadoras" (OneDrive > Compartir > Copiar vínculo).
  // Es lo que usan los técnicos que NO son dueños de la carpeta.
  enlaceCarpeta: 'https://mecatechsrl069-my.sharepoint.com/:f:/r/personal/tourn_santiago_mecatech_com_ar/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftourn%5Fsantiago%5Fmecatech%5Fcom%5Far%2FDocuments%2F4%2E%20Trabajos%20Realizados%5Fnuevo%2FCosechadoras&share=cgpEj25wE15BSJHL9MyCtrGHEgUCWz3EizW9MZx%5FF9lJxNTyPQ',

  // Ruta de la carpeta dentro del OneDrive del dueño (se usa si enlaceCarpeta está vacío o falla).
  rutaCarpeta: '4. Trabajos Realizados_nuevo/Cosechadoras',

  // Prefijo de las carpetas de cliente
  prefijoCliente: 'Cosechadora ',

  // Tamaño máximo de las fotos (lado mayor, en píxeles). Achica la subida desde el campo.
  fotoMaxPx: 2400,
};
