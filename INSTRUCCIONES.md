# App de campo MECATECH · Cosechadoras

App para el celular que funciona sin señal. El técnico carga el trabajo en el lote (datos, regulaciones, pérdidas y fotos) y, cuando vuelve a tener señal, la app crea la carpeta en OneDrive:

```
Cosechadoras / Cosechadora <Cliente> / C26-xxx <Marca Modelo> - <Cultivo> /
    Datos informe.xlsx
    C26-xxx Planilla cosechadora - <Cliente>.xlsx
    Fotos - Ubicación <lugar> / cosechadora.jpg, trilla.jpg, separacion.jpg, calidad final.jpg, …
```

Es el mismo formato que lee el generador de informes. Después se pide: **"armá el informe de la C26-xxx"**.

---

## 1. Publicar la app en GitHub Pages (una sola vez)

1. En github.com, abrí el repositorio `cosechadoras`.
2. Hacé clic en **Add file → Upload files** y arrastrá **todo el contenido** de esta carpeta (los archivos y las carpetas `vendor` e `icons`, no la carpeta contenedora). Después hacé clic en **Commit changes**.
3. Andá a **Settings → Pages → Build and deployment**. En *Source* elegí **Deploy from a branch**, después *Branch* **main** y **/ (root)**, y hacé clic en **Save**.
4. En uno o dos minutos la app queda en `https://<usuario>.github.io/cosechadoras/`.

## 2. Registrar la app en Microsoft (una sola vez, como administrador)

1. Entrá a **https://entra.microsoft.com** y andá a **Aplicaciones → Registros de aplicaciones → Nuevo registro**.
   - Nombre: `Mecatech Cosechadoras campo`
   - Tipos de cuenta: **Solo las cuentas de este directorio organizativo (Mecatech SRL)**
   - URI de redirección: plataforma **Aplicación de página única (SPA)** con la dirección `https://<usuario>.github.io/cosechadoras/` (con la barra final).
   - Hacé clic en **Registrar**.
2. En la página **Información general**, copiá:
   - **Id. de aplicación (cliente)**, que va en `clientId`.
   - **Id. de directorio (inquilino)**, que va en `tenantId`.
3. Andá a **Permisos de API → Agregar un permiso → Microsoft Graph → Permisos delegados** y marcá **Files.ReadWrite.All**. User.Read ya viene incluido.
4. Hacé clic en **Conceder consentimiento de administrador para Mecatech SRL** y confirmá con **Sí**.

## 3. Vínculo de la carpeta Cosechadoras

Los técnicos usan este vínculo para llegar a la carpeta compartida.

1. En OneDrive web, ubicá la carpeta **Cosechadoras**, hacé clic en **⋯ → Compartir → Copiar vínculo**. Alcanza con un vínculo de "Personas de Mecatech SRL" o de "Personas con acceso existente", con permiso de **edición**.
2. Pegalo en `enlaceCarpeta`.

## 4. Completar `config.js` y volver a subirlo

Abrí `config.js` con el Bloc de notas, reemplazá `PEGAR_CLIENT_ID` y `PEGAR_TENANT_ID` y pegá el vínculo en `enlaceCarpeta`. Después, en GitHub, usá **Add file → Upload files** con ese `config.js` para reemplazar el anterior y hacé clic en **Commit**.

## 5. Instalar en cada celular

Hacelo con señal y sólo la primera vez.

- **Android (Chrome):** abrí la dirección y tocá **⋮ → Instalar app** (o *Agregar a pantalla principal*).
- **iPhone (Safari):** abrí la dirección y tocá **Compartir → Agregar a inicio**. En iPhone, usá siempre el ícono instalado y no la pestaña de Safari.
- Abrí la app instalada y tocá **Iniciar sesión con Microsoft** con la cuenta @mecatech. Así la app baja la lista de clientes.

## Uso en el campo

1. Tocá **+ Nuevo trabajo**. Cargá el ID (C26-xxx) y elegí el cliente de la lista. Si es un cliente nuevo, escribí "Apellido - Razón social" y la app crea la carpeta "Cosechadora …".
2. Completá **Cosechadora**, **Mediciones** (cada medición nueva copia las regulaciones de la anterior) y **Fotos** (a cada foto le elegís qué muestra).
3. En **Revisar y enviar**, tocá **Marcar como listo**. Si hay señal, se envía en el momento. Si no, queda *Pendiente* y se envía sola la próxima vez que abras la app con señal.
4. Todo queda guardado en el teléfono aunque se cierre la app o se apague el celular.

## Para tener en cuenta

- **El envío sólo ocurre con la app abierta.** Ni iPhone ni Android permiten que estas apps suban en segundo plano. Al volver a tener señal, abrí la app y los pendientes se envían solos.
- **Microsoft puede pedir iniciar sesión de nuevo** si pasó más de un día desde el último inicio. Los datos no se pierden: tocás *Iniciar sesión* y se envían.
- **No borres la app ni los datos de Safari/Chrome mientras haya trabajos pendientes.**
- **Respaldo:** en cada trabajo, el botón **Descargar ZIP** arma la misma carpeta para subirla a mano.
- **Reenviar después de corregir:** *Reabrir* permite corregir un trabajo ya enviado. Al reenviarlo se reemplazan los dos Excel y las fotos en OneDrive.
- La app no crea `km.docx` ni registra el trabajo en el Excel de Servicios: eso sigue como hasta ahora.
- **Versión:** al pie de la pantalla principal se ve la versión (por ejemplo, *Versión v4*). Si alguien no ve un cambio, pedile que se fije ese número y, si es el viejo, que cierre la app y la vuelva a abrir con señal.
- **Actualizar la app:** subí los archivos nuevos a GitHub. Si cambiás otra cosa además de `config.js`, cambiá también `VERSION` en `sw.js` (por ejemplo `cos-v2`). Los celulares toman la versión nueva la próxima vez que abren la app con señal.
- La foto se achica a 2400 px para que suba rápido desde el campo. Alcanza de sobra para el informe.
