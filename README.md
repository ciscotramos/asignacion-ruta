<p align="center"><img src="docs/icons/icono-192.png" width="96" alt="AsignacionRuta"></p>

<h1 align="center">AsignacionRuta</h1>
<p align="center"><b>Ruta Sur S.A.C.</b> | Asistencia y asignación diaria de Auxiliares de Reparto (AR) a las rutas de distribución.</p>

---

## ¿Qué hace?

| Rol | Qué puede hacer |
|---|---|
| **Transportista** (ingresa con el código de su transporte, p. ej. `6007`) | Marca **P / F** a su conductor y auxiliares, solicita AR de reemplazo al administrador y finaliza la asistencia. |
| **Administrador** (`ADM1`, `ADM2`) | Ve todas las rutas del día en vivo, recibe avisos de faltas, asigna personal de la reserva, cambia responsables, levanta faltas por tardanza, autoriza salidas incompletas, inicia rutas, descarga reportes en Excel y gestiona personal, transportes y claves. |

- Solo aparecen las rutas programadas en el documento del día (`Doc_entregados-ddmmaa.pdf` en Drive), más ANEXO.
- Al iniciar cada ruta, todo queda escrito en el Google Sheet (hojas `Registro`, `Cierres` y `Dia aaaa-mm-dd`).
- Actualización casi en tiempo real (3 s admin | 4 s transportista) con consultas livianas.
- La sesión queda recordada: cada colaborador ingresa su clave una sola vez.

## Estructura del repositorio

```
apps-script/          Código del sistema (se copia al proyecto de Google Apps Script)
  Code.gs             Servidor: datos, sesiones, reglas de asistencia, reportes
  Index.html          Aplicación (transportista y administrador)
  Login.html          Pantalla de ingreso
  appsscript.json     Manifiesto (zona horaria y acceso de la aplicación web)
docs/                 Página publicada en GitHub Pages (portada instalable)
  index.html          Abre el sistema a pantalla completa, sin el aviso gris de Google y con el ícono propio
  config.js           ← aquí va el enlace /exec de la implementación
  manifest.webmanifest, sw.js, icons/   Para instalarla como app en el celular o la PC
img/                  Imágenes originales (camiones)
INSTALACION.md        Guía completa de instalación y mantenimiento
```

## Arquitectura

```
Celular / PC ──► GitHub Pages (docs/) ──► Apps Script (Code.gs + Index.html) ──► Google Sheet + Drive
                 portada, ícono, app       lógica y pantallas                    datos y programación
```

- **Google Apps Script** ejecuta el sistema (gratis, con la cuenta de Google de la empresa).
- **Google Sheets** guarda el personal, los transportes, las claves y los registros.
- **GitHub Pages** solo sirve la portada: el sistema y los datos siguen en Google.

## Instalación rápida

1. Copia los 4 archivos de `apps-script/` a tu proyecto de Apps Script (ver [INSTALACION.md](INSTALACION.md)).
2. Ejecuta `inicializar` una vez y anota las claves del Registro de ejecución.
3. **Implementar → Nueva implementación → Aplicación web** (Ejecutar como: *Yo* | Acceso: *Cualquier persona*). Copia la URL `/exec`.
4. Pega esa URL en [`docs/config.js`](docs/config.js).
5. Abre **https://ciscotramos.github.io/asignacion-ruta/** e instálala en el celular (menú del navegador → *Instalar app* / *Agregar a pantalla de inicio*).

## Tecnologías

Google Apps Script (V8) | HTML, CSS y JavaScript sin librerías | Google Sheets | Google Drive | GitHub Pages (PWA).

---
© Ruta Sur S.A.C. | Desarrollado por Francisco Tobala.
