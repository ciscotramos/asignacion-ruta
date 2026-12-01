# Instalación y mantenimiento | AsignacionRuta

## 1. Subir el código a Apps Script

1. Abre tu proyecto de Apps Script **Asignacion_Ruta** (vinculado al Google Sheet).
2. Reemplaza el contenido de cada archivo por el de la carpeta `apps-script/` de este repositorio:
   - `Code.gs`
   - `Index.html` (si no existe: **+ → HTML →** nombre `Index`)
   - `Login.html` (si no existe: **+ → HTML →** nombre `Login`)
   - `appsscript.json` (Configuración del proyecto → *Mostrar el archivo de manifiesto*)
3. **Primer uso:** elige la función `inicializar` y pulsa **Ejecutar**. Acepta los permisos y anota las claves que salen en el *Registro de ejecución*.
4. **Implementar → Nueva implementación → Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona**
5. Si ya tenías una implementación: **Implementar → Gestionar implementaciones → editar (lápiz) → Versión: nueva → Implementar**. La URL `/exec` no cambia.

> **Importante:** después de cada cambio en el código hay que crear una **versión nueva** de la implementación; si no, los usuarios siguen viendo la anterior.

## 2. Portada en GitHub Pages (ícono propio y sin el aviso de Google)

Cuando se abre el enlace `/exec` directamente, Google muestra la franja gris *"This application was created by a Google Apps Script user"* y su propio ícono. La portada de `docs/` abre el mismo sistema dentro de una página propia, así:

- no aparece esa franja,
- la pestaña muestra el ícono y el nombre **AsignacionRuta**,
- se puede **instalar como app** en Android, iPhone y PC (ícono en la pantalla de inicio, se abre sin barra del navegador).

**Configuración (una sola vez):**
1. Copia la URL de la aplicación web (termina en `/exec`).
2. En GitHub abre `docs/config.js` → lápiz (Editar) → pega la URL en `SISTEMA_URL` → *Commit changes*.
3. En 1–2 minutos queda lista en **https://ciscotramos.github.io/asignacion-ruta/**.

**Instalar en el celular:**
- Android (Chrome): menú ⋮ → *Instalar aplicación* (o *Agregar a pantalla principal*).
- iPhone (Safari): botón Compartir → *Agregar a pantalla de inicio*.

> La primera vez que cada colaborador entra por la portada debe escribir su clave una vez más (es otro "lugar" para el navegador). Desde ahí queda recordada.

## 3. Ícono en la pestaña al abrir `/exec` directo

`Code.gs` ya trae `ICONO_URL` apuntando a `https://raw.githubusercontent.com/ciscotramos/asignacion-ruta/main/docs/icons/icono-64.png`. No hay que hacer nada más (solo crear la versión nueva).

## 4. Guía de funciones y mantenimiento

```
1) Abre tu proyecto de Apps Script "Asignacion_Ruta".
2) Reemplaza el contenido de Code.gs por el de Code.gs de esta carpeta (borra todo lo anterior y pega).
3) Reemplaza el contenido de Index.html por el de Index.html de esta carpeta.
   (Si no ves el archivo Index, crea uno nuevo: + > HTML > nombre "Index".)
4) Manifiesto: en Configuración del proyecto marca "Mostrar el archivo de manifiesto appsscript.json",
   ábrelo y deja el bloque "webapp" así:
       "webapp": { "executeAs": "USER_DEPLOYING", "access": "ANYONE_ANONYMOUS" }
5) PRIMER USO: en el editor elige la función  inicializar  y pulsa Ejecutar. Acepta los permisos.
   Abre "Registro de ejecución": ahí salen las CLAVES INICIALES de ADM1, ADM2 y de cada transporte.
   ANÓTALAS. Se crean en el Sheet las hojas Accesos (claves cifradas), Registro y Cierres.
6) Implementar > Nueva implementación > Aplicación web:
       Ejecutar como: YO      Quién tiene acceso: CUALQUIER PERSONA
   Usa el enlace /exec. Como ya no se usa Google para entrar, no hace falta compartir el Sheet con nadie más.
7) Si ya tenías una implementación: Implementar > Administrar implementaciones > editar > Versión nueva > Implementar
   (y cambia "Ejecutar como" a YO y acceso a "Cualquier persona").

Notas
- ADM1 y ADM2 entran en la misma pantalla de login con su código y clave.
- Lo que marcan los transportistas vive dentro del sistema; al pulsar INICIAR RUTA se escribe en el Sheet:
  hoja "Registro" (una fila por persona), "Cierres" (una por ruta) y la hoja "Dia aaaa-mm-dd" con el formato de asistencia.
- Reabrir una ruta que ya salió borra su registro del Sheet hasta que se inicie de nuevo.
- Eliminar un transporte: para cuando el conductor ya no trabaja (el código deja de usarse).
  Reemplazo por falta/vacaciones: dentro de la ruta, "Cambiar responsable".

BÚSQUEDA DE NOMBRE POR DNI (Decolecta)
--------------------------------------
1) Entra a tu cuenta de Decolecta y copia tu TOKEN de API.
2) En Apps Script: Configuración del proyecto (engranaje) > "Propiedades de la secuencia de comandos"
   > Agregar propiedad:   Nombre: DECOLECTA_TOKEN     Valor: (tu token)
   (El token queda guardado en el servidor; nunca llega a la pantalla.)
3) En el editor elige la función  probarDecolecta  y pulsa Ejecutar. La primera vez pide un permiso nuevo
   ("conectarse a un servicio externo"): acéptalo. En el Registro de ejecución debe salir estado "OK" y un nombre.
   (Prueba con tu propio DNI; para cambiarlo edita la constante DNI_PRUEBA al inicio de esa sección.)
4) Haz una versión nueva de la implementación.
Si no configuras el token, "Agregar persona" sigue funcionando: el nombre se escribe a mano.

Memoria de nombres (hoja Padron_DNI)
- Cada nombre que trae Decolecta se guarda en la hoja Padron_DNI (se crea sola). Ese DNI no vuelve a gastar consulta.
- Si Decolecta se queda sin cupo o vence, los DNI ya guardados siguen respondiendo desde esa hoja.
- También puedes pegar ahí tu propia lista (columnas DNI y Nombre, en formato texto) para que salgan sin consultar nada.

Programación del día (documento en Drive)
--------------------------------------
- El tablero solo muestra los códigos que figuran en  Doc_entregados-ddmmaa.pdf  (carpeta RESPALDO DE FACTURACION)
  de la fecha de reparto, más ANEXO. Si no existe el archivo (p. ej. domingo) no se muestra ningún transporte.
- Se necesita un permiso nuevo (leer Drive): en el editor elige la función  probarDocumento  y pulsa Ejecutar,
  acepta el permiso y mira el Registro de ejecución (debe decir OK y la lista de códigos). Luego haz una VERSIÓN NUEVA.
- Si el documento se regenera con el mismo nombre, el sistema lo vuelve a leer solo (máx. 5 min) o con el botón
  «Actualizar» / «Volver a buscar» del tablero.
- Los códigos del documento que no tengan transporte creado aparecen en un aviso amarillo del tablero.
- El reporte permite fechas hasta hoy (no posteriores).

Pantalla de ingreso en archivo aparte (Login.html)
--------------------------------------
- En Apps Script: botón "+" (Archivos) > HTML > nómbralo exactamente  Login  (el editor le agrega .html) y pega el contenido de Login.html.
- Index.html y Code.gs se actualizan como siempre. Si falta el archivo Login, la página falla con "No se encontró el archivo: Login".

Carga rápida: precarga automática (recomendado)
--------------------------------------
- En el editor elige la función  activarPrecarga  y pulsa Ejecutar (una sola vez). Acepta el permiso de "activadores".
- Crea un activador cada 5 minutos que deja lista la programación del día (lee el PDF y la configuración antes de que alguien entre).
  Solo trabaja entre las 4:00 y las 23:00 (hora Lima); fuera de ese horario no hace nada.
- Así el primer transportista del día ya no espera la lectura del documento.
- Para detenerlo: función  desactivarPrecarga.
- Si editas a mano la hoja (Transportes, Personal), el cambio puede tardar hasta 10 min en verse (caché). El admin puede forzarlo con «Actualizar».

Respuesta inmediata
--------------------------------------
- Presente / Falta / Marcar a todos / Solicitar AR / Finalizar (transportista) y Marcar / Finalizar (admin) cambian en pantalla al instante;
  el guardado se confirma en segundo plano y, si el servidor falla, se revierte con un aviso.
- Al ingresar, la pantalla del transportista ya trae su ruta (no hay segunda espera).

Ver las claves en el Excel (hoja Accesos, columna «Clave»)
--------------------------------------
- Desde esta versión, cada vez que se crea o restablece una clave queda escrita en la columna G «Clave» de la hoja Accesos
  (además del hash, que sigue siendo lo que valida el ingreso).
- Para los usuarios que ya existían (solo tenían hash): en el editor ejecuta  recuperarClaves  UNA VEZ.
  Recupera las claves automáticas de 4 dígitos y las escribe en la columna Clave. Mira el Registro de ejecución.
  Si alguna clave fue elegida a mano no se puede recuperar: queda vacía; restablécela desde el panel (Transportes y claves) y ya quedará visible.
  Si se acaba el tiempo, vuelve a ejecutarla: continúa donde quedó.
- OJO: cualquiera que pueda abrir el Excel verá las claves. Comparte la hoja solo con quien deba verlas,
  y si quieres, oculta o protege la hoja Accesos (clic derecho en la pestaña > Proteger hoja).

Editar el personal directamente en el Sheet (UNA sola hoja)
--------------------------------------
- Personal : DNI | Nombre | Cargo | Ruta | Activo     <- aquí se hace todo
    Cargo  : AUXILIAR, CONDUCTOR o SUPERVISOR.
    Ruta   : auxiliar = su ruta fija (vacío = Reserva).
             conductor = la ruta de la que es responsable.
                         o ACERCAMIENTO si conduce la movilidad del personal (minivan). No se crea en Rutas;
                         no figura en la reserva y en «Cambiar responsable» aparece al final, marcado.
             supervisor = vacío, salvo que sea responsable de una ruta (por ejemplo ANEXO).
    Activo : SI o NO. No borres filas: usa NO (se conserva el historial).
- Rutas    : Ruta | AR_Requeridos | DNI responsable (auto) | Responsable (auto)
    Las dos últimas columnas las llena el sistema solo como referencia (no se editan aquí: el responsable se cambia en Personal).
- Accesos  : claves de ingreso (mejor desde el panel «Transportes y claves»).
- La hoja AR_Habitual YA NO SE USA. Al instalar esta versión, el sistema pasa sola la información a la columna Ruta de Personal
  y deja copias ocultas «Respaldo Personal …», «Respaldo Rutas …» y «Respaldo AR_Habitual …» (puedes borrarlas cuando verifiques).
- Al editar Personal o Rutas a mano, la app toma los cambios al instante. Si no los ves, ejecuta  aplicarCambiosHoja  en el editor.
- Si algo no cuadra (ruta que no existe, dos responsables en una ruta, ruta sin responsable, más AR fijos que los requeridos),
  el panel lo avisa en «Rutas de hoy» y en «Gestionar personal».
- Pon la columna DNI como «Texto sin formato» para no perder ceros iniciales.
- Un transporte NUEVO créalo desde el panel («Transportes y claves») para que se genere su clave.
```
