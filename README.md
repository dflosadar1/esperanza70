# Los 70 de Esperanza

Invitación digital para la fiesta de los 70 años de Esperanza Ramos (Panchita):
sábado 2 de enero de 2027, 8:00 p. m., Salón de Eventos Magenta, Neiva.

- `index.html`: la invitación (sobre animado, tarjeta, confirmación de asistencia y muro de mensajes).
- `apps-script/Code.gs`: el código que conecta la invitación con dos hojas de Google.

## Conectar las hojas de Google (una sola vez)

1. Entra a <https://script.google.com>, crea un **Proyecto nuevo** y pega el contenido de `apps-script/Code.gs`.
2. En la barra de arriba elige la función **crearHojas** y pulsa **Ejecutar**. Acepta los permisos que pide Google.
   Se crean en tu Drive:
   - **Fiesta 70 Panchita – Confirmaciones** (con una pestaña *Resumen* que suma cuántas personas vienen).
   - **Fiesta 70 Panchita – Mensajes** (la columna *Mostrar* permite ocultar un mensaje del muro).
3. Pulsa **Implementar > Nueva implementación**, elige el tipo **Aplicación web** y configura:
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona**
4. Pulsa **Implementar** y copia la URL que termina en `/exec`.
5. En `index.html`, pega esa URL en `CONFIG.api` (o envíasela a Claude para que lo haga).

## Invitaciones personalizadas

En la hoja **Fiesta 70 Panchita – Confirmaciones**, pestaña **Invitados**:

1. Escribe en la columna A el nombre como aparecerá en la invitación (por ejemplo *Familia Rodríguez*).
2. Escribe en la columna B cuántos puestos tiene.
3. El código (columna C) y el **enlace para enviar** (columna D) se crean solos.
   Si un código no aparece, ejecuta la función `generarCodigos` en Apps Script.
4. Las columnas E y F muestran si esa invitación ya respondió y cuántas personas confirmó.

Quien abre un enlace personalizado ve "Para Familia Rodríguez" en el sobre, los puestos reservados en la tarjeta,
y no puede confirmar más personas de las asignadas.

**La invitación solo se abre con un enlace personal válido.** El enlace general (sin código), o uno con un código
que no está en la hoja, muestra una pantalla de "Invitación personal" que no menciona la fiesta. Si borras una fila
de Invitados, ese enlace queda bloqueado. Es un bloqueo de la página: los datos de la fiesta siguen en el código de
`index.html`, que es público en GitHub.

## Qué ve cada quien

- Los invitados solo pueden **enviar** confirmaciones y mensajes, y **leer** los mensajes marcados como *Mostrar*.
- Las confirmaciones (nombres, teléfonos, comentarios) nunca se muestran en la invitación: solo las ves tú en la hoja.
