# Sistema de Reuniones - Tutorias UFT

Aplicacion web en Google Apps Script (GAS) para el Programa de Tutorias de la Universidad Finis Terrae.

Permite administrar personas, disponibilidad horaria y agendamiento de reuniones con Google Meet, con reglas de acceso por rol y validaciones de calendario.

## Objetivo

- Centralizar la inscripcion de participantes del programa.
- Permitir a Tutor de Tutores y Coordinacion publicar horarios disponibles.
- Permitir a tutores agendar reuniones en bloques realmente disponibles.
- Registrar trazabilidad de reservas y modificaciones en Google Sheets.

## Roles y permisos

- Tutor:
  - Puede acceder a agendamiento (`agendar`, `ok-agendar`).
- Tutor de Tutores:
  - Puede administrar y confirmar horarios (`admin`, `modificar`, `ok-horarios`, `sin_horario`).
  - Puede recibir reuniones no urgentes.
- Coordinador:
  - Mismos permisos administrativos que Tutor de Tutores.
  - Puede recibir reuniones urgentes.
- Correo oficial del programa (configurado por `EMAIL_OFICIAL`):
  - Puede inscribir personas (`inscribir`).

## Arquitectura tecnica

- Backend GAS en [Code.gs](Code.gs):
  - Routing web app (`doGet`).
  - Control de acceso por rol y correo oficial.
  - Lectura/escritura en Google Sheets.
  - Creacion de eventos de Calendar con enlace Meet.
  - Envio de correos de confirmacion y bienvenida.
- Frontend server-side templating HTML:
  - [index.html](index.html): agendamiento.
  - [admin.html](admin.html): carga de horarios.
  - [modificar.html](modificar.html): decision mantener/modificar.
  - [sin_horario.html](sin_horario.html): estado sin disponibilidad cargada.
  - [inscribir.html](inscribir.html): inscripcion de personas.
  - [confirm_agenda.html](confirm_agenda.html): confirmacion de reunion.
  - [confirm_horarios.html](confirm_horarios.html): confirmacion de horarios.
  - [error_acceso.html](error_acceso.html): acceso denegado.
- Manifiesto GAS en [appscript.json](appscript.json) con Calendar API v3 habilitada.

## Modelo de datos (Google Sheets)

Pestanas utilizadas por el sistema:

- `TutoresPrograma`:
  - Registro maestro de personas y rol (`Tutor`, `Tutor de Tutores`, `Coordinador`).
- `HorariosTutores`:
  - Bloques por dia/hora disponibles para quienes administran horarios.
- `Respuestas de formulario 1`:
  - Reuniones agendadas (fecha, hora, destinatario, enlace Meet).
- `ModificacionesHorarios`:
  - Log de decisiones de mantenimiento o modificacion de horarios.

## Flujo funcional

1. Inscripcion:
   - El correo oficial registra personas en `TutoresPrograma`.
   - Se envia correo de bienvenida segun rol.
2. Publicacion de horarios:
   - Tutor de Tutores/Coordinador marca bloques en `admin.html`.
   - Se guardan en `HorariosTutores` y se envia confirmacion.
3. Agendamiento:
   - Un tutor selecciona destinatario segun urgencia.
   - El sistema filtra fechas y horas validas.
   - Se genera evento en Google Calendar + Meet.
   - Se guarda reserva en `Respuestas de formulario 1`.
   - Se envian correos de confirmacion.

## Reglas de negocio

- No se puede agendar en fechas pasadas.
- No se puede agendar fines de semana.
- No se puede agendar feriados (consulta API externa de feriados).
- Si la fecha es hoy, se ocultan horas ya pasadas.
- El destinatario depende de urgencia:
  - Urgente: solo Coordinador.
  - No urgente: solo Tutor de Tutores.

## Concurrencia y consistencia

El agendamiento usa `LockService.getScriptLock()` en `scheduleMeeting` para serializar solicitudes concurrentes y reducir riesgo de doble reserva por condiciones de carrera.

## Configuracion requerida

1. Crear/duplicar proyecto en Apps Script.
2. Configurar Script Property en Project Settings:
   - `EMAIL_OFICIAL`: correo oficial del programa.
3. Verificar `SHEET_ID` y nombres de pestanas definidos en [Code.gs](Code.gs).
4. Mantener habilitado Calendar API v3 en [appscript.json](appscript.json).
5. Desplegar Web App con acceso de dominio institucional.

## Seguridad y datos sensibles

- El repositorio no incluye correos institucionales hardcodeados.
- El correo oficial se administra fuera del codigo via Script Properties.
- Se recomienda no versionar archivos de configuracion local de clasp.

## Desarrollo local (opcional con clasp)

Si usas clasp, este repositorio ya considera exclusion de archivos sensibles en `.gitignore`.

Comandos tipicos:

```powershell
clasp login
clasp clone <SCRIPT_ID>
clasp push
clasp deploy
```

## Publicacion en GitHub

Repositorio esperado: `sistema-reuniones-tutorias`

```powershell
git add .
git commit -m "docs: improve technical readme and harden scheduling"
git push
```

## Mejoras sugeridas

- Aislar `SHEET_ID` en Script Properties para evitar hardcode de infraestructura.
- Agregar tests de regresion para funciones de disponibilidad.
- Incorporar auditoria de errores (Stackdriver) con alertas.
