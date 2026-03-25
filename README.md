# Sistema de Reuniones - Tutorias UFT

Aplicacion web en Google Apps Script (GAS) para gestionar:
- Inscripcion de participantes del programa de tutorias.
- Registro de horarios disponibles para Tutor de Tutores y Coordinacion.
- Agendamiento de reuniones con validaciones de disponibilidad.
- Generacion de eventos en Google Calendar con enlace de Google Meet.

## Funcionalidades

- Control de acceso por rol:
  - Tutor: puede agendar.
  - Tutor de Tutores / Coordinador: administra y confirma horarios.
  - Correo oficial del programa: gestiona inscripciones.
- Validaciones de agenda:
  - No permite fechas pasadas, fines de semana ni feriados.
  - Evita horas pasadas cuando se agenda para el dia actual.
  - Evita doble reserva del mismo bloque horario disponible.
- Correos automaticos:
  - Confirmaciones de horarios.
  - Confirmacion de reuniones agendadas.
  - Bienvenida al momento de inscribir personas.

## Estructura del proyecto

- `Code.gs`: logica principal (roles, seguridad, disponibilidad, agenda, correos, routing `doGet`).
- `index.html`: interfaz de agendamiento.
- `admin.html`: registro/edicion de horarios disponibles.
- `modificar.html`: confirmacion para mantener o modificar horarios.
- `sin_horario.html`: aviso para usuarios sin horarios registrados.
- `inscribir.html`: gestion de personas inscritas.
- `confirm_agenda.html`: confirmacion visual de reunion agendada.
- `confirm_horarios.html`: confirmacion visual de horarios guardados.
- `error_acceso.html`: pantalla de acceso denegado.
- `appscript.json`: manifiesto GAS.

## Configuracion requerida

1. Clonar o copiar este proyecto en Apps Script.
2. En **Project Settings > Script properties**, crear la propiedad:
   - `EMAIL_OFICIAL`: correo oficial del programa (se usa para permisos y copias de correo).
3. Configurar la hoja de calculo y nombres de pestañas definidos en `Code.gs`.
4. Habilitar servicio avanzado de Calendar API (v3), ya declarado en `appscript.json`.
5. Desplegar como Web App con acceso de dominio.

## Datos sensibles

Este repositorio no incluye correos institucionales especificos hardcodeados.
El correo oficial se configura fuera del codigo mediante `Script Properties`.

## Publicar en GitHub (repositorio `sistema-reuniones-tutorias`)

Ejecuta estos comandos en la carpeta del proyecto:

```powershell
git init
git add .
git commit -m "feat: version inicial sistema de reuniones tutorias"
git branch -M main
git remote add origin https://github.com/<tu-usuario>/sistema-reuniones-tutorias.git
git push -u origin main
```

Si prefieres con GitHub CLI:

```powershell
git init
git add .
git commit -m "feat: version inicial sistema de reuniones tutorias"
gh repo create sistema-reuniones-tutorias --public --source . --remote origin --push
```

## Notas

- Si el proyecto ya existe en GitHub, omite `gh repo create` y configura solo el `remote`.
- Antes de publicar, valida permisos de despliegue y pruebas de agendamiento en una cuenta de test.
