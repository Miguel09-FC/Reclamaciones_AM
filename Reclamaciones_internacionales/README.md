# Automatización de reclamaciones internacionales

Script de **Google Apps Script** que automatiza la gestión semanal de facturas en mora para equipos comerciales internacionales. Lee un extracto contable, genera informes personalizados por Account Manager y país, y envía notificaciones por correo con control de revisión previa.

> Proyecto desarrollado en entorno corporativo. Esta versión está **anonimizada** para uso en portfolio.

---

## Qué problema resuelve

En una empresa con varias sociedades y operaciones en distintos países, el departamento de tesorería necesitaba avisar periódicamente a cada Account Manager (AM) sobre el estado de deuda de sus clientes. El proceso manual —filtrar datos, crear Excel, compartir en Drive y redactar correos— era repetitivo y propenso a errores.

Este sistema lo automatiza manteniendo un **paso de revisión humana** antes del envío.

---

## Flujo de trabajo

```
Extracto contable → Filtros y reglas → Excel por AM + País → Revisión → Cola de envío → Correos
```

1. **Generar hojas** — Crea un Google Sheet por cada combinación AM + país con facturas pendientes, los guarda en Drive y registra el envío pendiente en la pestaña *Cola Envío*.
2. **Revisar** — El equipo comprueba datos y totales antes de enviar.
3. **Enviar correos** — Solo se envían filas con estado *Pendiente envío*; máximo 90 correos por ejecución.

Opcionalmente, un trigger programado (lunes 16:30, Europe/Madrid) ejecuta solo la fase 1.

---

## Funcionalidades destacadas

| Área | Detalle |
|------|---------|
| **Segmentación** | Un archivo independiente por AM y país cuando hay facturas en varios mercados |
| **Filtros** | Exclusión de clientes, AMs y filas marcadas para no enviar |
| **Permisos Drive** | AM como editor, destinatarios en copia como lectores, sin notificación de Google |
| **Cola de envío** | Trazabilidad de estados: pendiente, enviado, error, omitido |
| **Guía integrada** | Pestaña visual de ayuda generada desde el propio script |

---

## Stack tecnológico

- **Google Apps Script** (JavaScript)
- **Google Sheets** como base de datos y panel de control
- **Google Drive API** (permisos silenciosos vía REST)
- **MailApp** para envío de correos HTML

---

## Estructura del repositorio

| Archivo | Descripción |
|---------|-------------|
| `code.js` | Lógica principal: menú, triggers, generación de informes, cola de envío y envío de correos |
| `guia.js` | Generador de la pestaña de documentación visual para usuarios finales |

---

## Pestañas del Google Sheet (referencia)

- **Extracto 2** — Datos de facturas en mora (origen)
- **DATA** — CC por país; varias filas pueden mapear a la misma sociedad/país (ej. Sociedad 1, Sociedad 2…)
- **Lista No Enviar** — Clientes excluidos
- **Lista AM No Enviar** — Account Managers excluidos
- **Cola Envío** — Panel de control (se crea automáticamente)

---

## Configuración para despliegue

Antes de usar el script en un entorno real, sustituir en `code.js`:

- `FOLDER_ID` — ID de la carpeta raíz de Google Drive
- `FIRMA_HTML` — Firma de correo del remitente

En la hoja **DATA**, usar identificadores genéricos para las sociedades del grupo (Sociedad 1, Sociedad 2, etc.) si se comparte el proyecto públicamente.

---

## Para el currículum (resumen breve)

**Automatización de reclamaciones internacionales** — Desarrollo de un sistema en Google Apps Script que procesa extractos de facturas en mora, genera informes segmentados por Account Manager y país, gestiona permisos en Drive y orquesta el envío masivo de correos con cola de revisión, filtros de exclusión y programación automática semanal.
