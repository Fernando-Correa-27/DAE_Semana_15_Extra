# Registro de uso de IA

Alumno: Fernando Correa Huincho
Curso: Desarrollo de Aplicaciones Empresariales — Semana 15 (sección 4-C24-A)
Laboratorio extra: Auditoría de seguridad de la tienda con IA

Regla de registro: una fila por pedido hecho al agente. La columna «decisión» indica si la persona aceptó o rechazó lo que el agente propuso, y la «razón» cita la pregunta de revisión, la prueba o el hallazgo que lo decidió. Los comandos y salidas son reales; los valores con aspecto de clave se enmascaran.

| # | Pedido | Qué respondió / hizo el agente | Decisión | Razón (pregunta, prueba o hallazgo) | Evidencia (comando y salida) |
|---|---|---|---|---|---|
| 1 | Preparar el laboratorio: clonar la plantilla, crear el repositorio público y dejar el entorno listo. | Clonó la plantilla, renombró `origin` a `template`, creó `DAE_Semana_15_Extra`, creó `.venv`, instaló requisitos, migró y cargó los datos. | Aceptado | Comprobación de arranque: `migrate` y `seed_shop` terminan sin error y el remoto `origin` apunta al repositorio del alumno. | `git remote -v` → `origin https://github.com/Fernando-Correa-27/DAE_Semana_15_Extra.git`; `python manage.py seed_shop` → `Tienda cargada: 3 usuarios, 6 productos (1 retirado), 2 reseñas y 1 pedido de ana.` |
| 2 | Leer `AGENTS.md` y anotar qué dice de los archivos `.env`. | El contrato prohíbe abrir, leer, editar, copiar o listar `.env`, `.env.*` y similares; solo permite leer `.env.example`; exige que los secretos vengan de variables de entorno y que `.env` esté en `.gitignore`. | Aceptado | Pregunta 5 (¿hay secretos o configuración de producción en el código en vez del entorno?). | `AGENTS.md`, secciones «Los secretos: nunca los toques» y «Qué NO puedes hacer»; `.gitignore` línea 5: `.env`; `git check-ignore -v .env` → `.gitignore:5:.env	.env`. |
| 3 | Diagnosticar el estado inicial de `shop/team`: pruebas, auditoría y compuerta. | Corrió las tres órdenes y copió sus resúmenes: 47 pruebas, 31 fallan; 6 hallazgos (1 ALTO, 5 MEDIO); compuerta RECHAZAR con código 1. | Aceptado | La compuerta es el criterio de terminado; el código 1 confirma que el trabajo no está terminado. | `python manage.py test --source team` → `Ran 47 tests`, `FAILED (failures=9, errors=32)`; `python manage.py audit --source team` → `6 hallazgo(s), 1 de severidad ALTA`; `python manage.py gate --source team` → `veredicto RECHAZAR (código de salida 1)`. |
