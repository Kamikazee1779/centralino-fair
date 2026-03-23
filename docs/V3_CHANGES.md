# CentralinoFair V3 — cambios principales

## Mejoras del motor de fairness
- Prioriza bloques de 2–3 horas.
- Penaliza con fuerza una segunda visita al centralino el mismo día.
- Desincentiva bloques aislados de 1 hora cuando hay alternativas razonables.

## Review workbook
- La revisión humana ahora se hace directamente en `Vista_Preview`.
- `Selezione_Umana` queda como hoja técnica espejo.
- Se añadieron eventos especiales al dropdown:
  - Tertulia con Ospite
  - JUMP
  - Festeggiamento
  - Evento Speciale

## Confirmación
- Los eventos especiales son válidos y no suman minutos a ninguna persona.

## Reporte final
- Soporta eventos especiales.
- Intenta exportar también un PDF de la primera hoja del Excel final.

## Build de EXE
- Se añadió soporte de `pywin32` para la exportación PDF vía Excel en Windows.
