# ERS Cierre Fiscal AI

**ERS Global Consulting** | Sistema de diagnostico y pre-cierre contable y fiscal con inteligencia artificial.

---

## Que es esto

Plataforma web que permite a los contadores y asistentes de ERS Global Consulting conectar las carpetas de sus clientes en Google Drive y obtener automaticamente un diagnostico de pre-cierre contable y fiscal, con hallazgos priorizados y recomendaciones segun el marco normativo colombiano.

> "Si cerraran hoy, como quedarian?"

---

## Estructura del proyecto

```
ers-cierre-fiscal-ai/
├── pipeline/           # Motor de analisis: agentes, scripts Python, modulos
│   ├── agentes/        # 18 agentes especializados (recepcion, P1-P12, bancos, M7-M9, revisor)
│   ├── scripts/        # Herramientas Python de calculo y verificacion
│   ├── tests/          # Pruebas automaticas
│   ├── build/          # Fuentes de agentes y scripts de generacion
│   ├── modulos.json    # Registro de modulos: insumos, dependencias, entregables
│   ├── CLAUDE.md       # Reglas del pipeline para agentes IA
│   └── LEEME.md        # Guia de uso del pipeline
│
└── webapp/             # Aplicacion web
    ├── frontend/       # Interfaz: dashboard, clientes, reportes
    ├── backend/        # PHP: autenticacion, Google Drive API, Claude API
    ├── database/       # Esquema MySQL: usuarios, empresas, analisis, audit log
    └── deploy/         # Scripts de despliegue en cPanel
```

---

## Tecnologia

| Capa | Tecnologia |
|---|---|
| Frontend | HTML, CSS, JavaScript (vanilla) |
| Backend | PHP 8+ |
| Base de datos | MySQL (cPanel) |
| Integracion archivos | Google Drive API v3 |
| Motor de IA | Claude API (Anthropic) |
| Hosting | cPanel - `app.ersglobalconsulting.com` |

---

## Documentos minimos por cliente

| Documento | Obligatorio | Modulos que activa |
|---|---|---|
| Balance de prueba por terceros (Excel/CSV) | Si | P1 al P9, M9, REV |
| Ultima declaracion de renta | No | P10, P11, M7 |
| Declaraciones de IVA del periodo | No | P12 |
| Extracto bancario + libro auxiliar | No | BANCOS |
| Nomina / colillas PILA | No | P7 |

---

## Reportes y entregables de la app

1. **Dashboard de clientes**: semaforo de estado (al dia / con alertas / critico)
2. **Reporte de pre-cierre**: hallazgos por area, brechas normativas, recomendaciones propositivas
3. **Asientos propuestos**: borradores para aprobacion del contador
4. **Log de actividad**: trazabilidad completa de quien hace que con cada cliente
5. **Descargables**: PDF y Excel del reporte

---

## Usuarios y acceso

- Acceso por usuario y contrasena
- Todos los usuarios ven todos los clientes
- Audit log inmutable: cada accion queda registrada (usuario, fecha, cliente, accion)
- Administrador (Rafael Sandoval) ve el log completo

---

## Marco normativo cubierto

- NIIF para las Pymes (Grupo 2) - por defecto
- NIIF Plenas (Grupo 1) - cuando los documentos de la empresa lo indican
- Contabilidad simplificada (Grupo 3) - cuando aplica
- Estatuto Tributario colombiano
- Codigo Sustantivo del Trabajo (nomina y prestaciones)

---

## Despliegue

Ver `webapp/deploy/` para instrucciones de instalacion en cPanel via ZIP.

---

## Seguridad y privacidad

- Archivos de clientes: se leen de Google Drive en transito, nunca se almacenan en el servidor
- Solo se guarda en base de datos: el analisis (texto), los hallazgos y el log de acciones
- HTTPS obligatorio (SSL activo en ersglobalconsulting.com)
- Cumplimiento Ley 1581 de 2012 (habeas data)

---

*ERS Global Consulting | rsandoval@ersglobalconsulting.com*
