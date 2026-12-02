# Subsidios y contribuciones por municipio

![Antes y después del proceso](portada.png)

> **In short (EN):** Python tool for the monthly subsidy billing a regulated services company sends to each
> municipality in one region. From the billing partner's report it builds, per municipality, the "report by concepts"
> Excel with a validation sheet and a live balance, generates the cover letters in Word/PDF, checks the expiry date
> printed inside each supporting PDF (tax ID, chamber of commerce, bank letter, auditor's certificates), drafts the
> request for missing documents, and prepares one e-mail per municipality with all attachments. It never changes source
> rows: it flags them for a person. Data and credentials are not included.

---

## Impacto

| Indicador | Resultado |
|---|---|
| Soportes vencidos que llegan a radicación | **0**: la fecha se lee dentro de cada PDF |
| Correos por entidad | **1 por entidad**, con adjuntos verificados |
| Validaciones automáticas | Hoja de **Validaciones** + **Balance** que se recalcula |
| Datos corregidos sin una persona | **0**: la herramienta señala, la persona decide |
| Pruebas automáticas | **3** |

## Sirve para cualquier empresa

- Empresas que cobran o reportan a varias entidades públicas cada mes
- Áreas que mantienen vigentes certificados (RUT, cámara de comercio, certificaciones bancarias)
- Cualquier proceso de facturación a terceros con oficio + anexo

---

## El problema

Cada mes se cobra a cada municipio el subsidio de los estratos bajos, menos las contribuciones. El insumo es el reporte
de la empresa que factura en la región, con dos meses de rezago. El paquete por municipio lleva el reporte por
conceptos, el oficio firmado, la factura y siete soportes con fechas de vigencia distintas.

Se hacía con:

- **tablas dinámicas** por municipio,
- **oficios editados** en Word cada mes,
- **soportes vencidos** que se descubrían al radicar,
- y correos con **diez adjuntos** armados a mano.

## La solución

```mermaid
flowchart LR
    A[Reporte del facturador] -->|1| B[Excel por municipio<br/>validaciones + balance]
    B -->|2| C[Oficio Word + PDF]
    D[Soportes PDF] -->|S| E[Vigencia leída<br/>dentro del PDF]
    C -->|3| F[Correo para firma]
    E --> G[Solicitud de lo que falta]
    F -->|4| H[Correo por municipio<br/>con todos los adjuntos]
    B & C & E -->|C| I[Checklist]
```

| Opción | Qué hace |
|---|---|
| S | Revisa los soportes de las dos empresas: ✅ OK · 🟡 por vencer · ❌ vencido o falta, y deja el borrador pidiendo solo lo necesario |
| 1 | Crea la carpeta del periodo (emisión menos dos meses) y el Excel por conceptos de cada municipio |
| 2 | Pide el radicado de cada oficio y genera el Word (y PDF) con fecha, mes, valor y tabla |
| 3 | Borrador del correo con valores, observación para la factura y los Word para firma |
| 4 | Valida factura y oficio firmados y deja un borrador por municipio con los adjuntos |
| C | Checklist en cinco grupos: qué está y qué falta para cada paso |

## Resultados

- **Ningún soporte vencido llega a radicación.** La fecha se lee dentro de cada PDF, no del nombre del archivo.
- **Las cifras se pueden auditar.** La hoja *Validaciones* señala lo raro (por ejemplo, un oficial con subsidio) y la
  hoja *Balance* se recalcula si la persona corrige una fila.
- **La herramienta no corrige datos por su cuenta**: las decisiones las toma una persona.
- **Correos completos a la primera**, con los adjuntos verificados.

## Decisiones técnicas que vale la pena mirar

- **Rezago de facturación explícito** (`MESES_REZAGO` en `config.py`): el reporte de septiembre corresponde al servicio de julio.
- **Tarifa plena = fijo + variable; valor = plena + subsidio o contribución**: las reglas están en `config.py`, por concepto.
- **El documento más reciente gana**: cuando llega un soporte nuevo basta con dejarlo en la carpeta.
- **Formato colombiano de moneda** en oficios y correos (`$ 12.345.678,00`).

## Estructura

```
├── menu.py / menu.bat     menú
├── paso0_soportes.py      vigencia de soportes y solicitud
├── paso1_reportes.py      Excel por municipio
├── paso2_oficios.py       oficios Word / PDF
├── paso3_correo.py        correo para firma
├── paso4_regional.py      correo por municipio
├── paso_checklist.py      checklist del mes
├── modulos/               reporte del facturador, Excel, oficio, soportes, fechas, correo
├── tests/                 pruebas unitarias (pytest)
├── config_ejemplo.py      municipios, conceptos, soportes, correos
└── instalar.bat
```

## Cómo usarlo

Requiere Windows con Outlook y Word. Las plantillas de oficio no se incluyen: crea `plantillas/oficio_<MUNICIPIO>.docx`.

1. Copia `config_ejemplo.py` como `config.py`.
2. Ejecuta `instalar.bat` y abre `menu.bat`.
3. Orden del mes: S → 1 → C → (revisar Excel) → 2 → 3 → (factura y oficio firmados) → C → 4.

Pruebas: `python -m pytest tests`

## Lo que sigue

Agregar el tercer municipio cuando empiece a facturar: solo requiere sumarlo a `MUNICIPIOS` y su plantilla.

## Sobre los datos

El repositorio no incluye datos de clientes, bases, planos, plantillas Word, rutas, correos ni credenciales de la empresa.
Los nombres de personas, empresas aliadas, sistemas internos y lugares se reemplazaron por roles o nombres genéricos
(`Regional A`, `Comercializadora`, `SISCOM`, `jefe@empresa.com`). Las cuentas y números que aparecen en el código y en las
pruebas son inventados.

---

**Andrés Felipe Galvis** · Ingeniero industrial · Analista de datos y automatización de procesos
[GitHub](https://github.com/afgalvis29)