# isn-nomina

Automatiza el cálculo mensual del **ISN (Impuesto Sobre Nómina)** en México a partir de los PDFs de nómina que genera **NOI**, y llena con esos datos el papel de trabajo en Excel de cada empresa.

> Este repositorio contiene **solo código**. Los PDFs, los Excel, el catálogo de empresas y cualquier archivo con RFCs o montos viven fuera de él y están excluidos en `.gitignore`.

## Qué hace

1. Lee los PDFs de nómina de NOI de la carpeta del mes.
2. Identifica a cada empresa por el RFC y el registro patronal del PDF, contra un catálogo.
3. Clasifica las percepciones en sueldos y gratificaciones especiales, y calcula la base del ISN.
4. Calcula el impuesto: 3% fuera de CDMX; en CDMX muestra 4% y también 3% (con reducción por pago en tiempo).
5. Escribe sueldos, gratificaciones y número de trabajadores en el Excel de cada empresa.
6. Muestra un resumen con lo escrito, los conflictos y lo que falta revisar.

Antes de escribir hace un respaldo del Excel. Si una celda ya tiene otro valor, no la toca y la reporta como conflicto.

| Archivo | Para qué sirve |
|---|---|
| `isn.py` | Proceso mensual completo, para todas las empresas |
| `leer_nomina_noi.py` | Lee los PDFs y calcula la base; no modifica ningún Excel |
| `llenar_excel_isn.py` | Llena el Excel de una sola empresa |

## Instalación

Probado con Python 3.9 en macOS.

```bash
git clone https://github.com/contre99r-pixel/isn-nomina.git
cd isn-nomina
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Preparar los datos

Por defecto, los datos se buscan en `~/Documents/ISN`. Para usar otra carpeta, define la variable de entorno `ISN_RAIZ`.

```text
~/Documents/ISN/
├── catalogo_empresas_ISN.csv
├── omitir.csv                                  (opcional)
└── 2026/
    ├── 11 NOVIEMBRE/                           PDFs de NOI (admite subcarpetas)
    ├── 12 DICIEMBRE/
    ├── <EMPRESA>_3%Sobre Nomina_2026.xlsx
    └── _respaldos/                             (se crea sola)
```

La carpeta del mes se reconoce por el número con el que empieza su nombre.

**`catalogo_empresas_ISN.csv`** lleva estas columnas:

```csv
RAZON_SOCIAL,RFC,REG_PATRONAL,ESTADO_ISN
```

`ESTADO_ISN` define la tasa; usa `CDMX` para Ciudad de México. Si una empresa no está en el catálogo o no tiene estado, su ISN no se calcula y se avisa.

**`omitir.csv`** enlista las empresas cuyo Excel no se debe llenar:

```csv
rfc,motivo
```

**Excel de cada empresa:** necesita una hoja cuyo nombre empiece con `QUIN` y otra con `SEM`, con enero en el renglón 5 y diciembre en el 16. Las columnas exactas están al inicio de `llenar_excel_isn.py`.

## Uso

Primero simula, para ver qué se escribiría sin modificar nada:

```bash
python isn.py noviembre --simular
```

Si el resultado es correcto, ejecútalo de verdad (con el Excel cerrado):

```bash
python isn.py noviembre
```

El mes puede ir como nombre, abreviatura o número, y el año es opcional (por defecto, el actual):

```bash
python isn.py enero 2027
```

### Solo leer los PDFs

```bash
python leer_nomina_noi.py ~/Documents/ISN/2026 --mes "11 NOVIEMBRE"
```

Con `--csv PREFIJO` guarda además el detalle en archivos CSV. Contienen datos de nómina: no los compartas ni los subas.

### Llenar el Excel de una sola empresa

Sin `--escribir` solo simula:

```bash
python llenar_excel_isn.py CARPETA_PDFS EXCEL_EMPRESA --rfc RFC_EMPRESA --mes "11 NOVIEMBRE"
```

## Reglas principales

- El mes del ISN es el de la **fecha de pago**, no el del periodo trabajado.
- La base son las percepciones brutas, nunca el neto.
- No entran las nóminas de asimilados a salarios, los reversos ni los reembolsos.
- Los subsidios por incapacidad o maternidad no se suman: se marcan para revisión.
- El aguinaldo va en gratificaciones especiales de la primera quincena del mes en que se paga.
- Cada trabajador se cuenta una sola vez al mes.

La lista completa está al inicio de `leer_nomina_noi.py`.

## Limitaciones

- Solo lee reportes de NOI con texto; no funciona con PDFs escaneados ni de otros sistemas.
- El resultado es un apoyo para el papel de trabajo: revísalo antes de presentar la declaración.
