# Automatizacion: Nomina Transparente APF -> Dependencias.xlsx

## Que hace

Este script llena la columna `numero` del Excel usando la API oficial que consume el portal:

- Entrada: <https://nominatransparente.rhnet.gob.mx/nomina-APF>
- Salida: `C:\Users\ivan-\Documents\GitHub\Dependencias\Dependencias.xlsx`

En lugar de depender de clics de navegador, consulta directo:

1. `sectores.json` para obtener el `ramo`
2. `obtenerEntes` para obtener la `ur` de la institucion
3. `conteoPorInstitucion` para obtener el total exacto

Esta ruta es mas estable y mas rapida para completar muchas filas.

---

## Instalacion

```bash
pip install requests openpyxl
```

Python recomendado: 3.10+

---

## Primer paso (solo 1 valor)

Para validar primero una sola dependencia (tu caso inicial):

```bash
python llenar_dependencias.py --no-write
```

Por default consulta:

- Sector: `Secretaría de Gobernación`
- Institucion: `Secretaría de Gobernación`

Y muestra en consola el total (actualmente 3096), sin escribir en Excel por `--no-write`.

Si quieres forzar nombres manuales:

```bash
python llenar_dependencias.py --sector "Secretaria de Gobernacion" --institucion "Secretaria de Gobernacion" --no-write
```

---

## Escribir 1 valor en Excel

```bash
python llenar_dependencias.py --sector "Secretaria de Gobernacion" --institucion "Secretaria de Gobernacion"
```

Busca la fila sector+institucion y escribe el total en la columna `numero`.

---

## Completar todo el Excel

```bash
python llenar_dependencias.py --all
```

Comportamiento:

- Solo procesa filas con `numero` vacio
- Guarda progreso cada 5 filas
- Conserva formato del archivo con `openpyxl`

---

## Configuracion

En [llenar_dependencias.py](llenar_dependencias.py) puedes ajustar:

- `EXCEL_PATH`
- `GUARDAR_CADA`
- `PAUSA_SEG`

---

## Nota de robustez

El script normaliza acentos y puntuacion final (`;`, `,`) para mejorar coincidencias entre Excel y API.
