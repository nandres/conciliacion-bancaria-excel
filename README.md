# Conciliación bancaria automática

[![CI](https://github.com/nandres/conciliacion-bancaria-excel/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/nandres/conciliacion-bancaria-excel/actions/workflows/ci.yml)

Muestra de trabajo con **datos ficticios**. Cruza el extracto del banco contra el libro contable, clasifica lo que queda sin emparejar y detecta errores de tipeo. El Excel final llega a diferencia cero con fórmulas, para que se pueda revisar cada paso.

![Conciliación en Excel que llega a diferencia cero](docs/portada.png)

## Cómo interpretar el reporte

- **Matched** muestra los cruces por referencia única e importe. Si falta una referencia, exige el mismo importe, coincidencia de la contraparte y un único candidato en cada lado dentro de cinco días.
- **Review** muestra candidatos con referencias incompatibles o repetidas, nombres que no coinciden o más de un cruce posible. Siguen pendientes en **Bank only** y **Books only**, sin ajustes automáticos. Aunque el saldo cierre en cero, hay que revisarlos antes de dar por conciliado el período.
- **Differences** separa diferencias de importe con referencia única o contraparte coincidente dentro de dos días. Los ajustes propuestos se incluyen en el saldo ajustado para mostrar su efecto. Verificalos con los comprobantes originales.

El script conserva los archivos de entrada y devuelve el código de salida 1 si el saldo ajustado difiere o quedan cruces pendientes en **Review**.

## Correrlo

Requiere Python 3.11 o superior.

```bash
pip install -r requirements.txt
python reconcile.py
```

En Windows también se puede abrir `reconcile.bat` con doble clic.

| Carpeta o archivo | Para qué sirve |
|---|---|
| `input/` | El extracto del banco y el libro contable |
| `output/` | La conciliación en Excel |
| `generate_sample_data.py` | Crea los datos de ejemplo |

Ejecutá `python -m unittest -v` para probar las reglas de cruce. El CI corre esas pruebas, genera el reporte completo y abre el Excel resultante.

## Licencia

Software propietario: ver [LICENSE](LICENSE).

Hecho por **Marcos Arellano** · [marcosarellano.vercel.app](https://marcosarellano.vercel.app/)
