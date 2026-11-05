# Conciliación bancaria automática

[![CI](https://github.com/nandres/conciliacion-bancaria-excel/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/nandres/conciliacion-bancaria-excel/actions/workflows/ci.yml)

Muestra de trabajo con **datos ficticios**. Cruza el extracto del banco contra el libro contable, clasifica lo que queda sin emparejar y detecta errores de tipeo. El Excel final llega a diferencia cero con fórmulas, para que se pueda revisar cada paso.

![Conciliación en Excel que llega a diferencia cero](docs/portada.png)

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

El CI corre el script completo y abre el Excel que genera.

## Licencia

Software propietario: ver [LICENSE](LICENSE).

Hecho por **Marcos Arellano** · [marcos-arellano.vercel.app](https://marcos-arellano.vercel.app)
