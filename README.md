# Conciliación bancaria automática

Muestra de trabajo con **datos ficticios**. Cruza el extracto del banco contra el libro contable, clasifica lo que queda sin emparejar y detecta errores de tipeo. El Excel final llega a diferencia cero con fórmulas.

```bash
pip install -r requirements.txt
python reconcile.py
```

En Windows también se puede abrir `reconcile.bat`. Los archivos de entrada están en `input/`, el resultado en `output/` y `generate_sample_data.py` crea los datos de ejemplo.

Hecho por Marcos Arellano · [marcos-arellano.vercel.app](https://marcos-arellano.vercel.app)
