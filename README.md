# Proyecto Estudiantes

Proyecto de ciencia de datos organizado según CRISP-DM.

## Estructura

```text
Proyecto-estudiantes-2/
├── data/
│   ├── raw/          # Datos originales sin modificar
│   └── processed/    # Datos finales listos para modelado
├── notebooks/        # Notebooks técnicos de EDA, preparación, modelado y evaluación
├── models/           # Modelos entrenados
├── reports/
│   └── figures/      # Gráficos y visualizaciones exportadas
├── requirements.txt
└── README.md
```

## Flujo CRISP-DM

1. Comprensión de los datos y EDA: `notebooks/01_eda.ipynb`
2. Preparación de los datos: `notebooks/02_preprocesamiento.ipynb`
3. Modelado y comparación: `notebooks/03_modelado.ipynb`
4. Evaluación e interpretabilidad: `notebooks/04_evaluacion.ipynb`

La comprensión del negocio y las recomendaciones finales se documentan en el informe.

## Datasets Procesados

Los archivos en `data/processed/` se generan desde `notebooks/02_preprocesamiento.ipynb`.

- `multiclass_early.csv`: tres clases originales, sin variables curriculares del 1er/2do semestre.
- `multiclass_late.csv`: tres clases originales, con variables curriculares del 1er/2do semestre.
- `dropout_graduate_early.csv`: solo `Dropout` y `Graduate`, sin variables curriculares.
- `dropout_graduate_late.csv`: solo `Dropout` y `Graduate`, con variables curriculares.

## Modelos Entrenados

Los modelos se exportan desde `notebooks/03_modelado.ipynb` en formato `.joblib` dentro de `models/`.

- `model_exports.csv`: inventario de modelos exportados.
- `best_dropout_graduate_early.joblib`: mejor modelo para predicción temprana.
- `best_dropout_graduate_late.joblib`: mejor modelo para predicción tardía.

## Reportes Generados

Los resultados cuantitativos para el informe se exportan en `reports/`.

- `modeling_results.csv`: métricas train/test por modelo, incluyendo tiempos de entrenamiento y predicción.
- `cv_results.csv`: validación cruzada estratificada de 5 folds.
- `best_models.csv`: mejor modelo seleccionado por escenario.
- `evaluation_summary.csv`: evaluación final de los mejores modelos.
- `classification_report.csv`: métricas por clase.
- `error_summary.csv` y `prediction_errors.csv`: análisis de errores.
- `permutation_importance.csv`: interpretabilidad mediante importancia por permutación.
