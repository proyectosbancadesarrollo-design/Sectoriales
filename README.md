# Sectoriales v1

Tablero sectorial en Streamlit (copia congelada de `v_prueba.py` al 21-dic-2026).

- App: `sectoriales_v1.py`
- Datos que usa la app: `data/intermediate/` y `data/geo/`
- Scripts ETL que regeneran esos datos: `scripts/` (necesitan los insumos de `raw/`, que no se suben, y un `.env` con `INEGI_TOKENS`; ver `.env.example`)

Correr local:

```
pip install -r requirements.txt
streamlit run sectoriales_v1.py
```
