# Sectoriales v2

Tablero sectorial en Streamlit (versión en desarrollo; partió de `sectoriales_v1` el 28-dic-2026).

- App: `sectoriales_v2.py`
- Datos que usa la app: `data/intermediate/` y `data/geo/`
- Scripts ETL que regeneran esos datos: `scripts/` (necesitan los insumos de `raw/`, que no se suben, y un `.env` con `INEGI_TOKENS`; ver `.env.example`)

Correr local:

```
pip install -r requirements.txt
streamlit run sectoriales_v2.py
```
