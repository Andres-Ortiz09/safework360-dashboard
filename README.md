# SafeWork 360 - Dashboard de capacitación

Dashboard en Streamlit que lee `SafeWork360_Evaluaciones.xlsx` (hoja `Evaluaciones`) en modo lectura.

## Ejecutar local
pip install -r requirements.txt
streamlit run app.py

## Ejecutar con Docker
docker build -t safework360-dashboard .
docker run -p 8501:8501 safework360-dashboard
Abrir http://localhost:8501

## Pruebas
pip install pytest
pytest -v

## CI/CD
El workflow `.github/workflows/ci.yml` valida el Excel, ejecuta pruebas y construye la imagen Docker en cada push y pull request.

Nota: "Certificados por emitir" indica elegibilidad (aprobados), no PDF generados.