# Demo Día 1 — Consolidador y Auditor Automático de Excel/CSV

Aplicación web en Python + Streamlit lista para ejecutar en local o desplegar **gratis (\$0)** en internet.

## 1. Ejecutar en tu PC (VS Code)

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

*(El botón **"🚀 Cargar 12 archivos demo"** genera los archivos de ejemplo automáticamente si aún no existen).*

## 2. Subirla gratis a internet (Streamlit Community Cloud)

1. Abre [app.py](./app.py) y cambia `573000000000` en `CONTACT_WHATSAPP_URL` por tu número real de WhatsApp (y tu enlace de Fiverr/Workana cuando lo tengas).
2. Crea un repositorio en [github.com](https://github.com) (público o privado) y sube esta carpeta (`app.py`, `consolidar_excel.py`, `generate_messy_data.py`, `requirements.txt`, `.gitignore`):
   ```powershell
   git init
   git add .
   git commit -m "Consolidador Excel Pro v1"
   git branch -M main
   git remote add origin https://github.com/TU_USUARIO/consolidador-excel-pro.git
   git push -u origin main
   ```
3. Entra a [share.streamlit.io](https://share.streamlit.io) e inicia sesión con tu cuenta de GitHub.
4. Haz clic en **Create app** → selecciona tu repositorio, rama `main`, archivo principal `app.py` → **Deploy**.
5. En 2 minutos tendrás un enlace público (`https://tu-app.streamlit.app`) listo para compartir con clientes, conocidos o en tus redes.
