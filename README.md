# Lead Instant Response Bot

Servicio webhook en Python (FastAPI) para **agencias de marketing, inmobiliarias y negocios con formularios web / Meta Ads**. Recibe cada lead, valida su correo, evita duplicados con SQLite, lo califica con OpenAI, envía respuesta inmediata por correo SMTP y exporta de forma segura a Excel (`.xlsx`).

## Características de confiabilidad
- **Autenticación obligatoria** por header X-Webhook-Secret; el servicio no arranca si WEBHOOK_SECRET falta.
- **Deduplicación en SQLite** por `(email, source)`: reintentos de formularios no envían correos repetidos al cliente ni duplican filas.
- **Fallback ante fallos de IA/SMTP**: nunca pierde un lead si OpenAI o el servidor SMTP fallan temporalmente.
- **Escritura Excel thread-safe y sanitizada** contra *Excel formula injection*.

## Instalación y uso
```bash
uv sync
cp .env.example .env
uv run uvicorn app:app --reload --port 8001
```

## Pruebas automatizadas
```bash
uv run pytest
```

## Seguridad y reintentos

WEBHOOK_SECRET es obligatorio y el servicio rechaza solicitudes si falta. Define la misma clave en el formulario que envía el lead. Si un envío SMTP falla, el próximo reintento del mismo lead vuelve a intentar el correo.
