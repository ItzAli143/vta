FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=10000 \
    FLASK_ENV=production

WORKDIR /app
COPY requirements.txt /app/requirements.txt
RUN pip install --upgrade pip && pip install -r requirements.txt

COPY . /app

# Precompress static assets
RUN python -m whitenoise.compress public/

EXPOSE 10000
# Use shell form so ${PORT} is expanded at runtime (Render sets PORT)
CMD gunicorn -c config/gunicorn.conf.py app:app --bind 0.0.0.0:${PORT:-10000}