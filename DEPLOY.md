# Despliegue en DigitalOcean

## 1. Preparar servidor

```bash
sudo apt update
sudo apt install -y python3-venv python3-pip nginx
```

## 2. Subir proyecto

Ubicar el proyecto en:

```bash
/var/www/ejecuciongrl
```

## 3. Crear entorno Python

```bash
cd /var/www/ejecuciongrl
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## 4. Configurar variables

Crear `/etc/ejecuciongrl.env`:

```env
DJANGO_SECRET_KEY=CAMBIAR_CLAVE_SEGURA
DJANGO_DEBUG=False
DJANGO_ALLOWED_HOSTS=tu-dominio.com,www.tu-dominio.com,IP_DEL_SERVIDOR
DJANGO_CSRF_TRUSTED_ORIGINS=https://tu-dominio.com,https://www.tu-dominio.com
DJANGO_MEDIA_ROOT=/var/www/ejecuciongrl/exports
REPORTS_DOWNLOADS_ROOT=/var/www/ejecuciongrl/downloads
REPORTS_DEFAULT_PLIEGO=463
```

## 5. Preparar Django

```bash
cd /var/www/ejecuciongrl
source .venv/bin/activate
python manage.py migrate
python manage.py collectstatic --noinput
python manage.py check --deploy
```

## 6. Servicio Gunicorn

Crear `/etc/systemd/system/ejecuciongrl.service`:

```ini
[Unit]
Description=Ejecucion GRL Django
After=network.target

[Service]
User=www-data
Group=www-data
WorkingDirectory=/var/www/ejecuciongrl
EnvironmentFile=/etc/ejecuciongrl.env
ExecStart=/var/www/ejecuciongrl/.venv/bin/gunicorn ejecucion_grl_web.wsgi:application --bind 127.0.0.1:8000 --workers 3
Restart=always

[Install]
WantedBy=multi-user.target
```

Activar:

```bash
sudo systemctl daemon-reload
sudo systemctl enable ejecuciongrl
sudo systemctl start ejecuciongrl
sudo systemctl status ejecuciongrl
```

## 7. Nginx

Crear `/etc/nginx/sites-available/ejecuciongrl`:

```nginx
server {
    listen 80;
    server_name tu-dominio.com www.tu-dominio.com;

    client_max_body_size 100M;

    location /static/ {
        alias /var/www/ejecuciongrl/staticfiles/;
    }

    location /media/ {
        alias /var/www/ejecuciongrl/exports/;
    }

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
    }
}
```

Activar:

```bash
sudo ln -s /etc/nginx/sites-available/ejecuciongrl /etc/nginx/sites-enabled/
sudo nginx -t
sudo systemctl reload nginx
```

## 8. Comandos de reportes

```bash
python manage.py descargar_datos --anio 2026 --pliego 463
python manage.py generar_excel --anio 2026
python manage.py generar_ppt --anio 2026
```
