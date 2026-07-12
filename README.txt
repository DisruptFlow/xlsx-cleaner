========================================
  Очиститель Excel-файлов (xlsx)
========================================

Требования (всё уже есть на сервере):
  - Python 3.12
  - Django 5.x (установлен через apt-get)
  - openpyxl (установлен через apt-get)
  - gunicorn (установлен через apt-get)

Без pip. Без Office. Только стандартная библиотека + системные пакеты.

----------------------------------------
БЫСТРЫЙ СТАРТ
----------------------------------------

1. Скопируйте папку xlsx_cleaner_django на сервер, например в /home/user/

2. Перейдите в папку проекта:
   cd /home/user/xlsx_cleaner_django

3. Проверьте что Django видит проект:
   python3 manage.py check

4. Запустите через gunicorn:
   gunicorn -c gunicorn.conf.py xlsx_cleaner_django.wsgi:application

5. Откройте в браузере:
   http://адрес-сервера:8000/

----------------------------------------
НАСТРОЙКА ПЕРЕД ЗАПУСКОМ
----------------------------------------

В файле xlsx_cleaner_django/settings.py:

  SECRET_KEY = 'change-me-in-production-use-random-string-here'
  # Замените на случайную строку, например:
  # python3 -c "import secrets; print(secrets.token_hex(32))"

  ALLOWED_HOSTS = ['*']
  # Или укажите конкретный IP/домен:
  # ALLOWED_HOSTS = ['192.168.1.100', 'myserver.local']

  DEBUG = True
  # На боевом сервере поставьте False

----------------------------------------
ЕСЛИ НУЖЕН NGINX СПЕРЕДИ
----------------------------------------

Пример конфига /etc/nginx/conf.d/xlsx_cleaner.conf:

  server {
      listen 80;
      server_name ваш-домен-или-ip;

      client_max_body_size 200M;

      location / {
          proxy_pass http://127.0.0.1:8000;
          proxy_set_header Host $host;
          proxy_set_header X-Real-IP $remote_addr;
          # большие xlsm/xlsb обрабатываются дольше — поднимаем таймауты
          proxy_read_timeout    600;
          proxy_send_timeout    600;
          proxy_connect_timeout 60;
          # буфер запроса в память не копируем, отдаём файл потоком
          proxy_request_buffering off;
      }
  }

----------------------------------------
АВТОЗАПУСК (systemd)
----------------------------------------

Создайте /etc/systemd/system/xlsx-cleaner.service:

  [Unit]
  Description=Excel Cleaner
  After=network.target

  [Service]
  User=user
  WorkingDirectory=/home/user/xlsx_cleaner_django
  ExecStart=/usr/bin/gunicorn -c gunicorn.conf.py xlsx_cleaner_django.wsgi:application
  Restart=always

  [Install]
  WantedBy=multi-user.target

Затем:
  systemctl enable xlsx-cleaner
  systemctl start xlsx-cleaner

----------------------------------------
ЧТО УМЕЕТ ПРИЛОЖЕНИЕ
----------------------------------------

  [x] Исправить используемый диапазон (Ctrl+End → последняя строка с данными)
  [x] Полная очистка форматирования (через замену styles.xml внутри zip)
  [x] Очистить только заливку и границы (шрифты и числовые форматы остаются)
  [x] Сообщить об условном форматировании по цвету (при анализе)
  [x] Снять защиту листов паролем
  [x] Разорвать внешние связи (файл открывается без запроса обновить)
