# Положить в: /opt/xlsx_cleaner/cleaning/gunicorn.conf.py

bind = "127.0.0.1:9000"
workers = 2
worker_class = "sync"
timeout = 600
graceful_timeout = 60
max_requests = 500
max_requests_jitter = 50
accesslog = "-"
errorlog = "-"
loglevel = "info"
