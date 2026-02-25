#!/data/data/com.termux/files/usr/bin/bash
exec gunicorn -w 2 -b 0.0.0.0:${PORT:-8000} main:app
