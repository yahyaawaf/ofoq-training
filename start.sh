#!/usr/bin/env bash
set -e
flask --app app init-db
exec gunicorn -c gunicorn.conf.py app:app
