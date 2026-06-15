# Docker Deployment Guide

## 1) Prepare env file

Copy `.env.example` to `.env` and update values:

- `SECRET_KEY`
- `ADMIN_PASSWORD`
- (Optional) `ADMIN_USERNAME`
- (Optional) business configs

Linux/macOS:
```bash
cp .env.example .env
```

Windows PowerShell:
```powershell
Copy-Item .env.example .env
```

## 2) Start service

```bash
docker compose up -d --build
```

The app will run on:
`http://<server-ip>:5000`

## 3) Operations

View status:
```bash
docker compose ps
```

View logs:
```bash
docker compose logs -f meeting_checkin
```

Restart:
```bash
docker compose restart meeting_checkin
```

Stop:
```bash
docker compose down
```

## 4) Persistence

- SQLite DB path in container: `/data/meeting_checkin.db`
- Host mount path: `./data`
- Your data survives container rebuilds/restarts.

## 5) Production notes

- Do **not** use `python app.py` for production long-running service.
- Docker image runs with `gunicorn`:
  `gunicorn -w 1 -k gthread --threads 8 -b 0.0.0.0:5000 app:app`
  > Single worker (`-w 1`) is intentional — SQLite does not support concurrent writes from multiple processes. WAL mode + busy_timeout in the app handles thread-level concurrency safely.
- Put Nginx/Caddy in front for HTTPS and domain routing.
- Back up `./data/meeting_checkin.db` regularly.
