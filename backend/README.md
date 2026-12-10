# Backend

Локальная установка и запуск из корня репозитория:

```bash
cd backend
uv sync
uv run backend
```

Для VS Code выбери интерпретатор `backend/.venv/Scripts/python.exe` (Windows).

Запуск в Docker:

```bash
docker compose up --build
```

Сервис доступен на `http://localhost:8000`; проверка состояния – `GET /health`.
Остановка: `docker compose down`.