# Frontend – АРМ инспектора КНД Минтранса

Веб-интерфейс (React + TypeScript + Vite + Tailwind CSS v4 + Leaflet + Recharts) для визуализации всех возможностей бэкенда.

## Локальная разработка

```bash
cd frontend
npm install
npm run dev
```

Фронтенд поднимется на `http://localhost:5173` и проксирует `/api/*` на бэкенд `http://localhost:8000`.

## Продакшен-сборка (встраивается в FastAPI)

```bash
cd frontend
npm run build
```

Собранные файлы попадают в `frontend/dist`, откуда их автоматически раздаёт FastAPI на `http://localhost:8000/` (локально и в Docker).
