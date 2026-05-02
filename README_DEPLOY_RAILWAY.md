# Railway Deploy Instructions

Upload this whole folder to one GitHub repo.

## Railway service 1: Backend
Root Directory: `backend`
Start command is already in `backend/railway.json`.

After deploy, open `/docs` on the backend URL.

## Railway service 2: Frontend
Root Directory: `frontend`
Set environment variable:

```env
NEXT_PUBLIC_API_URL=https://YOUR-BACKEND.up.railway.app
```

## Backend environment variable
After frontend deploys, set this on backend:

```env
ALLOWED_ORIGINS=https://YOUR-FRONTEND.up.railway.app
```

## Do not upload generated folders
Do not upload `venv`, `node_modules`, `.next`, or `__pycache__`.
