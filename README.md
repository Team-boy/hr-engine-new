# 薪税智算引擎

前后端分离项目：后端为 FastAPI，前端为 Vite + React。

## 本地启动

```bash
python3 -m venv backend/.venv
backend/.venv/bin/python -m pip install -r backend/requirements.txt

cd frontend
npm install
npm run build
cd ..

cd backend
.venv/bin/python -m uvicorn api.main:app --host 0.0.0.0 --port 8000
```

开发前端可另开终端运行：

```bash
cd frontend
npm run dev -- --host 0.0.0.0 --port 3000
```

访问地址：

- 前端开发服务：`http://localhost:3000/`
- 后端 API：`http://localhost:8000/api/health`
- 后端静态托管的生产前端：`http://localhost:8000/`

## 验证

```bash
backend/.venv/bin/python -m pytest backend/tests backend/test_*.py
cd frontend && npm run build
```

# hr-engine-new
