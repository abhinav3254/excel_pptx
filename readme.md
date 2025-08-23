uvicorn app.main:app --reload
pip install "python-socketio[asyncio_client]" fastapi uvicorn

uvicorn app.main:socket_app --reload