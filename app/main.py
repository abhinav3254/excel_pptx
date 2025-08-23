import socketio
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.controller import upload_controller
from app.controller.socket_controller import SocketController

app = FastAPI()

sio = socketio.AsyncServer(async_mode='asgi', cors_allowed_origins='*')

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Register all socket events from your controller
SocketController(sio)  # pass the sio server instance to your controller

app.include_router(upload_controller.router, prefix="/api")

socket_app = socketio.ASGIApp(sio, other_asgi_app=app)
