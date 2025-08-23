import logging

class SocketIOHandler(logging.Handler):
    def __init__(self, sio, sid=None):
        super().__init__()
        self.sio = sio
        self.sid = sid  # optional: send logs only to one client

    def emit(self, record):
        log_entry = self.format(record)
        if self.sid:
            # Send logs to only that connected client
            self.sio.emit("log", {"message": log_entry}, room=self.sid)
        else:
            # Broadcast logs to all clients
            self.sio.emit("log", {"message": log_entry})
