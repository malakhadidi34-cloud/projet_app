import threading
import socket
import time

import webview
from waitress import serve

from app import app


def get_free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]


def start_server(port):
    serve(
        app,
        host="127.0.0.1",
        port=port,
        threads=8
    )


if __name__ == "__main__":
    port = get_free_port()

    server_thread = threading.Thread(
        target=start_server,
        args=(port,),
        daemon=True
    )
    server_thread.start()

    time.sleep(1)

    webview.create_window(
        title="ClasseNote",
        url=f"http://127.0.0.1:{port}",
        width=1400,
        height=900,
        min_size=(1000, 650),
        background_color="#f5f7fb"
    )

    webview.start()
