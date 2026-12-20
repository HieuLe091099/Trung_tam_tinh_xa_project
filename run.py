import threading
import webbrowser

from app import create_app


app = create_app()


if __name__ == '__main__':
    url = 'http://127.0.0.1:5000'
    print(f'Server running at {url}')
    threading.Timer(1, webbrowser.open, args=(url,)).start()
    app.run(host='127.0.0.1', port=5000, debug=False, use_reloader=False)
