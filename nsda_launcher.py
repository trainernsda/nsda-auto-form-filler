import sys
import os
import time
import subprocess
import webbrowser
import threading
import socket

NSDA_PORT = 8502
NSDA_URL = f"http://127.0.0.1:{NSDA_PORT}"

def kill_process_on_port(port):
    try:
        result = subprocess.run(f'netstat -ano | findstr :{port}', shell=True, capture_output=True, text=True)
        if result.stdout:
            for line in result.stdout.strip().split('\n'):
                parts = line.split()
                if len(parts) >= 5 and parts[3] == 'LISTENING':
                    pid = parts[4]
                    subprocess.run(f'taskkill /F /PID {pid}', shell=True, capture_output=True)
                    time.sleep(1)
    except Exception:
        pass

def wait_for_port(port, timeout=60):
    start = time.time()
    while time.time() - start < timeout:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=1):
                return True
        except (ConnectionRefusedError, OSError):
            time.sleep(0.5)
    return False

def open_browser_when_ready():
    if wait_for_port(NSDA_PORT, timeout=60):
        time.sleep(1)
        try:
            webbrowser.get('chrome').open(NSDA_URL, new=2)
        except:
            webbrowser.open(NSDA_URL, new=2)

if getattr(sys, 'frozen', False):
    try:
        from streamlit.web import bootstrap
        kill_process_on_port(NSDA_PORT)
        script_path = os.path.join(sys._MEIPASS, "nsda_app_ui.py")
        flag_options = {
            "server.port": NSDA_PORT,
            "server.headless": True,
            "server.address": "127.0.0.1",   # localhost এর বদলে 127.0.0.1
            "global.developmentMode": False,
        }
        threading.Thread(target=open_browser_when_ready, daemon=True).start()
        bootstrap.load_config_options(flag_options=flag_options)
        bootstrap.run(script_path, "streamlit run", [], flag_options)
        sys.exit()
    except Exception:
        import traceback
        traceback.print_exc()
        input("Press Enter to exit...")
else:
    from streamlit.web import cli as stcli
    script_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "nsda_app_ui.py")
    sys.argv = ["streamlit", "run", script_path, "--server.port", str(NSDA_PORT)]
    sys.exit(stcli.main())