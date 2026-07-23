# -*- coding: utf-8 -*-
"""
run_app.py — единая точка запуска для собранной (portable) версии программы.

Обычные пользователи НЕ запускают "streamlit run app.py" вручную.
Вместо этого запускается этот файл: он сам поднимает сервер Streamlit
на localhost и автоматически открывает браузер с программой.
"""

import os
import sys
import threading
import time
import webbrowser

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
APP_FILE = os.path.join(BASE_DIR, "app.py")

PORT = 8765
URL = f"http://localhost:{PORT}"


def _disable_first_run_prompt():
    """
    При самом первом запуске Streamlit обычно спрашивает email в консоли.
    Так как окно консоли скрыто, программа "зависнет", ожидая ответа,
    которого никто не увидит. Поэтому заранее создаём файлы настроек,
    чтобы Streamlit не задавал этот вопрос и не отправлял статистику.
    """
    config_dir = os.path.join(os.path.expanduser("~"), ".streamlit")
    os.makedirs(config_dir, exist_ok=True)

    credentials_path = os.path.join(config_dir, "credentials.toml")
    if not os.path.exists(credentials_path):
        with open(credentials_path, "w", encoding="utf-8") as f:
            f.write('[general]\nemail = ""\n')

    config_path = os.path.join(config_dir, "config.toml")
    if not os.path.exists(config_path):
        with open(config_path, "w", encoding="utf-8") as f:
            f.write(
                "[browser]\n"
                "gatherUsageStats = false\n"
                "\n"
                "[server]\n"
                "headless = true\n"
            )


def _open_browser_when_ready():
    time.sleep(2.5)
    try:
        webbrowser.open(URL)
    except Exception:
        pass


def main():
    _disable_first_run_prompt()

    threading.Thread(target=_open_browser_when_ready, daemon=True).start()

    sys.argv = [
        "streamlit",
        "run",
        APP_FILE,
        "--server.headless=true",
        "--server.port", str(PORT),
        "--server.address=localhost",
        "--global.developmentMode=false",
    ]

    from streamlit.web import cli as stcli
    sys.exit(stcli.main())


if __name__ == "__main__":
    main()
