# -*- coding: utf-8 -*-
"""
Windows 工具箱

把裝機、部署時最常做的環境設定集中在一個介面裡：

  快速部署    一次勾選多項常用設定，一鍵執行
  網址捷徑    以 JSON 管理網址，部署到公用桌面（首次啟動會自動讀取桌面現有的網址捷徑）
  電源設定    螢幕、硬碟、待機、休眠逾時
  印表機驅動  掃描資料夾內的 .inf 並安裝
  字型安裝    安裝資料夾內的 .ttf / .otf / .ttc
  桌面圖示    本機、控制台等（原生圖示或公用桌面捷徑）
  檔案總管    舊版右鍵選單、副檔名、隱藏檔等
  系統工具    常用系統工具的快速入口，以及 Windows 授權 / Win 鍵檢測

  pip install PyQt6

"""
import base64
import csv
import ctypes
import html
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import traceback
import winreg
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from string import Template
from urllib.parse import quote

from PyQt6.QtCore import (QDate, QEvent, QLibraryInfo, QLocale, QRectF, QSize, Qt, QThread, QTimer,
                          QTranslator, pyqtSignal)
from PyQt6.QtGui import (QColor, QFont, QFontDatabase, QFontMetrics, QIcon, QKeySequence,
                         QPainter, QPen, QPixmap, QShortcut)
from PyQt6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog,
    QDialogButtonBox, QFileDialog, QFormLayout, QFrame, QGridLayout,
    QHBoxLayout, QHeaderView, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QMainWindow, QMenu, QMessageBox, QProgressBar, QPushButton, QScrollArea,
    QSizePolicy, QSplitter, QStackedWidget, QTableWidget, QTableWidgetItem,
    QTextEdit, QVBoxLayout, QWidget,
)

# ============================================================================
# 常數與路徑
# ============================================================================
APP_NAME = "Windows 工具箱"


def find_app_dir() -> Path:
    """取得程式本身所在的資料夾"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    if "__compiled__" in globals():
        return Path(sys.argv[0]).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = find_app_dir()
IS_PACKED = bool(getattr(sys, "frozen", False) or "__compiled__" in globals())
PUBLIC_DESKTOP = Path(os.environ.get("PUBLIC", r"C:\Users\Public")) / "Desktop"
EXPLORER = r"C:\Windows\explorer.exe"
SHELL_DEVICES = "shell:::{A8A91A66-3A7D-4424-8D24-04E180695C7A}"
NO_WINDOW = 0x08000000     # CREATE_NO_WINDOW，避免執行外部命令時跳出黑色視窗
NEW_CONSOLE = 0x00000010   # CREATE_NEW_CONSOLE，開啟 cmd / PowerShell 用


def pick_data_dir() -> Path:
    """資料檔放在程式旁邊；若該位置不能寫入（例如 Program Files），改放 %APPDATA%。"""
    try:
        probe = APP_DIR / ".write_test"
        probe.write_text("ok")
        probe.unlink()
        return APP_DIR
    except OSError:
        fallback = Path(os.environ.get("APPDATA", str(Path.home()))) / "WinToolbox"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


DATA_DIR = pick_data_dir()
DEFAULT_PRINTER_DIR = "Printers"   # 程式旁預設的驅動資料夾名稱
DEFAULT_FONT_DIR = "Fonts"         # 程式旁預設的字型資料夾名稱


def resolve_path(text: str) -> Path:
    """使用者輸入或 Windows_Toolbox_Max_Settings.json 內的路徑：相對路徑一律以程式所在的資料夾為基準。"""
    p = Path(os.path.expandvars(text.strip().strip('"')))
    return p if p.is_absolute() else APP_DIR / p


def portable_path(p) -> str:
    """寫進 Windows_Toolbox_Max_Settings.json 的路徑：在程式資料夾底下就存相對路徑，整包複製到其他電腦仍然有效。"""
    try:
        rel = Path(p).resolve().relative_to(APP_DIR)
        return str(rel)
    except ValueError:
        return str(p)

SETTINGS_PATH = DATA_DIR / "Windows_Toolbox_Max_Settings.json"     # 所有設定（含網址清單）都放這一個檔

# ----------------------------------------------------------------------------
# ICON 圖示(base64)
# ----------------------------------------------------------------------------
APP_ICON_B64 = "AAABAAEAAAAAAAEAIAAqWQAAFgAAAIlQTkcNChoKAAAADUlIRFIAAAEAAAABAAgGAAAAXHKoZgAAWPFJREFUeNrtvXmcJEWZN/59Iqu7Z/qaYWZguOUGuRVXhfVCXQ8UEFA88VhBXsRbFOQVbd1dz3W91t0fii+KIAoIIqKCr4Kv9wUul8p9zTB3H3VXZcbz+yMyIiOzsqqy7uru/M5nuqryiIyMzO9zxRMRhBSLB8x00XXFZwp4LwHoeQD2BrALgPGOijV/IttiDoxsLwDYDMKjkHwrC+cn/3ba+O8G3UwpkoMGXYEUCcBMH7k2dzoRXQDg6K4Wbf5EtsUcyPXOt78wbpPgT37yVZPfA1FsUSmGB6kAGHJceH1u/aiHrzPwsm6X3XXyh7/+1HXpzZ957cTGvjZYipaQCoAhxsx1uaPBuJmBnbtddo/Jr7EZhBd94pWTd/SlwVK0jFQADCl88v9fBtZ2u+w+kV9v3OYBz//06ZN39rrNUrSOVAAMIWau2jLJzsTtID6g22X3k/zBdn7QGysd/ZmTd872st1StA4x6AqkiEFm/EtLh/wAQPs5lRWf61VzpWgfqQUwZJi5ZuEQFuJudFk4D478ZrOUkg//zGum/tqThkvRFlILYMjAJM7H0iM/AAgCvb/rDZaiI6QWwBBh5hbO8Gx+O4DpbpU5JOTXX7I75ibWfvVsqna77VK0h9QCGCJ489ljsXTJDwBTa1dnn97NNkvRGVIBMERwPOfZ3SprCMkPBiDhPLeLTZaiQ6QCYIjAxEd0pRzzJ7It5sB+kl998uFdbLIUHSIVAEMEAjoWAMNMfh9dEXIpuoM0CDgkmLmKRzmTzwIYbbeMRUB+AKiupInJmdOp0sXmS9EmUgtgWCDyh2Dpkx/MPFJE/uDuNVyKTpAKgCGBFO2bxouI/OqLl7oBw4JUAAwJCGgrOLboyK/2p4HAIUEqAIYE7QQAFyP5/ZtNLYAhQSoAhgTcIikWLfkBADIVAEOCtBdgCDDzo+3TKI3NccLnsbjJr4oVorrTp09fM9/NdkzROlILYBhQGTl8GZEfAMhD5tBuNV+K9pEKgCGA9JxEJvESIT8AQEhK3YAhQCoAhgAigf+/lMgPBiSngcBhQCoAhgKN8+OXGvl9pF2BQ4BUAAwH6pJhKZLf/ziyO02XohOkAmDAmLk+vzvXmfl3CZMfANa851v53brTiinaRSoABgxZjR8CvMTJDwAYGenO8OcU7SMVAAOGiBkDsBzIDwBSpoHAQSMVAINHyP9fLuRnAKA0EDhopAJg0KAgGLasyM8AmI/qTiOmaBdpKvAA4acA72DAWXbkV3CdYmnNZ96arhg0KKQWwCBRGn3hMiY/AGS8lWMv6LwhU7SLVAAMEAy8aRmT399Ob+qoEVN0hNQFGBAuuiZ7GAn6HzAce/vyIj8AwJMCR3whXTJsIEgtgEHBoc+k5Fct4Xj06bbbMUVHSAXAAHDRtfl/JokT7G3LlPx+HfnE912x8Ob2WjNFJ0hdgD7jou8XnkGe/DmAcb1tOZPf+igx8wu/8IbpX7feqinaRWoB9BEXfX/h2eTJnyAlf9z5K4johvd/e+FZrbVqik6QCoB+gJk+8r382eSJmwGsNptjj12W5NfYyWO6+d2XL5yVqF1TdIzUBegxZq7JHekJfJYYL7K3p+Rvev5NBPrA598weSdS9AypAOgRZq7JHQkHF0rGq8BhSyslf+LzJTOuEkSfSAVBbzAUAuDDPyjuK6ruywXEc5n4yQTsBGCUgc0AHiemX0Dwj2ZOmfzLoOvaDDPX5J/GQl5EoBMlQMs7yadr5zMY1xPEv3zhjInbMOQ469Lc0cT8MgaeS8AeAHaFCnLOAbiHmH8hmW+85KzVDw26rgMVABddWzhWwLsAoJcjWTziXgYucR1c9omTJzcPsu5RzFy7cBDD+TcCn8YApRl+PTmfmXFVhuSHP3/GqvsxRDjza7n1Qsg3EuhMJhxUcz+17SzBuIEEf/Kr/7zq94Oq90AEwHk38cRkofBJZj4XbQQiCaiC6QcgvgR3TNw8M0NyEPcBAB+6KrvzaAYfJ9BbGRgB4l/qlPxdPb8K4GsjDn/0c6+b3oYBYWaGxRNPyr+IwWcS4yQAI220s2SiLzvV7IVfPXv3Qr/voe8CYOaq+TVwnB8x4RldKnIjAd9yM87F/3rSyr6ZVDO3cAZzhX9m5n8DsE5vT8nfx/OBOQbNrNtz4iszx5OLPuEdX8/vXhXeGYA4G8z7xtZdb0vczvRn4fFLvnp2fwVaXwXAzA0L67gqfgGgF4tCSAJuAviSjVsnb/jq2VTt1X1c9P2FZwsp/gvLeTKPwZPf3nmHBz73v944/Sv0CG+7mEdoNHciMZ/JRC8GIHrQzndVR/C8y940vb1X9xFF/wQAM330utz3ATqpDze1mYHvEvhrM6dO3dWtcmdu4HFU8x9h4ANATGQ/JX9/zo+/TwbwNRKVD3z5DWsX0CWcfen8gQTxegD/DGCvPrTzj77+1qmXgyi+gC6jbwLgI9/LvpOIvtSv6/k3xwz8goFLxPzE92beQqW26//9/IlC8lcY2Cu6LyV/H89vfp+PEfjcL79x+ga0iTdfyitWUP40MJ8J4LnwedK3diZ+1/9566ovt1v/VtAXATDzvcKeIHkPA1P9uF6dG50F0eXw+JKZV07e0ULdn8kkPwrgJXH7FxP5GUoiSo6U6b8FAgDVeSMWCfnNPTH4xw545stvWvUHJMQ538wdCclnMvAGqK7ottq5bvslb6esQObQS84afzxp3dtFfwTAtfmrGPyqflwrIW5j0LVCeLegUrpj5vRdcnrHeTfxxGSueIQU8ngCTgXjafUKGTbyVzyg6gGex3Alw/MInmR4AFiGy6j74EntEwIQBDhEEIL9TyDjABkRU9chIn/4fviPDFxL4FtWonjXv79x17zedd5lmyYK7vhREHS8BE4lxlOHyMK6+v+cNX06eoyeC4CPXJN7MQn8pNfX6RALBGQBjHNE8tfDIMnPDJQ9RqUKVFyg6jIqXvgYqvkSs6/OjkYvBfn/nQyQEYSMw8gQIeMMIfnjz59loABgEsCqNs7vm3vFzC+59G2rbkIP0VMB8M4f8djaUv5/GDi4l9fpNwZB/qoLFKqMUgUou4w67xuA3pK/3kECQMYhjGQYIw7BEUNJ/sUWW7mfM1NHfKOD2FUzZHpVMADsVC5ckJK/zrEJXspiFciXJYplgmu9ZO2StFfkJ/8eqh6j6qnKCyKMZIBRR7kNsfeakr+ZkDyAvNwHAXwcPULPLIAPXze3v8OZuwCs6NU1+o1+kL/iMrJFIF9meDq/0XpKw0j+eifpfUTAqKMEgqM7T1PyJ7WQyh5w5GVvm74XPUDPLIAMZ77IKflrj415qSQDuRKwUJSoRvPZFjn5AT9m4TLKLuAIwqgDjDjxBaTkr/kxJkBfQp1eqE7REwvgI9dlTyOma3pR9iDQK/K7krFQABZKDCljHsYSIH+jMkccwliGQX7fY0r+BucTnfaNs6auRZfRdQEwcwOPczV/N4B9ul32INAL8pddYLYgkbdCO8uK/PYPUr0JoxnV7ZiSv875zI+Nu+VD/+vcoMu6G+j+lGDV/AxS8oeP9b9UPGDzAuPxHSn57UZyPUaxzChV2CQppeSPNiDtlR9ZcRG6jK5aABddkz3MEXQ7+8NiFzO6SX5PAjtyjIVS7ZHLmvx1NmUcYCRD4e3LmfzB+S4LccxlZyXPZG2G7lkAzOQI+nJK/mAbS2CuyHh0u0zJ30K5rgeUKgzXCxiRkh8AkCEpvwLmrinurgmAj1yXfyMDx3ervEGhW+QvlIBHdzC2ZwOz1kZK/ub1rXpAucLwGpFn+ZBf41lvunjhDHQJXZEk51+1Y9XKzOhfGditWxUbBLpBfk8C27OMbCn+xQFS8rdTriNUunEoTrj8yK+3b3E9eci33756Fh2iKxbASmfskyn5gUKZ8dg2mZK/SSHtlOtJRsVleDFRwmVGfgDYJSPoX9EFdGwBXHRd/hiH+feM8EKXiwmdkl9Caf25PNcdTguk5O9WuULoEYm0HMmvf0gmPu5bZ3c2oWhHFsDMDAtHTZKxbMlf9oDHt8mU/OgP+UEqc9L1lqXmt38IQHzlVVdxR9zrSADII3PndHFyz76jU/LnyowN2yXKLlLyNymk2+VKqPyBUIB1+ZDfP5aPWbkjdzY6QNsuwIXX59aPevgrJxw/P2zolPzbsozZvNqTkr9xIb0oN+QSECCIlhf5AywwOYdcfvbEE2gDbVsAoxKfXY7kZwY2zaXkjz1vAOQHlEvgxRB4GZAfAKbB3qfQJtqyAC76/sKzHSl+wT0aTNRLdEJ+TwIb5yRKFfU7JX/jQvpBfhuCyJS9TMhvdkmPXvDtc6duQYtomcAzt3CGZ/N/BnBkq+cOGp2Qv+oxNsyyGa6bkr9xIf0mP1kPxHxdHuTXX+4ZF1NHt7oeRssugJzNvx/LkPyP70BK/rjzhoz8ANQzXF7kB4BD8zL7XrSIliyA//39wl4ZyfcAPNnqhQaJTshfcYENsxKuP+lmSv7GhQyc/JHzlgn5/a9U8OAe9p1zdnoYCdGSBTAivS8uJ/JXU/LXP2/IyV8PS5f8AMDjDjufa6U9ErfgzLXZ5zPoZ60UPmh0Qn7XAx7fwah63Yv2jzjAQeuqGHEY928fRb5cr4DlRf6pEWC/dRVUJOG+rQ5cFs3vsQn5o3sZS538AQToBd86Z+rnSIDEcwIy6KNJjx0GdBrtf3xW+jPcdof8Jzy5iCPWV83FXnxQCZvmGN++cwquFI3LjOxYKuQfExKvfkoRu0575jgGcMfGEdx878r69WmR/CCA5fIgPxhwwRcBSCQAElkAF11bOFZA/ibJscOAjvr5ATy+XaLkx1I7Jf/4CPDmf8hhakTGljFf9HDxH1abCy0X8hOAs56ZxeqVHHvcXIlw+W1TKFYi57VBfg0ZEQJLkfxmO/Ezvn1O82XREsUAHMiTkxw3DOg0w2/TPHeN/Aeuc3HucQt1yQ8CVo07OGB0M8C8rMh/2Hq3LvkBYPUKxjnHZrHfmmCa5E7IT/DzBHwsafKr+020CnciAcDAi5McN2h0Sv5tWUau2B2f/9h9Kjj18EL9BrZIfeTehPzGDYhd7mcJkh8ADllfaWp+ZgTjtKMKeMbe5Y7JD6hnWpMyvATJrzaJlyIBEgkAWgSr+3RK/lype+m9rzi8iOfsU6pTAdSQenLCQSWbRW7jxrAQWKLkB4DJUYlGIOven7t/GSc8uZisvpENFFNuNFFoqZEfAJg5EWebCoAPXbuwloGVSQobFDolf8UFNs93h/xvOCaPg9ZWE5Pf/l7JZZF7whcCS5j8zVR/3DM4bH0Frzsq27w+CbpfnXqugL1tMZNffUy86uIdq9AETQXAmOOMNTtmkOiU/BLApjkJyZ2RXwB469Pz2H3Sa0iS2LIsVHN55DdtahwTwPIiv8YeO0mccfS8eWk7yb3IOLSUyQ8wkCmONl2Zq6kAmC+PzzY7ZlDolPwMYNsCdzyeXxBw1jNzWLuyA/ITKT+XGJVcFoXNm1FvCeClQP64O2uW10MAdtsJOOOoHbUz0LSSeOXX2Ym8/UuJ/AAwJybm0ARNBcDnT6cigKYF9RvdIH+hwpgvdD6Tz1v+IYdVY7Ijza8OIOi3s5LLIb9lS40QWArkjyszCfn1SevXOHjdkdtjC0tCfg1HUHhZsiVEfjB2/PhdVEYTJEsFJgxVDkA3yO9JYMtc5+R//VMLWLuyc/KrF1HHIdRjqWRzyG/ZaoRASv4Au63N4KQDtrZNfg2zdPlSIj8ASfg1EiBZLwDjliTH9QPdID+gTH8v9kT/nhts0F+fuU8F+651OyO/JhIRyGaVP7a9ms8jv3UbiFG3sOVGfo2D9xzFfvRo47o2KUNArU0YxWImPwMgcCLOJhIAZZe/CaCU5NheolvkL5bVfH71kCjJZ2cPJx1R7A75/doxrGQX9QMAUC3kkdu2NfZuFy35uTPya7ziWdNYnX2orTL0Zkf4C5MGVav5sZjID6A8IsQVSIBEAuCTp09tBeM7SY7tFbpFfmZga7Z+H3QS8q+ZkHjtMXk4ovGblZj8Ie1PRvuT/50YqBYKyG/dFooJLFryA03fvGbk17uEILzu+dPgJx5oqYzo5hHHigVoLE7yA8AV3zpnagsSIPFw4CroQgA7kh7fTXSL/GBgrsBmkE8UScg/lgHe8ow8Jup1jras+VXF4rS/foHZ/14tFlHYvh3N0oaHnvxNkJT8+sv4eAavP34CCw/en6iMuM0kAMfuWlik5GdgzhOZjyAhEguAT5w28QQB7016fLfQTfJ7EpjLN+lai9lg73vFkUXsMlXHfWiL/PbGsPZnSwho2VApFFHcsQP10oYXC/kb5km1QH6N3davxIuPImy7/4GWya83jjr+jS5S8gOAIH7n1eeMb0BCtDQhyMypk5cB/PFWzukE3SQ/AGzPdbZQ5zF7VfHUvepMudY2+f1d9bS/cgTMJ4FQLZSQ3zGLaNrwYiF/w7LaID+gmuLYp6zDQatz2PbAg83rGtmo942KGFdAX6POjmEhP0AzV7591eVoAS3PCfixU6c+SsCnWz2vVXSb/FUvPvCXlPxrxyVOPqJOPnqH5A8OaKz9mQhE6pbcYhGFWV8ILDLyxw3s6ZT8Gq952V5wsluxPSIEkpAfUN2CccHJoSc/49PfOXfqY2gRba0LMHPq5AUEfjcBXjvnN0O3yQ8AO3KyxmpOSn4CcMpRBYyN1K9zZ+T3D9PaX6n6WO0PaCFAqJbKKMzNg+pkDNbUa4mTHwBWjDl4w0l7Yv7xjdj+wEP169NAaI9E0gyHnPxMwPnfecf0BWgDbS8MMnPq1JdA9EoAhXbLqNMGXSd/2QVykZyopOQHgH/Yp4IDd2mh5yCysxn5FeEJrLU/wtqfENb+6hx1jFssIj+7EBsTWOrkr4eD9pnEM45cg/kNm7DjwUfqFlqvyIxDpltwyMlfJqbXXHnu9GeSt04YnS0OesrE96UQzweQqMuhGXpBfgYwWwiTtxXyT41JnHBo/RSIrpAfjbW/Kiqs/e2CvVIJhfmwEFgO5G8UYDz1hbtiasrB3MYnsOORx2pOavZcRp0hJz9jBwEvvPIdU1ehA3QkAADgX14x/nvizLEE/L2TcnpFflcyCpb2b4X8APCSQ0tY2cD0r4sWyA+gLe0PQK2VTYBbLKM4n63tIhxa8lPPyA8GVq50cOJzdgGBMPf4RiUEEpKfADgOgWKOHAryAw96Asddee70r9AhOhYAADBz2ooH4XrHAdRWhXpFfgCYzweKsVXy777KwzF7uWgZLZJfb7C1v0B97W+fa6cIV0tllBZyDW54OMgfrniDa7VJfo1nHLkae+2+AiQE5p/YjB2PbEhEfi18RzNcW37kxwA0/x9GBB179dunO1K4Gl0RAAAwc/qqHTtWjL8QQEsmSS/JLxnIltSvVskPACccWmqarlqDdsiPsPa3BgWGtT+F57XT2l9fkUgFBovZ3HCTP8m1kpDftqDMn/D1T37eLubQhU2bsePRxxtf2ypzxAmE7VCQH7g+P5I7PmmWXxJ0TQAAwJdPoPLHTpl4DRiJghK9JD8A5EpKCLRD/oN2cXHgLi12crRJfq3dm/n+vp8QnGVpf2NSE+CWqyjNZyNXaK/Oi5X8GgfsPY6D9p0wDb+weRtmH9sQX3b0/ggYEUND/q9t2jr1yhvO3r2rQfeuCgC/1fhjp02ez4T3QE24E4tekx9Q2r8d8gPACw5scexT2+TXdW+u/amO9iddOMNMKlKtVJUlgOEjP8Wc3wvy680vPXatH1ARIBAWtuzA3IZN4eLqXHckU1tgn8nPAH/sO+dOv+3WGWrDH22M7gsAHx8/ZfKLzOKVBNRkz/SD/OUqo1Kt3/Hf6BU9YJ2LfdY1nrQyWm4n5Nf7a7U/gthAHe1PxmlF8Caz+vDKFZSy+bbq3Evy1/3WIvkBNCU/GNhn9xXYf48Vqo1VA2N+81bMbdjUkPwENWmIIzAo8pcJ/PrvnLtqBj1CzwQAAHz8tPHrwOL5BGwN3ViPyQ8o8z+EhOQnAMcf1HQildAJnZCfoseFtH9AZrJ3Rnx/s6iIr/0Da0DAq1RrhcDAyR+zrR3y10HcO/JPz1gDAqnJVkiJ2IWt2zH3xOam1x0VNcU1vFaX3udZyfSiK89ddWWyu24PPRUAADBz2vjvXHKPJeC+fpEfDOTttN8WyL/zlMT+O3cvwTER+Rtof4S0v2oY8uMaIe0fFGSi2LoF3KqLUr5gDhkK8nP/yA8AB+69EjuvGfHbJ3AHsltnMftEOKYWvVQmQ/0m/0MkcdxV75j6f8nuun30XAAAwL+esvqBMuSxYApNLdYr8herauQfgJbIDwDH7dt8wYqkSEp+c6zfv99Q+/tCwUQ3RK32J1/7+9YuCAS34qJcKA4H+bUp3qDgZuSPO60e+fUJxx457Wt/22UCcttmMb9pW91yhbCmDmtwrS69z3+kqjj2yndO/w19QF8EAAB88tTp7YX8+IuYcHMXGyv2/HzZZ3+L5B8bAZ66ZwXdQCvk119NsE8XEKf9Q8HCyEV8gaENAVWMn2JMgFtxUSqUGtcpprG6Tf5mBXeb/HrT0w+dwIpRB3oCFiKh2oaB7LZZzG/eXvdi9viA3pGfbh4pFI6/8j2T8X5JD9A3AQAA//5GyjvzEycz8NO4VumWmVWsUMvkBwGH715tOOAnKVolvz7JdPwl0f6WACA9ijBG+weXU2+6V6miXCjH1ymmXj0jf5Jzukh+ABjLCBy+33hI+xMRWAgQAbnts1jYuqPmYgRgNEN1r9Ut8q8Ynzz5Wx/YtU7UtjfoqwAAgJm3UMkR1dMBCqZv6SL5q65K/9VISn4AOHqPzrV/O+TXit5sj9H+FNX+kUKIgzJs7Q+rK1HnFLjVKsr5EpqlDfeK/NqgaXhOl8mvfxx90Dj0VGta+9vCMrttDvNbd4TIDyhPS4jagrtkyd63ouK++htvob7Pu9l3AQAAM6fsNCcFvR6A7Cb5AaBQbY/8k2OM/dZ2FvxrS/Przb79X0/7M4U/o9ofdbS/KoGsfkP14XoeKsUy6qUN95T8MW3VMvmpdfIDwIF7jWFi3PFdAMVqFRMMhEJ+xzwWtu6oueaIQ70gvyTGm77x3p3mMAAMRAAAwL+dMv4HMC7rdnS1WPENqgbXjiPjEbtXa1aKaQUdkd/e10j7G88mgfbXi15EtL8+m0DwXIlKqQKO5OX3mvwNz0lIfoMWyK/rf/h+K43214cEbawEQX42h4Vtc6FzRxxudNl2LdlvXPmO6d9iQBiYAAAAlvJTiGQLdkJ+ZrXQZ6vkB4BDdmk/yapj8vvfotqfotq/ju9fo/1DCr9W+9tTjnlSolqqokk1g+sladuYDcNAfv3zkL3Hwtrfb+NQrhUB+bksstvnzPmZBtOFtUl+KRz+FAaIgQqAfz19+u8ATF9npwGWisdoMDlOXTJmBGPfde0JgO6Q3yrM0v6stT/Van/D5Qa+fz3tb1+ZGfCqHsrFSn/Jzx2SP2Z/EvIDwP57jGHEIjNBhLQ/kRoAwMzIzWaR3TEPIBIHiBTeniXLt3z7f626DwPEQAUAADD4OvVpNiDma2hjvcYu15mvE2hMxv3WSYw66CpaIj810f6o1f6I0/46ZFBH+5O+FgAI7fcqAcKeh3KdBuyN5ueGB/WK/ICa/fdJu42a5mSyPC6/oUiQ+Z+fyyO/Qw2uGs3UXrhdN5YgrsWAMXABAIjfdKtrpVJHiTciIwE4YF0DydEGWiO//ozR/qjV/iaoh1rtr2cVqqf9zQX9KCFbWYUggnQ9VMrhRuwF+RsX0Fvy6w0H7jnqN7XS/sLqMdHaP2gDILeQQ242i4wIl9VJDItAA19zc+ACYCQ7fheArkRXKzGL/TUjPwDsvaaLqb8NrlezOeLPBty1fH4E2p+ITLJQSPv7vmw9398IEGvSEa39jWXgnyO9QAj0ivxJnkm9Dd0gPwDstfNo0GZ2hSjQ/Or+A4rks3mU/BGWXei94llv4q8YMAYuAGbeQiUwzOD1dsnPANyIBZDkRRPE2GNVdwRA2+TXWpx1V1S89ld/a7W/Hh8Qp/3JNrat2S2YAcH2dvLLI0gpUa02jol0RH7blUlYZrNyWyE/A9hjXQYOqe5A3Y629jetrQWt75aVcgVUsvludF3PJ1m+u9cYuADwUQE6i666XjTzLfolZh+A3VbJmmmg20Hb5IdvitvaHwm1P5T21358It9f+7chvzcoVgfnpCdRqcQLxo7J799Z0jLrlkuxRTUlPwCMZAjr1zhWm4uQ9geJmmtpa8ErF1HNF+IvkdyS7frY/nYwLAJgqhPyA4D9rrZiYnZD+3dCfnMrjbQ/x2t/Q9gY7S9s7W9rXLbOQXCe1v4kYJjKUqISsQS6Q36rPug/+TV2W5MJ7rtG+8MkB2ntbz+FaqmIarEQLrc1N3YaQ4CBC4CZy7dPMzBas6NFH8v1IglASfxLqOG/naBT8lsKvUb72xHpkPYX1ixAMdqfiM3xIdFh+f4h7W93yXG4suwxqlXPBCXr3VxL5EcQZOuI/BG0Qn4AWLfKgU4LNtrfrizbD0gfRhBCiQO3UDJCoI0Y1uhJX986hQFj4ALAXZFZX7OxjQCLJ7ll8gPAusnOBECjwpOQ39xDjPZXOyPaP3Qu1Wh/XaDt25rEoQbaXwcSNVvtqcikZHhVCa7Tddcq+fWmTskfiaGGkYCQO6/WIwP9g5hVDoBxA7TmDwSzbk4GgwlwS2VUC8Wm14rbvjI/sgsGjIELAI8o3AhtRlc9z38dWiA/CNh5ogsCIL7ohhWojQGGXzJb+1sHBaZzHe1vZgQy2wPtb4KNNdqflEaOaH/9VyAQAtHKt0N+Vf3GbO81+QFg3bQTaH9bIvmCMqr51dBqZQEYC4kBr1yGWyy2HMMiR6zHgDFwAQBJQSN00LXixU7/25j8BGCn8Qapg22iFfLrDbb2D17EGn0f/mVpf3t1YaKw9idoYSBqtD98s7ee9icEwS8JVq4W17mP6D02tIzqJwL1g/wMYNWEo+ZT0fcjotrfv38/lhKSwaTdLXVstVqFWyrVXKvR+ywlUgsAjPX+Z0ddK3F6vBH5AWB8lCGouwKgHfIHK9DU1/4hDWWNDAxVnziYIcjS/oEw4Ejkn4J2j9H+xvg1z0Z1EXoeN1rXIwH5rThHB+SvQQvkB9QsP2MjQVefcY8M2ykIxvranyjaJjDneZUq3FLZbGvadR21fgeAgQsAgljTKfmZGVJGy617QfMxtaK75n875AdUl5Qd1FM3FZj6Yb2v/lLkJQ2KtPu162t/NTkm6mp/Y1DoY0SgAZkZroxvuyTkB4AxBwMlv8bkCidIi9b/ybrXiPZnXzDbLgHrpCowvGoFbrmS6H0m8FoMGAMXAIBc2Sn5OSJAkpAfACZHu6f92yU/AKwYVRvitH/Ifwcaa38r2GdiCjHa33YX4rS/gJ+bEDqGAsFAvu/rhRs+KfmB2mW3BkF+AJha6QdFLO1vDwoy2l8/GuNpWm2trS0/aOhVq/AqlbgqhOsqeQUGjEznRXQGJhqr25ebgPxA2PxPSn4AWNklAdAJ+QFgYjQaxSdfNEdjAOovqY5+6JcuuDeyTrWi2yRAzL4w8Dv6KUpYq+eBgrKiA4yMYICKCZCE6hazhVSz+4dyvxo+syTkt/x3oHXyA8CKscDnty0fU7RuTysnQMVOAjeG/Ia2Z3SWVRcAwRkdqfs+E9HABcDgLQAON0Kr5Pd/AGiN/ADgNFQrbaAN8mv3c/0qi5iCrEE61jn2bEBslxfW/ibMFtX+oe7FWu0fmPhWNVkXpF0BClwHECRHnkXzJsHaCQlHNHhmSclvoR3yg9XCH1r7C4vgRvuz5Y2x/6qxaVbTaqb1fEHCAKTrwqtWayphgoCpAABAckx/bYv8sLvO4soPfYSQ6ebdt0l+jeOPyARbfRPfPiqJ7x8EC2t9/4DeFoFjfH8dOzDaXwQviX75jfDwj5GAisFEHlY9cj/zSaWG+xueH7OjXfIz/Nl+tVtjtaW5P8vfD9KEEf7v5wTAbCLjNkjXhVepRqsF9WR4DAPGwAUASxoD2id/3QOBhuQHYLRQx+iQ/ADw5D2dIHDHQcDJ1v52tNp++ULmfoz2h6W1dXvZ2t/SX2Zcgj6OLN8/qv3JemjS/9+wi9DfeOA6t2PyW1WsRULyA2rRD01Y8qOdpPOCETQ1QtqfQGYcdkgSwJKRyvJiQHoepOvW1EcyUgsA6JD8dY5tRv5m+xKjC+QHlCZ6/uGZkPavif/rt1EE2Wn6uMBfj2h/o9ritX8w9BhG4wWEt4gW0f5mpCwFAoSlRZg6bfDMJ5VqAoDRRukX+e1ybY9KhU1soWClCfuNG/SSBP5SMJGLbwdwMJ7D84XAsGHgAoAFq47TTsgffWMSkl92yQCIuXTdDY3IcfxhGUyM1Gp/srV/6BwO9UtHtX/wwsZrf3t6EfPi6+J93z9O+wt9lF+QLV9Ya8qY+1uZkThun5gRsG2QPxZtkN+TFtHNRSIBSnNPga3E/n+TNwBL8wMApN+5EMQIWEpIz7Pr0/dpwKMYuAAgFuVONX/c9FJJNL/HDV+n1u+lyYZmZq8jgLe+cNTfHGh/trV/ZB/qaX+yV7Ss5/sjrP19v1UYK0O3P8JvdyicEAggoS0BIMjLsJ7Hq4/O18ZdBkh+wF5Dwg4AWtF+kwik75mteAnX9g7ohCKrvkoQqAqwJyE96XdfcyoA7EZo1+ynyBuSyOwnoNq9iYA6Jr/+un4aeO2zMpqvgfY3WYE+kRv4/sZ0r6P9Kar9Y8IKtqmvtb/whUTwAKxRh5YZbboRrOdx0qF57DJVP1trEOQHANejcFZinPa3tLixAKy8AcDvirYEJJNvISCIMWhBwJ4LlhIETicEIVaN0LbPzwhptKTkB4BCpQsWAHeP/BqH7UE463jHL54ip1HoV432B8Cwtb9/BW2+67iVvzlIOPTtiTra3+4Oi2p/e9WiwG3xXSwGTnpyHgevrzdd0+DID6h1JGyNb7oCYQlAO85n/xZhq0ELTru+TEZWWu4DIKWE9LjLU9G2joELAAhR7IT8GnYeTRyo5guQ71AAxFaxQ/JrPGkd4byXO9h5CoEKN5OExGv/IEIP62W1NTasFxGWwLDqEaP9g4BgrfY3mYF2o/jWytqVHs4+dgEH79ob8jcMBgJNyc8MFCpsCbRgwLMO6CkBLCBM5INCLpHp/dS+kxGqdqBWdRPqyUZ0fgGYu7MSbQcYfCagxLboU26F/HqbA6CeRR9HfgDIV9sXALqKgqzrdon8eufqccK7Xky4/RHG9bcDzEFeuslc878HPBeBYNCSwLgT1mYRnC8s7c/wU4H9e9QJiXZx6iMQQEbI+B+OAF54QBFH71GpnfqvW5pfBxzrPqDm5AfUQrLRNtTNJyjYzhRYChJayFGtgLXLMILAvx5pEaPzLmgrBoyBCwAStMUmfDvkV+UgVgLUIz8AFMoCnqSW8wFCVaTIZ/3LtUR+UywBT92HcMTewM13An94kKFSe7Xyp9CxduHGrNfs1WQla1ukXXUgUOfA67qwVYY52Xr3tdF82G4V/NOBZawY6U5XX6P2qZuAmJD8rhe4APBTeYVl8zOE/zti6TCF2oO0bxV6CHZ1fNJbN8YgMIlNGDAGLgDYczfr5VbaJT+gtVh4ayPy6xdorkhYO5FcAESraD/UBpdri/w2RgTwsqMYzz4I+O6fgMf9BWxJaH1dX/sDlvb3tZrW9Kij/WG94GwJAyDcDaiFzC6rPJx8WAFrxmX7998C+QGVd1D7gJKRHwDmChIqjhIY+3q3qPEpgz5+lwGKLLcWJFBp4RhxsIiCa/uBEyllKgDI4S2q77h98gO1WX3NyK8xWyCsnUhW17gqCgeh+V17QX4bq8aBs54j8fBW4Oo/ZtRqyIRY7R8SBhZZtQIP+/5BOrA2feO0v5pvMDCXxzISJx1exH5r3fr17wH5AcCLCoAWyA8A8wWLtHZXnp4hOBr0M+3BZhJXLRQCt8wO20Z6FIRZ7kW1neNuxIAx8CCgHKts7pT8DMAJ5cVHvwD1Nm3JJQvE1jM37bXiek1+29Xed2fgAye4OPEpnq+1rcg/KX1lJwSxnu3XIrYd+TczEtltbIKBgRls+/7P2reMdz43i/3W9Z/8AGDn1LRKfgDYuiBrMgBt4WZLVbIkgNQZfhTESmAdGZbGZIRtkHKgooejQjyBAWPgAuAzJ++chb8ugI1WyA8GHJ/HrZAfADZnmwuARguOAib42/CC3SJ/tPhj9mZccIKHo/aS1vumHqs9XwDpEX1xbcnWpNciTHiT229F/g/ZpYr3PC+LZ+1fNiMq+05+WSuo6qHe89uW5aAL1RoBaHM4qv0JBCmt3AAKCB68qEGXiz4HpGMNpK2t6hXvWruAAWPgLgAAgJEFYW3wM7Svdpu9y9/hiNbJDwCbso1lYCPy6+tnHKBmIZ0ek9/GWIZx6lNcHH8w4Tt/HMHWLKzJP1AzEYiJevs/GGx6Aowva/n++vo7jTNecXgBu0bWUug3+QFAj7Jtl/wAsGWezfXNjL/G1IlqfxhB4NkulMlD0WFQBETX3X+IBF0ZYKI8hgDDIQCIVkRkKOwfzcgPqKG9BCtZxS6+7nWBLQsCnlQCpOYaCcgPqHOrkXKbXtvf2Sn57SDkTuOMc55bwQNbBa760wiqRutr5xUh35/9feEAdq3vnyGJEw8v4eD1bk19BkF+wBe4HZC/6gHbcxJmejRdGeua4RiAnxfABM/PpWAgNAxYTStuu6JkuRRKEjNYTyU2FNwbuAswcymvAHgCaJ/8Gk5MkzZ6AQmAKwkb5mvdgKTkB5TZbGIBAyK/jf13lvjgi8t4wcHVYE6/iO9vlBaxeQssy9UPBhKO27eM9x6fwyFDRH7XA6TXPvkZwMYdEp4MiFyTz29V1U6olNZ7GbSjIraZw8F/QaR2DXTCgv/A/P6Gieddmk4JhtLKwhFA5+RnABlBZoUgoDn5NR6bdbD3ToFZ2wr5NUYyQNkyAwZFfo2MAJ61v4en7i1x0z2juGujU6P9hZ4/zHRhBULisF0reOFBVUyM1a4FUPfSfSA/AJRLnZEfDGyYlSE3KFovOzYQTL5CcC0y2zG9oJzAjNBDrc2oSttCYKZV8wtHAfg9BoiBCwAPfFxoQ5vkB4CMw8YWT0p+AHhoewb/uJ+KQ7ZDfsC3AnwNMWjy27GQ8VHGKUeX8eJDgb9vzuA3D41gruAHrnRgitV9r5mQOHbfCg7Z2Q3PlzhE5PfcxoO4kj6/x7ZJv6fESv7RZLfqGOoqJWV92LMxse5t0cexald9Fkk25eohxVo4CHjPwXIXAGA+JdTaaI/8AJAhHc6pgzov10PbM3C9+DhAs+vbmzMZKzjVwvVDh3SR/DbGR4Gn7OXiqXu58CRQdgl6oZ8RBxgbYThx9Rsi8gNAvsH4uaTkr3qMx7az0dCarnbb2YKBfPIKBF2Pocxfa3ln2+dn5tB8gsF7rtwFlvQKAJ/FADHQGMAHr1o4GIRnq0aB/RFCEvLraLyo9wY1eLkqHvDwjvrdgUnIr9PDM/WKGSD5o5sdAYyPMVatVP/HRxcH+Ytl5fvHoRXL7dFtDI/VfP72SEBbEFD4FDVTkiC4bI38iwQC2XqHg+TfoGy2vvtu1zNP++yOIzFADFQAsMSFAEQ3yK8/MnESoMnLRQDu3TwSX8d6FUOY/Br+6lItXR/oH/nrHTPs5K+6QKWO9m/Vbbt/kzSjJm1NrtN/zQpAdtceghWo2Z/vQLv82pUwozUlfC3vdzNqAwEAszStQSDhjYjzMUAMTAB84LsL/wjQGd0kPwCMROebS0B+ALhrU6ZmirBWyQ+oB53JWIROyd8x+T0PKBTqvCMtkl8y474tHF7mK1LlkGCwXIFKTOYhI7Rmsgr4m8VDfY1PgVVgSxx/WPFrTv337HMwIAxEAFxwxdxOYPqmdte7RX4AGHHCb2YS8gNAriLwiOUGtEN+s4lUr0CzOQqAlPxNyS+BXJfIDwAPb2UUy9bAn9AUYKgVDOY+GJWqTosM1gzUJDcGv84N1vw3PQT+FU0ylj/2giGkIy991X/Mr8EA0HcBMHMpr/Ac52ow9ge6S35A+bdmCGeDesQR486NIw2vH9rcrH4IhEDdOqTkbwjXA3L5eKK321vz143SmnU5XAdb+2vNrzMDPVaLoOgDGJEFafU2QbDNPyb/OHvdBF/7S/86AO9XgbzmVe/llegz+ioAzrts00R+Ze56MF4AdJ/8ettIpnXyA8Cdm0ZRqnLn5LczFOsEJlPyN0a50n3yl6rAvU/IQCPbffwU4qdvDejfjIqr9wTHk3VRo+B15Xztr74GAQOzIrM/oQOD9WQhx5f3mv/h82a2TKKP6JsA+NC1C2sxOnEzGC/y26wG3SA/GBhtML6nETEqLnDXxtHY89ohv/4pnGCwEpCSv9F+ZiBfAIql+vvrnmv+xO+7Z4Nncghitb8lEMwEoH7UvuJKo/3Do5BVSRJ6lWAyF5SBn28qxhQMCQ4WgTFzBTx/1aqxW0/4Sm5X9Al9EQAXXDV/gFuh3xLjuKApwugW+YEGWrfuj2DTnx4fjS+7hfrF/SS/i9Bp0uLLmfzlMjCfixlY5aMT8jOAvzwijb8fzvCz5wJEoP1JaX9mQtWzxv5TUKgJA4BD2h/wyW1P0ugnXBk3gtV1JfnzByvhccxoRf72ZZ/PPhl9QM8FwAe/M/9MT4rfgHFgvWfUTfJrjERW/kxKjE0LDh7YQuGyW6hf3cOD+BFCbmK0DsuQ/K4HZHOqn78uiTsgPwA8uEWq4b9xVbOEgj35t/brK56qv7S9Q9+klyDTvx8QOxr197W/teJzaBZl7Qr4h0rIfRzwr0/8j+xz0WP0VAB88DvZUxni52DsbD+MmgfUZfIDKg6g0SoxfvfoyvD1ukR+85UCQRCqwzIjvyeVuZ/Px8zuYzdfh+QHgD8/4IW1vtHMfl+91XPH2l8nJRxKVXUTSkjY7NbFWKpdIBAiJgHIqmdMENGsTQjVC6GKkzsB8qYTPz//WvQQPRMAH/hO7t0MXA3GynrPqFfkZyhT2xHUOjEA3L8tg8d2BL5ckvrV+VlL/sjFBZkJZutiqZGfGSiVVZDPdevy1xxbd5/5U2efjw3bJR7ZXqv9Q4uCBjo51DftSaAqOZiBOBheCb08mD6JGWZ9RL0SEJkJVLV00ZF/qbsB/biAjhdIBCIEY8S44qTPzc+gR2gWjG0Zr7qKnX1k7vMA3tntJJ9Wz6+6atbXenfa6MU+cJ2L1z61kKh+dX42Jn+T+6up4xIhf6WqfH29aEivyQ8GrvpdFY/u0KY+gug/ACECQoeXBlM0XCgRylUZ+Gz+uIBg/kA/hkC2+Aim/w4PAiC/SuocFUvQPRBBxFCdQaF7IdDXFham3n7rDHV1hdGuWgAzl/KKfb3ctzEE5Af7k4TU0a6NXmyCsgIe2d68fnV+puSPkF/36RdL/SX/I9ui2j/Q9mTZ/SGKctCFV/H8gTvWMuBmmS+/Ihzx/RWdreCfPy1T0C1oa3+9rJhF9Qj51W4+a2pq4ZoTL944ji6iawLgQ9curM2tyP2UCacPA/kBAASMZGpf02bk1/jpfROhCSDiL9YD8tsEWeTklwwUisrXN35+n8gvmXHrXz1DWNvPN0t8m/+WJSDU73wFYMl+NJ8t0gfug3YLomMH2K6RP0Zc+preXmsQgBo74B/Pde7F/ziZcxO3nPLZ7C7oEroiAC64Ym4/r0K/IcKzhoX8els0JyAp+QHgiQUHf3qI+k5+EzjieDIsBvIzq2SebLRbr0/kB4A/PSSxZcGamNP/L6CX/Qricua+LO1fcmEW+TSEtQRBRENbprul/U2D6F9a+3OQJ2CZeoSmfHh6VcjfnvSFhYPRBXQsAM67cv4ZXsb5LQMHDRv5Ad3/bgV34tCgi+rWh6awUIy7WO/IH9rEfvdTXChjSMlfqQLZggr0Nbu/6L02aJqWyJ8vAb+7TwaTomouGmugNh+AfO3PUOSXnnbhA9LbCUKavfbYgRodzirxhyPaH4CaIcjqamIk5sN+0uPfvOw/Fp6NDtGRAPjgdxdeQSR+DsYuw0h+jdFMe+QHVB/wz/8+OhDy2/ukVP9Dq8vU3krDDb0mv/SCLD7ucNGOmqZrgfwA8LO7q6i4wQLdgPCn/Q4WQAkpX78OOnmnUIEhrU7f1V2EMnIy+xN82NOB6SGA7McBdWhQa38jDIz5Eel1ah4jWkPMP3355+ZejQ7QtgA478rsu5jpewDGh5n8jAYTdTQhv953z5YVeHBruMx6lek6+RGQg1n50aE58SN1rbehl+RnAKWiGrXnevEH9JP8j2yTuHeTNIS1pzZnBFl3pBZB8Af9mFgdiq4/84+l/YNAYZA9qNvFJHX5NxIE/n3aG+1vAv2K/pb2l7ZgTxAg9jEG0JUv//eFDzY/NB5tCYDzvpv7FBG+iC5P5tGT8/0vI9HVOxKSH1AvxU33TqDi8sDIH93mucoi0L5l3cqjt+SvVFUiT6Ve51SfyV92gZvucBEY68IK8AUk1xzVfDPrAhChWIE/YtDSyhTJ7feZz8qrD3cJMpv+fVv764tx4I9YxVvBHyQif/CUiD994ucWPpX8lAAtC4APfjf7cWI+367lsJMfUDP1ZKypu5OSX//YUXRw0z2RcQIDIL9dtOepCTKlbW73ifyupzS+6dPvwf21Sn4A+OmdFSwU2df+uj/fvi2rC9AeFkwAC6BY8a2YwB8IjuMg0q9+qz9k1YNAgAiWEtNBRAb7439hHa8VSrivugXyW+fw+S9vI2GoJQHwwe/m3sSMi+xaLgby668jDvmpmvXRKMh255aV+OtGii27XiV6RX7bV3R9QRC7cnGDG2yH/FKqbr1iESbrraf3F9+sMT+Aux/38NcNOhYfLO0NS+EGg3y0lR5M5ElMyJf9YoOoXjg455O+ZhyAbxrIGu0fMhkQZA6SySOAFg5oj/wWPnriv8+f0coJlPTAD16Z351J3gVgp8VIfg1FlvhmbkR+/XPUAd7wlHmsX1WbrJGkfnpHr8ghHH80ZJMbbJX8LNW6B3pFnkHdX/wPYEuW8e1fVeBKACbYF877t2f5BbRyJ7O4Y65IKPp5/9aaXzCZPsYa8Altz/tmtx8HU4WbcEAoLpD8fW4VBMy7rnv4j89f+3iS4xNbABLeJ7DIyQ/UJ0cS8gOqV+C6OydQrvLQkR8ApD95ZtWNmOZtkl9KoFQBcsXhJX+pClz/x4o/1j+YsCNO+9vdgWq+PmWsex6hUOFa7e9r82jarw7q6cieHs2n+/VN1p+pa6D92f7DzdusFTCwynGcjyc9PpEFcN5l2V1oFI+AsaLeM1oM5NcbPQYqbrA3Kflt7LuqjFcdUw7POzBocsTsJwomJKm7irF9o/5L73q+EJG1Fxom8lcl8L3fV/DYdumTuoH29xvE7vPX++fzQMXT0kHn9lNwvTjtz4A9nbjR/r6Q0EaDfUCvNH8EZeE4T/rBeyY3NzswkQUgRvlNS4X8DL9b0FoP0iAh+QHg4YUVuP4vTmg9vbrXta5dd3cPyM9QVoDrquW0SkWVnFOuqOi9/b9cVvvzBSBfVMcMO/klAz+6rYrHtvkj6KzlvaPaHwSQIPXfXsQDah6Csh6VqOWE0f4UGq7Jeoivf0NmPID+rrsM2R6JSn5Wp9WI+nz0BGPSk69PcmAyF4BxfL3KLjbya2RE0DcMoCXyax/y3tlJ3HR3ZvDkaKH9pAy0u/lfVULCk/XbbqD3F3MMA/j5XVX8/QkvyPCDFeUPZdzBWDa2AidS1mC+DDMZiDrE6h3wc37Zd+T1FF7BWgD+b/+Fkawz+jjoY4z0JsRaA90G8/OSHJZIADDRsUuJ/AAACncLRnbVBVF47/9smcBvHqChJ3/dwxO0XYNqDIz8v/lbFbc95FlUDUf5Q9pfa37/P7Rpz4yFojXTDynCK95SSPubfAG7PWq0f2RGIQRWWBCkgR8z6DEI/5jksKYCYOYGHmfG6tgHtFjJ7x8rBMGJTB7YCvk1fvXoNG5/JGZfSv7O7q/OPdz2YBW/vte1BvBRhHw+aTmi/X0ooQAUq4Sqp58rhQb4KO2v3QB/G1sjACNLC6mxAnHa3wpKcjDWoGHjdAdrXvolHmt2UFMBUMgVVid9eIuJ/PqLI4JGaIf8uryfPTiNX9wrQhtT8ndwf3Xu4ff3ufjZnSrTT20LZ/iFNT/C2t8aBOB5jFwpmOlHJwORjvATmem9wGyRO3IT2vVgS/z4aQGSrIbwzQRpTI3EPfBtg0r5nZod01QAVB03NEHzUiK/aQRBDRuCmjwsLez/sGEKN9/tNE6QQUr+tgJ+AG7+SwW/uKdi+fDh6bxM1N7/b7S/VQ4JRe65IgK/nDU/1ZG6315r/9AIQCCk/dmqLkcqHowaVL84rkI9BK8oF5odk6wb8MpsHsD4UiS/eYAMeDE5rUnIH91w4Oo8TjzSjZ2aPCV/k/uLOcaVwI1/KuNvGz1jTquBPAhF9cPdf5aAMIk/ai6AuSJQ9ozet6bu1hZFqO9ObSfbs/e7CqG7+sJpvEE8AaaM8Lj/viD3w/evmmp2UNJEoL8vZfIDqJmlV21rnfwAcN/cBK7+80jNAJmU/E3uL+aYYpVx9a+L+NsG1zLvgxl7jX62NL7R/rDNe0X0XAUoewiZ4GzX3fj1QdmosQCC69hGh84xDsKG6ni1pBijcet1HX9PclCyXgCmm5Yy+U1j+BoCaJ/8+uvj+XFc+psxbJrXbVi/rJT88RXbnpX41q1FPLJN6rkzfZDhqPH9/emVSVDg+9sWOIBylZEv22a4NQEoKe1vL9wBsAram5C+9vnZWl+QTI6fXuaLCSYNk6HlRiAQ+gLGj5MclkwASO/6JA9uMZNfn0/Cnym2AZqRXyPHK3DZ71bgjw81DiCm5K895q5Hq7j0ZwXsyKq1/II8fhHS/gBqtb8p0h8QTARXEhZKFpmty3IgD4I4gjVzcPTpkV7o02j/YHIP1XtAobJtG6FfIOAHCY9Lhvd/O/sLAM+peVZLiPw26g1xTUp+G+VCBfuvLeOkoxkrRoKCU/LX/qhUGT+5vYh7HvNMsC08dZfqtqk3pZdmrBEYUCv7zhUZUmofQj2tYFFQpdVtuutJQIxQAEx6r/LvfTOBghwQ40VYg4FCfYX9AtGtP3zf9PFJDk08GIiAj9V7cEuN/KoN0TxBKAH5AWDF+CgenB3F138l8PhsoB1S8od/PLi5iq/9NIe7H3UDMkXIb4/v19F6273W/rfW/pKB+aKV5RiMzglpaHuKcCNQwJY1gWB4L0Mt5kHkj+IlIxTUwkFstU+DJY96BGavu4OBNN737ey1AE6xH9xSJD/H7G+X/GQdUC5V4FZcPGVviRcc4mEsU3v8ciR/rsi45c4i7nykCntJrrBmF6EBPHEDfsjvzNfan5kwV1DpvsGKPkH3nJ7Hl42W1xYBYGv/8JpCHLYI7PYgfR376TPA9sIhvQURXXvD+6ZPS3p8JumBqnTn3WDvn8CYrPeMlxL5gTrkboP8ADC2Qs0o9JfHPDywReD4QyQO290LaZl6FV6K5JcS+MPfS/jlPSU1lNdaXYcsTRx8apYF2l//CC/sRYBU3X2u1DZ7EMTXBgNZJAeCwUF2Yjf7NxysIhzM8adrqiwILQSs4ADpKYD6Q34ABYe897dyQsv1et8VC+cD9KnlQH77a0ioJ2g8anBAtVxF1V+ofo/VjJMOz2H15GjdCi9F8s/lq7jqlwVsnZeWFm+u/eN9/uA8IoJkwnwRcPWIPGs9P62k1UOylvmKaH8yJLekBilBoPP+9ZNm5jraX1rf+wCm83943vRnWjml5TkBp3ef+hwDd8Q+4CVKfvO9C+QnAKNjI8iMOCAQNs4L3LF5JR567BHMZ7OJ2q/u/S0C8kvPRbmSwz2PFLBl1p5COKz9w+SH8d2NDcD2ecE/TxLm8mzm9TOmuX+StIltcvspJOitXkCl/RF05ek04WC/DE6wkw/0BIB9Ij8D9zwxNfX5Vs9rWQDMHE8uJL8DUc4sYfJrSGm8w7poRn6NsbERZEYdk9V26IF74/FNG3DH3+7B7MJ83farW78hJ7/nVVEqZ1Gu5sCsiK+z+LRwNf3xRpEGWlZEo/4CAb/8Zb5cCcwVGB4iVoJFRNvED03JSdZQYHv6IN+0Dwb4MIw8Ijs+YAcRGz6JXoAB+Y4/n03VVk9sa1rwz58x/UuALze3uAzIr/PEpeRgYocIkpJfY3Qsg0xGmH7upx1xMEZHHdx1799x+913Y/O2rfCkt2jJL8FwvZJP/DwACaFTeO228bU8W9qfbQ5SMBDHTgaytX+5qjR/MPSWQ9l9Kg5or8yjA4Ew4iDI9/EFA/tXsBJ5TFcgAA5p/+gT6Gviz7dufP9Ot7RzYtsLg0gSHwAwu5zIb+6da0nRKvn1xrGxEThCPQZBhKccdhDWr1uDYqWEhzc8htvuvgsPb3gMC/mcGZFWr7GHg/wMT1ZRruZRKs3DdUsAJBzSROJgIk5ojWtceaP99Qp+oYg/EJrXT6viYgXIltjMt2/3EOj1FQPqh10Je5HP0CpAgOrqYyXIjPY3+0KViDRk3zQ/ACxUReaCdk9uWwB88XWTm80U4RaWOvk1PGa12i23T369T1grGAsiHPXk/bF+7WpNAWyfm8X9jzyEu+7/GzZsegLZXE65I0NDfkX6SiWPQnkelUoe0quamLoJ0IFAQkAIochGBCGCgJtZtovIssAt7W8G5BAAAWKBbImQL7O/xLaujaX9ha/pKVjiWwmd+LX4lKlvjS4M9RLY9x4IBfMCRCPFvR/zDyJ86Kb3TjzR7vmtdQNGsPr+yf+eOyB/BsDPsNrfaqWlSf7gRVBCwMnEd/MkIX8cBBEOP2g/3HP/w9gxn1MDlUBgydgxP4vZhTlkMgIrV4xjcuUEVq5YibGxFcHEl03av1HbBPfeaB/D8zxIduGxC/aqkFB1tKfcDlJpA7M+sJiDfjnNHwYgIPQZJrqvD2JtOBDBk4xsmRWpdaBQXz/Cv2BwHyPcfRfOB7AfitL+Vvch65wAv8DQoAG2AheWP9D7Mf9/XrHn9MWdFNBxDd91Rf4YwfL3DASr7y0D8kfv0xEEx7KnWiH/059UxvMPLNUcLiXjbw8+hrn5LCCECVYJodiih8QKf9vY6BjGRscwmhnF6MgonEwGGSdTO7ApIfmZGZI9MEtI6UGyB8/zAD+IZ7rg9BAqnxj2EFxhgmqBZmUw/nQfcMtdXtAmZlivPasvIl1+Khuw7AGFcjA9t4rmwwTtYAROOADoN1qoC8+umwkUhtJ7bXJHuoH8QGDNM2b7nJ5BSonjfvSBVb/vpJCOLAAA+NLrJ/787m9lvwrCObqNrY8Qlir5ATWXADOp6bfjTk6g+aMQgnDIfnvhvocfx+xCDkJopwAgR5jhy4LUFSvVKlzXRZ7y/oKXSuuOOA4ckYHjEIgcn2xWWfrdl8HMN2CpVrfxDwil2VgTY5ilsQ1HNKlg9jFYXdPXoLalQlYFKKL9VbwARvuDCdkyw/XIOieIJ5hkHe3GG+s8WODT7m5kn/yBzlbf7N77IGvQvkkOB/7Md5/46Dn5wYz/r1PyA10QAACwYqz6oVJl5BVg7Kbbo6bCNV+WDvk1JDM8V002mhERbYH23gkhCAfuswfuf3QTFrJ5s01Pb0VCGKKRCOLi2nwW/svrSReeJJDwQiQWtra2TG4iYQSLJpY25f2NQf94aOBEIFT0tYXZH5Qh/QR+syyXNZAHvu9vk7ziEvJVBKa8LUR8Amoqmxl7db89Myz+BzEF4yJY9beElnoVyBeEVqDP8vWVXNLmgH4Bey4AtqDKH+5GQW0HAW18+vQ18wz6ELB8yW+2sZp2u+JZSSjo7H0QQuCAvXfF6ulJOI4iJoEgHAeOIDUU3iEIchRxhVDTnAmC41sNRMI/V5XnCL8cX4A4goxg0eTX7oYQBOGXGzXJdTBOT5ipjqXgWKH9c+UaaO1PfladPamHYaffYEQqj3+hpKbuhiYkKJiDz+T3B+cZ7a8Jbo8fsKyAcBAwCAoq4WC5HXYQkMJCgK2/9niCHuMDN35o9Ww3CuqKAACAL71+4jJm1PRFLjfya0gJlF1Ws842absk74sQAvvttR6rpyZAgiAcAUdo0gmf/D6RHU1EB4Dar8x/+McqU1sf5whFVGhBIQhEDCFgTHdjaehRefCFgh6hJ3wLgi0XAYBgAOwfq01833rx+RyQmHQsAGAmlCqEbFGN5TdNqzMCbfMbZEx8O7gnbXPdP1RaFyYEowBNL4Tfb8jE/nThgWa3nCAErkTw8KPvQI/wqx++b/pb3SqsawIAROxIvBOAyUZaruS3t7seo1jVqakxzZakbX0IIbDPnuuxemoSjiaxEBDCgSAYIityBgJBkd/W7AisA4vQjhYGRnNr6yFYHEcHHMm3PIjYxBSiffBCza5irAD2M/a0S0AmgBgIBIZaf3GhxCi6gbI1KbvW7Ls1DUjhZ6678WBbGhw5znosSlZZVoIJWgbCyvYd2LpubH26D1dI71wQdU3MdE8AAPj8m6fuJtAXQo2zjMlvvku1FmGhyqhaw8OjgeUkICLsvfs6TE+uVCa9ED4RFdG0+R3V7MJodt8KsLaHjjWCQrHENueVy0BGEGjVrwSFbwEIa8YeQdBpuuY4EsEiGpbfT4LgSiBXAgplACwM+wOvgIOAoGoMWNFHNUmHFiQhC8Gsx4GQ9jaZgaqO5B8kdS+f9Zwo+iuyQkjvFT8A8H/84ANr7ui8nABdFQAAUCxMzDDRw6q+VtVj72fpk98+n1nNeFOsMDyv/ZeGiLDnbuswPTEe499bfr8lCML+veWvR/x+reEBbSEEkXm9qg5ZZBZCEVNbBQCMVicGBIvAMKegR8C/ExADVZeRLTHyZT2Bpg6mBwFNPe2WLjfczpZbICwLwVqSi6QlQPxzgvOVZcHCrxOsHgVdekT7m2ipsLR/b/HYyhWVf+l2oV0XAF89mwrMfF5K/vrnSwaKrurLLlfbcxuJCLuv3wlTEysj/r32+4OAnDHnQ1aA9u9hrACl0DWxhW89WGY7q3594d+VMga0kBDK1zdRfW0RaP+efNdEZw0QKh6QragVeqQOugGB+ibLBbC1v8kJCPfP67RfW/trwcsmaGlF7ll7/z6v2e9CtGx7CtHbHwocWeyjH9qfWb7n6nN3yXW73K4LAAD4zzOmvgfQjUBK/kbnS1auQXT68KQgIuy2y2pMjK+o9e8dgajfH/LvfS2tBAUCkpI28TWJ/aAhkUVo7S4ESywL4Z9jWRQQAJhh2QC6rxJlj1GuMqRE0G+vbspo8YD6VvjNihXYYXz262an8JpxBWxi+KG/8NODGQSptT+z6bVg/ddofx2w1AERX5z0PuX3phvP2+naXhTcEwEAAJDuuxmoTW9LyV+7o4P3h4iwfu0qTI6vMOQ3UX5LswvLCtD9/Y4msn+szicwVgO0/+8LB0ubCx1FF+oYZgr1zav7UuXYuf3C3w4OxgPYA3ICQuv7U+Rlndlnd0NG2jCs/dUPs8yX1ddv5vNkk28E0to/FOX3tb+/L7R4oF41WFeydyhL0Lt6VXjPBMCX37z6ARA+FdqYkr/5+W2AiLDzmimMrxzzA3UwLoAO3tnWgR6QQ6T673XWoCY86bRjbRn49oIy8YUZpGSIyJbJb3oCEMQEWL1oZpyAIAAyHNDT3YNm9V5f+2tlbT3/sKCgGu2vjyEdBrDa2dgSvsCRILBVT+OFwNL+xqqwAo5CV6i32p8In/jR+6fv7VX5vbMAANDs5KdYr1CSkr8n5NcgIqzbaQrj42OBqQ6l5VUQnwPzHDq678cCIoTVGUwELSCEr+ktRarTiRmh8Qm6F8EO1vnRyQiZo91/kZbQfCOL5JbmD/UMRLQ/mT1a+2ueqv59SJjuQLWmgAxm+TFnk7EOjPYPXqagR6G32v/+7EJrU3y1ip4KgC+/i8oEevciIP8cGA8BmI271LCTX4OIsGbVBFaOjZl+fW0F2Nl9jo7Y6248O8lHuwP+HAVWfM8qw0/p0YNofF9ar8ZjTAKdTQgAko1gkj6p2MQdROzgndBjswJ6OiwX1f5GEOhuPQTuu+pREExMWQjaIAnZUKZmRPuH2tUiejDxZ+9Df8x4x60zVOq8pProyliARvjPN07edO43s1cDeFXo5mq+9JP8dJtkvsYR/HNU83d+9ezdzSqqb7t44zjTxGFS0PMBnMrA0xcD+W2sXj2O+YUiKlUVXbRz/GGZ7Trv3T9I8VYLBmbLHNcmvCYXARA1c2Aq89u3HvwydFaf7gdkZn0pX7v6/fB2tF0H2xBE77Vpb/cMqOcLs90IhiC2DwB3E+QNJEZ+PLayepsdSX/VV7ZMFgsjT2MhXkiSTwbocG0V6GgjkyXoENgHvQaBrv7hedM39f46fcA7Ly/sKT3vHgBTwIDIT5gF0+Us6ZJLzppMnEzx5q/O/4NDNMPACbHX6oLb8Kz9K3jpod0V9Awgmy2hUnVNgI0swgd93QgFyLTKJKt7jcwxCIgugwCa6eSHpjIHTrhOtAEAJkhfgPz4Ly5uudMFSFhpvAjsfpBVrs4/sAKNRjD4A4OsUXh+ItIvGbjohg/u/IukbfaKT84d447ibGacToRVwT2oO2MmKwmvp9TJeq576I/PX/t4Ly/S87uw8Y5vZt/JwJf6TH4G4RdgvqQqpr/3jbe0b0699ZKFEyXTfwK8d/TCncYMeiEAVBsAuXwJVddfvyYacPM3Bl61nWJrjGfoqbWCIFsQHNOCRa+lFggbf78MjtV/mYGf/MXFz/z5AEJda2T1CJggAEKCQQuKIAJv3w+2kMi8/wcfWHN5u+127Ht55drd514DIf4ZwD8iKh17DGa868bzVn255xdCHwUAmOntl+WuA3ByH8i/mUHfZcbXvn7m1F3duoW3Xbxx3HUmP8KM88BqApRuBAyf3SMB4LcF8sUqXNezyBTstwmv/WjjELM26yOxLn/QjylKuwyWoNBhPXvgD4FMEO7Hf/Hw87s9q8gg6qeHCNvaPxAAVmWMYCGAiAniWsn5s2780JNmu9V+J35i2yFyLPMGsHgTkdyz15Qhwo03vHf6xG7m+ze8Xj8uonHuNxfWMtOtAA4Huk5+CfBN0qNLhJy84attTJGcFG/56sJxAP6LgaNi69lizKCXAgBQQqBYclFxPeObh7W9dbARBHpmnyDwphfQ1N/1klp6cQ2TbGMtnGk63f2y1dh8wo23ubjlHjek/UMmvn98mPwUWBaW4GISDyAjz73xvPU985mPuZhHds/NnyRBZwL8IjJZUN0Dge+sED3vpvet2tGr+6i9Zp9xzhVzO1El82MmNY9gCO2RfwODLmfPvfiSs1Y/1K/7mJlh8dAeC28A0+cIWGfq1EbAsNcCAFDTi5XKHjxPGiJHg2eANudh+d/qWMkwwsPEEwyhVUH2hBz6ONsd8AsBE/Cj2z3cclcVxny3egHM8RSn/YOQIRHlJOiL+fLOM7fOUJv5lK3jpE/nd/cy1TMIdDaAfbtU7J+J6SU3nDe9rV/3AQxAAADA2y7mcTGa+wQR3gmY1PJWyF8F4QcEumS3RyZunpmh/i/Bau5lYV2F+GMMOguMkbr1t35E77P3FoD+ZJQqHjxPR+fZrGWvfW/J1lJdDLWfAmrrXgBigvRnxDX+t4Rvwgc3qsx+bUUErsWNt1Vx619lPMmhYwm12t+P8HsCdC054j0/OH/njX161DWYmWHxh+mFFwmmMwl8EqP2+SeAB+CLNJm/6AarN6pfGIgA0Dj3svlnSCkuAOMkjslJqCE/414GXyKluOySsyY3D7LuUbzhkvkDHA//AtCroXNdYm4mTsg9a/8KTuhZDCBSBQbKFReux1b/NgfR/+grYYf6jbDgwOw3iTx+hFybFeZegx4BOxHohttd/OJuLzD7IwG+kGCAvrxgIejnAqPvvf6CNXf26lm2g5O+kFsvpXwjmM8EcFCCUzwiuh6SP3XDeav+OKh6D1QAaPyvS2f3Icq8DIxnM/BkENYwsAKMzcT8KAO/lCR+/LW3TP5l0HVthjf+d/4pRN5FTDgZlnVjfYSgg4C9EABx5NcflYoH6We0hfvgLQ0OMrIh6H8PcvZJHxv6bnWbkRqGa/rvWTsKhB/e5uL//U1Cjwcw17ODf0FgkCGcX5OUH77hwt0Sd+sNCid8fvZo8ugEQfRsBvYCsB5EJQA7IPkeEvilQ/JH33/vTg8Puq5DIQCWIs747+zh5OBCSH41/JmxojBBwP0qOOGwLucBNCC//l6pesHEl1aNQlaAnayjg3p6MQwdA+DI3PpWil2wki6DpdmsBMBfZWPtL8BEzq1SiA/feMH63/Tt4S0j9DwTcLniW+dM3QXgdWf8d/YTIP4sgJfY++NiG91CEvIzgJERB16V4fl+f5Cbr/U0/KG58H1+XxAI9ZutoJ5x7znoKzBdgUE/YHBxPULQrrdl8bNDf3KQec8PLlz/634/u+WEVAD0GL4geOkbLl44kxhfArByGMivvzgZgvSEn0fPgeUtwxqcidVYeSgB4cf7IEhNhw6/O9DkCPipgmZATfSejeURaH//b0VkRv/1Bx9a3/XZb1LUoqeDgVIEuPzs6UsE458AqD7eISC//sg4FIwKhOoG1KPozOAe02cY5PgDBCmhu+SC/Hkrdz6O/EH3o5UxqK6XJ2fktJT8/UMqAPqIb54z/WuP+aVgMt093ZID7ZLffCE/tUW78nogPQdj4UnoFGsyrr7pAQyNx21CfgCQep4/oV3+KkZWvvaGC3f9Yb+fy3JGKgD6jG+fs+oPYH4HMDzk1+45MYLpuBjBKD4wBFQykcnYi1yTEF9u3WuGBhABJMRHf3jBzjf06TGk8JEKgAHg8rdPX8qEG7tRVjfIbzYSmfUGAb3kng7jkRlWLGUwuIiTlBu7L3AbhJP5/Q//956f7Ff7pwiQCoABgSTeD5UF1rYl0E3yh+pA1ghAMyBHmmuGZuVpi/xB/YmFBIv39KvdU4SRCoAB4fK3T/8dwA8BM5K2JfSK/KEpFPyMP/Y78BteM6bcuvugVlNWkwWK39/w4V1/159WTxFFKgAGCCa6DAx4LY5k6Af51W9/mA91l/zMgCv9jj8n883+tHaKOKQCYICgSuX/MuC1IgD6R/6E14wpt+4+qyxPxRxkBtVret7QKeoiFQADxBXvWrsA8B2eTJaRvVTID6jVkwWJR6+7cM/tfWjqFHWQCoABg0F3eAliAEuJ/MoFAFigZ/Pdp0iGVAAMGMS4q+o1PmapkR8AXA9gdu7uTyunqIdUAAwagu8sVuu7AEuR/ABQrAIO5G19auUUdZAKgAFDupm6AmCpkp8BFCuAkM5v+9fSKeKQCoAB4zvvnNhYqorZ6PalTH4wUPZE4fsXrX+gv62dIopUAAwBShV5j/17qZNf3bN4uK+NnCIWqQAYApRc8RedDbgcyC8ZKEr8bRBtnSKMVAAMASSLOwsVWhbkB4B8BSBC4uXZUvQOqQAYAjD4zrkCWb+xZMnPAOYLgGT68yDaOkUYqQAYAjhe9a75kjWB8BImPxhYKAAT4N8PqLlTWEgFwBDginetXciXRW45kB8AFiooXX3hblsH09opbKQCYEhQdrFxOZBf5QBQSv4hQSoAhgRVF/cDS5/8YKDi0cMDauYUEaQCYEhQcHH7ciA/AOQr4vbBtHKKKFIBMCRYKI38bDmQnwHMVkTPlvFO0RpSATAk+NPtq39drNKSJ3+hAiw8svPPB9jUKSykawMOEX5958bC7qvkyqVKfgDYOEvllz9njxUDbegUBqkFMETIVcTmpUx+MDBf4h2DbOMUYaQCYIhQKNG9wNIlPwPIV+mhgTZyihBSATBEyFed65cy+QEgV8lcO8AmThFBKgCGCDv2WPv1sgdequSvumCsr/zXoNs5RYBUAAwR3nUglTfscO5ZiuQHgAe24YH3HbdXcaCNnCKEVAAMGSouncmMJUd+KYESibcMun1ThJF2Aw4h/u9vH/rTPruOHKN/L3byMwMbZulXJz9vj2cPum1ThJFaAEMIZ3rieQsFbwFYGuTPVzC3dtfREwbdrilqkQqAIcTxh+2SW73SeY7n0YK9fTGSvyqRHR+Vz37WITtnB92uKWqRCoAhxX777fk/EPwcBrYCi5P8LHnbiMP/+A9H7X3XoNszRTxSATDEOHi/Pf9HyMzhzGoZcWDxkB/ENzvMRz3tyL3uHHQ7pqiPNAi4CMDMdP9DG14pJT4E4CnAUJP/z8T8iaceted1RBSJYKQYNqQCYJHhvvsef6YLfgmBngfw3gxaD2B8QOQvSPBmAj0KoltYyp887ai90rn+FhH+fyzic8i71H2HAAAAAElFTkSuQmCC"


def load_app_icon():
    """把 APP_ICON_B64 轉成 QIcon；沒填或內容有問題時回傳 None。"""
    data = re.sub(r"^data:[^,]*,", "", APP_ICON_B64.strip())
    data = re.sub(r"\s+", "", data)
    if not data:
        return None
    try:
        pixmap = QPixmap()
        if pixmap.loadFromData(base64.b64decode(data)):
            return QIcon(pixmap)
    except (ValueError, TypeError):
        pass
    return None

# 桌面圖示：名稱 -> (登錄檔用的 GUID, 捷徑的目標位置, 捷徑圖示)
# 注意：「控制台」在桌面圖示設定裡用的是 ...4D6C-8FCE-1D8870FDCBA0，和開啟控制台用的位置不同。
DESKTOP_ITEMS = {
    "本機（此電腦）": ("{20D04FE0-3AEA-1069-A2D8-08002B30309D}",
                   "shell:::{20D04FE0-3AEA-1069-A2D8-08002B30309D}", r"%SystemRoot%\System32\imageres.dll,109"),
    "控制台": ("{5399E694-6CE5-4D6C-8FCE-1D8870FDCBA0}",
            "shell:::{21EC2020-3AEA-1069-A2DD-08002B30309D}", r"%SystemRoot%\System32\imageres.dll,22"),
    "使用者檔案": ("{59031A47-3F72-44A7-89C5-5595FE6B30EE}",
               "shell:::{59031A47-3F72-44A7-89C5-5595FE6B30EE}", None),
    "網路": ("{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}",
           "shell:::{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}", None),
    "資源回收筒": ("{645FF040-5081-101B-9F08-00AA002F954E}",
              "shell:::{645FF040-5081-101B-9F08-00AA002F954E}", None),
}
# 舊版程式誤寫的控制台 GUID，套用時順便清掉
STALE_DESKTOP_GUIDS = ["{5399E694-6CE5-4D6D-8792-F0EDA1C8F2E0}"]
DESKTOP_DEFAULT_SHOWN = {"資源回收筒"}  # 登錄檔沒有設定時，系統預設會顯示的項目
HIDE_ICON_KEYS = [
    r"Software\Microsoft\Windows\CurrentVersion\Explorer\HideDesktopIcons\NewStartPanel",
    r"Software\Microsoft\Windows\CurrentVersion\Explorer\HideDesktopIcons\ClassicStartMenu",
]
EXPLORER_ADV_KEY = r"Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"
CLASSIC_MENU_KEY = r"Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}"

TIME_OPTIONS = ([("永不", 0)]
                + [(f"{m} 分鐘", m) for m in (1, 2, 3, 5, 10, 15, 20, 25, 30, 45)]
                + [(f"{m // 60} 小時", m) for m in (60, 120, 180, 240, 300)])

# 系統工具頁：(分類, [(標題, 說明, 圖示字元, 顯示的指令, 開啟方式, 目標), ...])
# 開啟方式：start = 交給系統開啟、run = 直接執行、console = 開新的命令列視窗
TOOL_SECTIONS = [
    ("系統與硬體", [
        ("系統內容", "電腦名稱、網域、遠端設定", "\uE713", "sysdm.cpl", "start", "sysdm.cpl"),
        ("環境變數", "編輯系統與使用者變數", "\uE713", "sysdm.cpl,EditEnvironmentVariables", "run",
         ["rundll32.exe", "sysdm.cpl,EditEnvironmentVariables"]),
        ("系統組態", "開機與啟動服務設定", "\uE713", "msconfig.exe", "start", "msconfig.exe"),
        ("系統資訊", "硬體與軟體環境摘要", "\uE946", "msinfo32.exe", "start", "msinfo32.exe"),
        ("裝置管理員", "檢查驅動與硬體狀態", "\uE772", "devmgmt.msc", "start", "devmgmt.msc"),
        ("磁碟管理", "分割區與磁碟機代號", "\uEDA2", "diskmgmt.msc", "start", "diskmgmt.msc"),
        ("電源選項", "傳統電源計畫面板", "\uE7E8", "powercfg.cpl", "start", "powercfg.cpl"),
        ("DirectX 診斷", "顯示與音效資訊", "\uE7F4", "dxdiag.exe", "start", "dxdiag.exe"),
    ]),
    ("管理主控台", [
        ("電腦管理", "整合式管理主控台", "\uE770", "compmgmt.msc", "start", "compmgmt.msc"),
        ("服務", "啟動或停止系統服務", "\uE9F5", "services.msc", "start", "services.msc"),
        ("事件檢視器", "查看系統與應用程式事件", "\uE9D9", "eventvwr.msc", "start", "eventvwr.msc"),
        ("工作排程器", "管理排程工作", "\uE121", "taskschd.msc", "start", "taskschd.msc"),
        ("共用資料夾", "檢視與管理網路共用", "\uE8B7", "fsmgmt.msc", "start", "fsmgmt.msc"),
    ]),
    ("帳號與安全性", [
        ("使用者帳戶", "自動登入與帳號設定", "\uE77B", "netplwiz.exe", "start", "netplwiz.exe"),
        ("本機使用者和群組", "帳號管理（家用版沒有）", "\uE716", "lusrmgr.msc", "start", "lusrmgr.msc"),
        ("群組原則編輯器", "本機群組原則（家用版沒有）", "\uE8A5", "gpedit.msc", "start", "gpedit.msc"),
        ("本機安全性原則", "密碼與稽核原則（家用版沒有）", "\uE72E", "secpol.msc", "start", "secpol.msc"),
        ("憑證（電腦）", "本機電腦憑證存放區", "\uE72E", "certlm.msc", "start", "certlm.msc"),
        ("憑證（使用者）", "目前使用者憑證", "\uE72E", "certmgr.msc", "start", "certmgr.msc"),
        ("Windows 防火牆", "進階安全性防火牆", "\uE83D", "wf.msc", "start", "wf.msc"),
    ]),
    ("效能與維護", [
        ("工作管理員", "程序、效能與啟動項目", "\uE9D9", "taskmgr.exe", "start", "taskmgr.exe"),
        ("資源監視器", "CPU、記憶體、磁碟、網路", "\uE9D9", "resmon.exe", "start", "resmon.exe"),
        ("效能監視器", "計數器與效能記錄", "\uE9D9", "perfmon.msc", "start", "perfmon.msc"),
        ("磁碟清理", "清除暫存與系統檔案", "\uE74D", "cleanmgr.exe", "start", "cleanmgr.exe"),
        ("系統還原", "還原點與還原系統", "\uE777", "rstrui.exe", "start", "rstrui.exe"),
        ("Windows 更新", "檢查與安裝更新", "\uE895", "ms-settings:windowsupdate", "start", "ms-settings:windowsupdate"),
        ("程式和功能", "解除安裝或變更程式", "\uE71D", "appwiz.cpl", "start", "appwiz.cpl"),
        ("Windows 功能", "開啟或關閉 Windows 功能", "\uE71D", "optionalfeatures.exe", "start", "optionalfeatures.exe"),
    ]),
    ("系統修復", [
        ("系統檔案檢查", "掃描並修復受損的系統檔案", "", "sfc /scannow", "console",
         ["cmd.exe", "/k", "sfc /scannow"]),
        ("DISM 快速檢查", "只檢查映像是否已損毀（很快）", "", "DISM … /CheckHealth", "console",
         ["cmd.exe", "/k", "DISM /Online /Cleanup-Image /CheckHealth"]),
        ("DISM 完整掃描", "掃描元件存放區（數分鐘）", "", "DISM … /ScanHealth", "console",
         ["cmd.exe", "/k", "DISM /Online /Cleanup-Image /ScanHealth"]),
        ("DISM 修復映像", "用 Windows Update 修復元件存放區", "", "DISM … /RestoreHealth", "console",
         ["cmd.exe", "/k", "DISM /Online /Cleanup-Image /RestoreHealth"]),
        ("完整系統修復", "先 DISM 修復，再跑 sfc（建議順序）", "", "DISM /RestoreHealth && sfc", "console",
         ["cmd.exe", "/k", "DISM /Online /Cleanup-Image /RestoreHealth && sfc /scannow"]),
        ("磁碟檢查", "唯讀掃描 C 槽，不需要重開機", "", "chkdsk C: /scan", "console",
         ["cmd.exe", "/k", "chkdsk C: /scan"]),
        ("元件清理", "清除舊的更新元件，釋放空間", "", "DISM … /StartComponentCleanup", "console",
         ["cmd.exe", "/k", "DISM /Online /Cleanup-Image /StartComponentCleanup"]),
    ]),
    ("印表機", [
        ("裝置和印表機", "傳統裝置與印表機視窗", "\uE749", "shell:::{A8A91A66…}",
         "run", [EXPLORER, SHELL_DEVICES]),
        ("印表機與掃描器", "Windows 設定中的印表機頁面", "\uE749", "ms-settings:printers", "start", "ms-settings:printers"),
        ("印表機伺服器內容", "驅動程式與連接埠管理", "\uE749", "printui.dll /s /t2", "run",
         ["rundll32.exe", "printui.dll,PrintUIEntry", "/s", "/t2"]),
    ]),
    ("網路與遠端", [
        ("網路連線", "網路介面卡設定", "\uE968", "ncpa.cpl", "start", "ncpa.cpl"),
        ("網路共用中心", "傳統網路與共用中心", "\uE968", "control /name …NetworkAndSharingCenter", "run",
         ["control.exe", "/name", "Microsoft.NetworkAndSharingCenter"]),
        ("遠端桌面連線", "連線到其他電腦", "\uE8AF", "mstsc.exe", "start", "mstsc.exe"),
        ("遠端協助", "邀請或提供遠端協助", "\uE8AF", "msra.exe", "start", "msra.exe"),
    ]),
    ("網路診斷", [
        ("IP 設定", "顯示完整網路設定", "\uE968", "ipconfig /all", "console", ["cmd.exe", "/k", "ipconfig /all"]),
        ("清除 DNS 快取", "名稱解析異常時使用", "\uE72C", "ipconfig /flushdns", "console",
         ["cmd.exe", "/k", "ipconfig /flushdns"]),
        ("連線與連接埠", "目前的網路連線清單", "\uE968", "netstat -ano", "console", ["cmd.exe", "/k", "netstat -ano"]),
        ("路由表", "檢視路由設定", "\uE968", "route print", "console", ["cmd.exe", "/k", "route print"]),
    ]),
    ("進階與命令列", [
        ("登錄編輯程式", "檢視與修改登錄檔", "\uE943", "regedit.exe", "start", "regedit.exe"),
        ("命令提示字元", "以目前權限開啟", "\uE756", "cmd.exe", "console", ["cmd.exe"]),
        ("PowerShell", "以目前權限開啟", "\uE756", "powershell.exe", "console", ["powershell.exe"]),
        ("ODBC 資料來源", "資料來源管理員", "\uE8F1", "odbcad32.exe", "start", "odbcad32.exe"),
    ]),
    ("常用資料夾與檔案", [
        ("hosts 檔案", "用記事本編輯名稱解析", "\uE8A5", "drivers\\etc\\hosts", "run",
         ["notepad.exe", os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), r"System32\drivers\etc\hosts")]),
        ("公用桌面", "網址捷徑部署的位置", "\uE8B7", "C:\\Users\\Public\\Desktop", "run", [EXPLORER, str(PUBLIC_DESKTOP)]),
        ("所有使用者啟動", "開機自動執行的資料夾", "\uE7E8", "shell:common startup", "run", [EXPLORER, "shell:common startup"]),
        ("字型資料夾", "已安裝的字型", "\uE8D2", "shell:fonts", "run", [EXPLORER, "shell:fonts"]),
        ("暫存資料夾", "目前使用者的 %TEMP%", "\uE74D", "%TEMP%", "run",
         [EXPLORER, os.environ.get("TEMP", r"C:\Windows\Temp")]),
        ("本程式資料夾", "Windows_Toolbox_Max_Settings.json 所在位置", "\uE8B7", "程式所在資料夾", "run", [EXPLORER, str(APP_DIR)]),
    ]),
]


# ============================================================================
# 主題（淺色 / 深色）
# ============================================================================
PALETTES = {
    "light": dict(
        bg="#F3F5F9", side="#FFFFFF", card="#FFFFFF", border="#E1E6EF", text="#1B2437",
        muted="#6B768C", primary="#2563EB", primary_hover="#1D4ED8", primary_press="#1E40AF",
        input_bg="#F8FAFD", hover="#EEF2F9", sel="#E8EFFE", sel_text="#1D4ED8", danger="#D92D20",
        danger_bg="#FEF3F2", alt="#F8FAFD", row_alt="#F8FAFD", tile_hover="#FFFFFF", log_bg="#FBFCFE",
        scroll="#CBD3E1", icon_fg="#2563EB", ok="#16A34A", warn="#D97706",
        # 主題切換按鈕（淺色模式顯示藍色月亮）
        toggle="#4E73DF", toggle_hi="#3A5CC8", toggle_bg="#EAF0FD", toggle_bd="#C9D6F7", toggle_hover="#DCE6FB",
    ),
    # 深色模式：頁面 < 卡片 < 內層方塊 逐層變亮，邊框與文字對比也拉高，避免所有東西糊成同一個顏色
    "dark": dict(
        bg="#0D111A", side="#090C13", card="#182030", border="#2F3A55", text="#EEF2FA",
        muted="#A3AEC6", primary="#3B7DF5", primary_hover="#5E96FF", primary_press="#2F6BDD",
        input_bg="#0F1420", hover="#26314A", sel="#243A66", sel_text="#A5C8FF", danger="#FF7B7B",
        danger_bg="#3B1D23", alt="#202A3F", row_alt="#1C2539", tile_hover="#2A3652", log_bg="#090D15",
        scroll="#475473", icon_fg="#9CC2FF", ok="#4ADE80", warn="#FBBF24",
        # 主題切換按鈕（深色模式顯示橘色太陽）
        toggle="#FF9900", toggle_hi="#FFB340", toggle_bg="#33240F", toggle_bd="#6B4A1D", toggle_hover="#45301A",
    ),
}

# 紀錄等級：標籤文字，以及各主題下的 (文字色, 標籤底色)
LEVEL_LABEL = {"ok": "成功", "err": "失敗", "warn": "警告", "info": "資訊", "cmd": "輸出"}
LEVEL_COLORS = {
    "light": {"ok": ("#166534", "#DCFCE7"), "err": ("#991B1B", "#FEE2E2"),
              "warn": ("#92400E", "#FEF3C7"), "info": ("#1E40AF", "#DBEAFE"),
              "cmd": ("#4B5563", "#E5E7EB")},
    "dark": {"ok": ("#86EFAC", "#14532D"), "err": ("#FCA5A5", "#7F1D1D"),
             "warn": ("#FCD34D", "#78350F"), "info": ("#93C5FD", "#1E3A8A"),
             "cmd": ("#9CA3AF", "#1F2937")},
}
STATUS_COLORS = {
    "light": {"ok": "#16A34A", "err": "#DC2626", "warn": "#D97706", "info": "#2563EB"},
    "dark": {"ok": "#4ADE80", "err": "#F87171", "warn": "#FBBF24", "info": "#60A5FA"},
}

QSS = Template("""
* { font-family: "Microsoft JhengHei UI", "Segoe UI"; font-size: 14px; color: $text; }
QWidget#page, QStackedWidget { background: $bg; }
QScrollArea { background: $bg; border: none; }
QScrollArea > QWidget > QWidget { background: $bg; }

QWidget#sidebar { background: $side; border-right: 1px solid $border; }
QLabel#brand { font-size: 18px; font-weight: 700; }
QLabel#badge_ok { color: $ok; font-size: 12px; }
QLabel#badge_warn { color: $warn; font-size: 12px; }
QPushButton#navbtn { background: transparent; border: none; border-radius: 8px;
    padding: 10px 14px; text-align: left; color: $muted; }
QPushButton#navbtn:hover { background: $hover; color: $text; }
QPushButton#navbtn:pressed { background: $sel; }
QPushButton#navbtn:checked { background: $sel; color: $sel_text; font-weight: 600; }
QPushButton#iconbtn { background: $toggle_bg; border: 1px solid $toggle_bd; border-radius: 8px; color: $toggle;
    padding: 0; min-width: 34px; max-width: 34px; min-height: 34px; max-height: 34px; font-size: 16px; }
QPushButton#iconbtn:hover { background: $toggle_hover; border: 1px solid $toggle; }
QPushButton#iconbtn:pressed { background: $toggle_bd; }

QLabel#title { font-size: 24px; font-weight: 700; }
QLabel#desc { color: $muted; font-size: 14px; }
QLabel#cardtitle { font-size: 16px; font-weight: 600; }
QLabel#hint { color: $muted; font-size: 13px; }
QLabel#fieldlabel { color: $muted; font-size: 13px; }
QLabel#chip { font-family: Consolas, "Microsoft JhengHei UI"; font-size: 12px; color: $muted;
    background: $input_bg; border: 1px solid $border; border-radius: 5px; padding: 1px 6px; }
QLabel#toolicon { font-family: "$iconfont"; font-size: 20px; color: $icon_fg; background: $sel;
    border-radius: 10px; min-width: 40px; max-width: 40px; min-height: 40px; max-height: 40px; }
QFrame#card { background: $card; border: 1px solid $border; border-radius: 12px; }
QFrame#tile { background: $alt; border: 1px solid $border; border-radius: 10px; }
QFrame#tile:hover { border: 1px solid $primary; background: $tile_hover; }
QFrame#toolcard { background: $alt; border: 1px solid $border; border-radius: 10px; }
QFrame#toolcard:hover { border: 1px solid $primary; background: $tile_hover; }

QPushButton { background: $card; border: 1px solid $border; border-radius: 8px;
    padding: 7px 18px; min-height: 22px; }
QPushButton:hover { background: $hover; border: 1px solid $scroll; }
QPushButton:pressed { background: $sel; }
QPushButton:focus { border: 1px solid $primary; }
QPushButton:disabled { color: $muted; background: $alt; border: 1px solid $border; }
QPushButton#primary { background: $primary; border: 1px solid $primary; color: #FFFFFF; font-weight: 600; }
QPushButton#primary:hover { background: $primary_hover; border: 1px solid $primary_hover; }
QPushButton#primary:pressed { background: $primary_press; border: 1px solid $primary_press; }
QPushButton#primary:disabled { background: $scroll; border: 1px solid $scroll; color: $muted; }
QPushButton#danger { color: $danger; border: 1px solid $danger; background: $card; }
QPushButton#danger:hover { background: $danger_bg; border: 1px solid $danger; }
QPushButton::menu-indicator { image: none; width: 0px; }

QPushButton#logbtn, QPushButton#logbtn_danger { background: transparent; border: 1px solid $border;
    border-radius: 7px; padding: 0 12px; min-height: 30px; max-height: 30px; color: $muted; font-size: 13px; }
QPushButton#logbtn:hover { background: $hover; border: 1px solid $scroll; color: $text; }
QPushButton#logbtn:pressed { background: $sel; color: $sel_text; }
QPushButton#logbtn_danger:hover { background: $danger_bg; border: 1px solid $danger; color: $danger; }
QPushButton#logbtn_danger:pressed { background: $danger_bg; }

QLineEdit, QComboBox { background: $input_bg; border: 1px solid $border; border-radius: 8px;
    padding: 6px 12px; min-height: 22px; selection-background-color: $primary; selection-color: #FFFFFF; }
QLineEdit:hover, QComboBox:hover { border: 1px solid $scroll; }
QLineEdit:focus, QComboBox:focus { border: 1px solid $primary; }
QComboBox::drop-down { border: none; width: 30px; }
QComboBox::down-arrow { image: url($arrow); width: 12px; height: 12px; }
QFrame#datepicker { background: $alt; border: 1px solid $border; border-radius: 12px; }
QLabel#calweek { color: $muted; font-size: 12px; font-weight: 600; background: transparent; }
QLabel#wubig { font-size: 26px; font-weight: 700; background: transparent; }
QPushButton#calnav { background: $card; border: 1px solid $border; border-radius: 8px; padding: 0;
    min-width: 36px; max-width: 36px; min-height: 34px; max-height: 34px; font-size: 20px; }
QPushButton#calnav:hover { background: $sel; border: 1px solid $primary; color: $sel_text; }
QPushButton#calnav:disabled { color: $muted; background: transparent; border: 1px solid transparent; }
QPushButton#daycell { background: transparent; border: 1px solid transparent; border-radius: 9px; padding: 0;
    min-height: 0; color: $text; }
QPushButton#daycell:hover { background: $sel; border: 1px solid $primary; color: $sel_text; font-weight: 600; }
QPushButton#daycell:pressed { background: $primary_press; color: #FFFFFF; }
QPushButton#daycell[other="true"] { color: $muted; }
QPushButton#daycell[today="true"] { border: 1px solid $scroll; font-weight: 600; }
QPushButton#daycell[picked="true"], QPushButton#daycell[picked="true"]:hover {
    background: $primary; border: 1px solid $primary; color: #FFFFFF; font-weight: 700; }
QPushButton#daycell:disabled { color: $scroll; background: transparent; border: 1px solid transparent; }
QPushButton#chipbtn { padding: 6px 16px; border-radius: 16px; min-height: 20px; background: $alt; }
QPushButton#chipbtn:checked { background: $sel; border: 1px solid $primary; color: $sel_text; font-weight: 600; }
QComboBox QAbstractItemView { background: $card; border: 1px solid $border; outline: 0;
    selection-background-color: $sel; selection-color: $text; padding: 4px; }
QComboBox#logcombo { padding: 0 10px; min-height: 28px; max-height: 28px; font-size: 13px; border-radius: 7px; }
QComboBox#logcombo:hover { background: $hover; border: 1px solid $scroll; }
QMenu { background: $card; border: 1px solid $border; padding: 6px; }
QMenu::item { padding: 8px 22px; border-radius: 6px; }
QMenu::item:selected { background: $sel; }
QMenu::item:disabled { color: $muted; }
QMenu::separator { height: 1px; background: $border; margin: 6px 4px; }

QCheckBox { spacing: 10px; background: transparent; }
QCheckBox::indicator { width: 20px; height: 20px; border-radius: 6px; border: 1.5px solid $scroll; background: $input_bg; }
QCheckBox::indicator:hover { border: 1.5px solid $primary; }
QCheckBox::indicator:checked { background: $primary; border: 1.5px solid $primary; image: url($check); }

QTableWidget, QListWidget#list { background: $card; border: 1px solid $border; border-radius: 10px;
    alternate-background-color: $row_alt; selection-background-color: $sel; selection-color: $text; outline: 0; }
QTableWidget::item { padding: 4px 10px; border: none; }
QTableWidget::item:hover { background: $hover; }
QTableWidget::item:selected { background: $sel; }
QListWidget#list::item { padding: 8px 10px; border-radius: 6px; }
QListWidget#list::item:hover { background: $hover; }
QListWidget#list::item:selected { background: $sel; color: $text; }
QHeaderView::section { background: $card; color: $muted; border: none; border-bottom: 1px solid $border;
    padding: 10px; font-weight: 600; }
QTableCornerButton::section { background: $card; border: none; }

QTextEdit#log { background: $log_bg; border: none; border-top: 1px solid $border; padding: 8px 12px;
    font-family: Consolas, "Microsoft JhengHei UI"; font-size: 13px;
    selection-background-color: $primary; selection-color: #FFFFFF; }
QWidget#logheader { background: $card; }
QProgressBar { background: $border; border: none; border-radius: 3px; max-height: 6px; }
QProgressBar::chunk { background: $primary; border-radius: 3px; }

QScrollBar:vertical { background: transparent; width: 12px; margin: 2px; }
QScrollBar::handle:vertical { background: $scroll; border-radius: 4px; min-height: 30px; }
QScrollBar::handle:vertical:hover { background: $muted; }
QScrollBar:horizontal { background: transparent; height: 12px; margin: 2px; }
QScrollBar::handle:horizontal { background: $scroll; border-radius: 4px; min-width: 30px; }
QScrollBar::handle:horizontal:hover { background: $muted; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }

/* ---- 自訂視窗外框 ---- */
QFrame#winframe { background: $bg; border: 1px solid $border; border-radius: 10px; }
QFrame#dlgframe { background: $card; border: 1px solid $border; border-radius: 10px; }
QFrame#dlgfooter { background: $bg; border: none; border-top: 1px solid $border;
    border-bottom-left-radius: 9px; border-bottom-right-radius: 9px; }
QFrame#dlgfooter QPushButton { min-width: 84px; min-height: 22px; }
QWidget#titlebar { background: $side; border-bottom: 1px solid $border;
    border-top-left-radius: 9px; border-top-right-radius: 9px; }
QWidget#dlgtitlebar { background: transparent; }
QLabel#wintitle { font-size: 13px; font-weight: 600; background: transparent; }
QLabel#pill_ok { color: $ok; background: transparent; border: none; padding: 0 4px; font-size: 12px; font-weight: 600; }
QLabel#pill_warn { color: $warn; background: transparent; border: none; padding: 0 4px; font-size: 12px; font-weight: 600; }
QFrame#reporttile { background: $alt; border: 1px solid $border; border-radius: 10px; }
QWidget#reportwrap { background: transparent; }
QPushButton#foldbtn { background: transparent; border: none; border-radius: 6px; padding: 0;
    min-width: 28px; max-width: 28px; min-height: 28px; max-height: 28px; }
QPushButton#foldbtn:hover { background: $hover; }
QLabel#foldhint { font-size: 12px; font-weight: 600; background: transparent; }
QPushButton#winbtn, QPushButton#winbtn_close { background: transparent; border: none; border-radius: 0;
    padding: 0; min-width: 46px; max-width: 46px; min-height: 44px; max-height: 44px; }
QPushButton#winbtn:hover { background: $hover; }
QPushButton#winbtn:pressed { background: $sel; }
QPushButton#winbtn_close:hover { background: #E81123; }
QPushButton#winbtn_close:pressed { background: #C50F1F; }
QToolTip { background: $card; color: $text; border: 1px solid $border; padding: 6px; }
QSplitter::handle:vertical { background: transparent; border-top: 1px solid $border; }
QSplitter::handle:vertical:hover { background: $hover; }
""")


def make_assets(pal) -> dict:
    """QSS 沒辦法直接畫勾號與下拉箭頭，這裡先畫成圖檔再引用。"""
    folder = Path(tempfile.gettempdir()) / "wintoolbox_assets"
    folder.mkdir(exist_ok=True)

    def draw(name, color, painter_fn):
        path = folder / name
        pm = QPixmap(48, 48)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor(color), 5)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        painter_fn(p)
        p.end()
        pm.save(str(path))
        return str(path).replace("\\", "/")

    check = draw("check.png", "#FFFFFF", lambda p: (p.drawLine(11, 25, 20, 34), p.drawLine(20, 34, 37, 14)))
    arrow = draw(f"arrow_{pal['bg'][1:]}.png", pal["muted"], lambda p: (p.drawLine(12, 18, 24, 31), p.drawLine(24, 31, 36, 18)))
    return {"check": check, "arrow": arrow}


# ============================================================================
# 系統輔助函式
# ============================================================================
def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def relaunch_as_admin() -> bool:
    """用 UAC 重新啟動自己。使用者按下「否」時回傳 False。"""
    exe = sys.executable
    if IS_PACKED:      # 打包後的 exe 本身就是程式，不需要再帶腳本路徑
        if "__compiled__" in globals():
            # Nuitka onefile 的 sys.executable 在暫存解壓縮資料夾，要用最初啟動的 exe 路徑，
            # 不然提升後的新行程會把「程式所在資料夾」判斷成暫存資料夾
            exe = str(Path(sys.argv[0]).resolve())
        params = subprocess.list2cmdline(sys.argv[1:])
    else:
        pythonw = Path(exe).with_name("pythonw.exe")
        if pythonw.exists():
            exe = str(pythonw)  # 用 pythonw 避免多出一個命令列視窗
        params = subprocess.list2cmdline([str(Path(sys.argv[0]).resolve())] + sys.argv[1:])
    ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1)
    return ret > 32


def sys32(name: str) -> str:
    """取得 System32 內的程式路徑；32 位元 Python 跑在 64 位元系統時要改走 Sysnative。"""
    root = os.environ.get("SystemRoot", r"C:\Windows")
    folder = "Sysnative" if os.path.exists(os.path.join(root, "Sysnative")) else "System32"
    return os.path.join(root, folder, name)


def run_cmd(args, log, echo=True, timeout=1800, encoding="oem"):
    """執行外部命令。回傳 (結束碼, 輸出文字)。echo=True 時會把命令與輸出寫進紀錄。"""
    if echo:
        log("> " + subprocess.list2cmdline(args), "cmd")
    proc = subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            creationflags=NO_WINDOW)
    try:
        raw, _ = proc.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        proc.kill()                 # 逾時就結束子行程，不要讓它在背景繼續跑
        proc.communicate()
        raise
    text = raw.decode(encoding, errors="replace").strip()
    if echo and text:
        for line in text.splitlines():
            if line.strip():
                log("    " + line.rstrip(), "cmd")
    return proc.returncode, text


def run_ps(script: str, log, echo=True):
    """以暫存 .ps1 檔執行 PowerShell（避免命令列長度上限），並固定使用 UTF-8 輸出。"""
    header = "[Console]::OutputEncoding=[Text.Encoding]::UTF8\r\n$ProgressPreference='SilentlyContinue'\r\n"
    fd, path = tempfile.mkstemp(suffix=".ps1")
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig") as f:
            f.write(header + script)
        exe = sys32(r"WindowsPowerShell\v1.0\powershell.exe")
        return run_cmd([exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", path],
                       log, echo=echo, encoding="utf-8")
    finally:
        try:
            os.remove(path)
        except OSError:
            pass


def ps_quote(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"


def reg_get(root, path, name, default=None):
    try:
        with winreg.OpenKey(root, path) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return default


def reg_set_dword(root, path, name, value):
    with winreg.CreateKey(root, path) as k:
        winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, int(value))


def refresh_shell():
    """通知檔案總管重新整理桌面與圖示。"""
    ctypes.windll.shell32.SHChangeNotify(0x08000000, 0, None, None)  # SHCNE_ASSOCCHANGED


def explorer_running() -> bool:
    try:
        out = subprocess.run([sys32("tasklist.exe"), "/fi", "imagename eq explorer.exe", "/nh"],
                             capture_output=True, creationflags=NO_WINDOW).stdout
        return b"explorer.exe" in out.lower()
    except Exception:
        return False


def safe_name(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "shortcut"


def normalize_url(url: str) -> str:
    url = url.strip()
    if url and not re.match(r"^[A-Za-z][A-Za-z0-9+.\-]*://", url):
        url = "https://" + url
    return url


def fmt_minutes(m: int) -> str:
    return "永不" if m == 0 else (f"{m} 分鐘" if m < 60 else f"{m // 60} 小時")


# ============================================================================
# 網址捷徑：讀取桌面現有的 .url
# ============================================================================
def desktop_dirs():
    dirs = [PUBLIC_DESKTOP]
    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:  # CSIDL_DESKTOPDIRECTORY
        user_desktop = Path(buf.value)
        if user_desktop not in dirs:
            dirs.append(user_desktop)
    return dirs


def read_url_file(path: Path):
    try:
        data = path.read_bytes()
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("mbcs", errors="replace")
        m = re.search(r"^\s*URL\s*=\s*(\S.*?)\s*$", text, re.M | re.I)
        return m.group(1) if m else None
    except OSError:
        return None


def scan_desktop_urls():
    """掃描公用桌面與目前使用者桌面上的網址捷徑（只收 http/https/ftp，避免撈到 Steam 之類的遊戲捷徑）。"""
    found = []
    for folder in desktop_dirs():
        if not folder.is_dir():
            continue
        for p in sorted(folder.glob("*.url")):
            url = read_url_file(p)
            if url and re.match(r"^(https?|ftps?)://", url, re.I):
                found.append({"name": p.stem, "url": url})
    return found


# ============================================================================
# INF 解析（印表機驅動）
# ============================================================================
def read_inf(path: Path) -> str:
    data = path.read_bytes()
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return data.decode("utf-16", errors="replace")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("mbcs", errors="replace")


def parse_inf(text):
    sections, current = {}, None
    for raw in text.splitlines():
        line = raw.split(";", 1)[0].strip()
        if not line:
            continue
        if line.startswith("[") and line.endswith("]"):
            current = line[1:-1].strip().lower()
            sections.setdefault(current, [])
        elif current is not None:
            sections[current].append(line)
    return sections


def inf_models(text):
    """取出 INF 內宣告的印表機型號名稱（會展開 %字串% 變數）。"""
    sections = parse_inf(text)
    strings = {}
    for line in sections.get("strings", []):
        if "=" in line:
            k, v = line.split("=", 1)
            strings[k.strip().lower()] = v.strip().strip('"')

    def resolve(s):
        s = s.strip()
        if s.startswith("%") and s.endswith("%"):
            return strings.get(s[1:-1].lower(), s[1:-1])
        return s.strip('"')

    names = []
    for line in sections.get("manufacturer", []):
        if "=" not in line:
            continue
        parts = [p.strip() for p in line.split("=", 1)[1].split(",")]
        for sec in [parts[0]] + [f"{parts[0]}.{d}" for d in parts[1:]]:
            for model_line in sections.get(sec.lower(), []):
                if "=" in model_line:
                    names.append(resolve(model_line.split("=", 1)[0]))
    return list(dict.fromkeys(n for n in names if n))


def is_printer_inf(text) -> bool:
    return re.search(r"^\s*Class\s*=\s*Printer", text, re.I | re.M) is not None


# ============================================================================
# 實際執行動作（都在背景執行緒中跑，log(訊息, 等級) 用來回報進度）
# ============================================================================
def job_power(log, monitor, disk, standby, hibernate_never):
    log(f"設定電源：螢幕 {fmt_minutes(monitor)}、硬碟 {fmt_minutes(disk)}、待機 {fmt_minutes(standby)}", "info")
    powercfg = sys32("powercfg.exe")
    failed = 0
    for scope, label in (("ac", "插電"), ("dc", "電池")):
        settings = [("monitor-timeout", monitor), ("disk-timeout", disk), ("standby-timeout", standby)]
        if hibernate_never:
            settings.append(("hibernate-timeout", 0))
        for key, value in settings:
            rc, _ = run_cmd([powercfg, "/change", f"{key}-{scope}", str(value)], log)
            if rc != 0:
                failed += 1
                log(f"{label}模式的 {key} 設定失敗（結束碼 {rc}）", "warn")
    if failed == 0:
        log("電源設定已套用到插電與電池模式", "ok")


def job_context_menu(log, classic, restart):
    if classic:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, CLASSIC_MENU_KEY + r"\InprocServer32") as k:
            winreg.SetValueEx(k, "", 0, winreg.REG_SZ, "")
        log("已寫入設定：使用舊版右鍵選單", "ok")
    else:
        for sub in (CLASSIC_MENU_KEY + r"\InprocServer32", CLASSIC_MENU_KEY):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
            except FileNotFoundError:
                pass
        log("已移除設定：恢復 Windows 11 新版右鍵選單", "ok")
    if restart:
        restart_explorer(log)


_user32 = None


def user32():
    """取得設定好參數型別的 user32（HWND 是 64 位元指標，不設型別的話會被截成 32 位元）。"""
    global _user32
    if _user32 is None:
        u = ctypes.WinDLL("user32", use_last_error=True)
        u.FindWindowExW.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_wchar_p]
        u.FindWindowExW.restype = ctypes.c_void_p
        u.PostMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t]
        u.SendMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_size_t, ctypes.c_ssize_t]
        u.SendMessageW.restype = ctypes.c_ssize_t
        u.GetClassNameW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int]
        _user32 = u
    return _user32


def find_desktop_view():
    """用列舉視窗的方式找到桌面的圖示檢視（SHELLDLL_DefView）。
    桌面可能掛在 Progman 底下，換過桌布後也可能被搬到某個 WorkerW 底下，所以兩種都要找。"""
    u = user32()
    found = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def visit(hwnd, _lparam):
        buf = ctypes.create_unicode_buffer(64)
        u.GetClassNameW(hwnd, buf, 64)
        if buf.value in ("Progman", "WorkerW"):
            view = u.FindWindowExW(hwnd, None, "SHELLDLL_DefView", None)
            if view:
                found.append(view)
                return False
        return True

    u.EnumWindows(visit, 0)
    return found[0] if found else None


def desktop_item_count() -> int:
    """桌面目前顯示的項目數量（含系統圖示）；桌面還沒載入時回傳 -1。"""
    u = user32()
    view = find_desktop_view()
    listview = u.FindWindowExW(view, None, "SysListView32", None) if view else None
    return int(u.SendMessageW(listview, 0x1004, 0, 0)) if listview else -1   # LVM_GETITEMCOUNT


def wait_desktop_count(timeout=8.0) -> int:
    """等桌面載入完成（項目數大於 0）後回傳數量，逾時就回傳最後一次讀到的值。"""
    count, deadline = -1, time.time() + timeout
    while time.time() < deadline:
        count = desktop_item_count()
        if count > 0:
            time.sleep(0.8)            # 圖示是陸續載入的，多等一下再讀最終數量
            return desktop_item_count()
        time.sleep(0.4)
    return count


def restart_explorer(log):
    """結束 explorer.exe 並確認桌面真的回來了。系統通常會自己重啟，若沒有就手動啟動。"""
    log("重新啟動檔案總管…", "info")
    run_cmd([sys32("taskkill.exe"), "/f", "/im", "explorer.exe"], log)
    deadline = time.time() + 4
    while time.time() < deadline and not find_desktop_view():
        time.sleep(0.4)
    if not find_desktop_view():
        log("系統沒有自動帶起檔案總管，改為手動啟動", "warn")
        subprocess.Popen([EXPLORER])
        deadline = time.time() + 12
        while time.time() < deadline and not find_desktop_view():
            time.sleep(0.4)
    if find_desktop_view():
        log("檔案總管已重新啟動，桌面已載入", "ok")
    else:
        log("桌面沒有載入，請手動執行 explorer.exe，或登出後再登入", "err")


def explorer_owner() -> str:
    """回傳正在執行 explorer.exe（也就是登入桌面）的使用者，格式為 網域 + 反斜線 + 帳號；查不到時回傳空字串。"""
    try:
        out = subprocess.run([sys32("tasklist.exe"), "/v", "/fo", "csv", "/nh", "/fi", "imagename eq explorer.exe"],
                             capture_output=True, creationflags=NO_WINDOW).stdout.decode("oem", errors="replace")
        for row in csv.reader(out.splitlines()):
            if len(row) > 6 and row[0].lower() == "explorer.exe":
                return row[6]
    except Exception:
        pass
    return ""


def refresh_desktop_view():
    """對桌面視窗送出 F5，請它重新整理（不需要重啟檔案總管）。"""
    view = find_desktop_view()
    if view:
        u = user32()
        u.PostMessageW(view, 0x0100, 0x74, 0)  # WM_KEYDOWN, VK_F5
        u.PostMessageW(view, 0x0101, 0x74, 0)  # WM_KEYUP


def desktop_icon_shown(name: str) -> bool:
    """原生桌面圖示目前是否顯示（登錄檔沒設定時，依系統預設值判斷）。"""
    value = reg_get(winreg.HKEY_CURRENT_USER, HIDE_ICON_KEYS[0], DESKTOP_ITEMS[name][0])
    return (value == 0) if value is not None else (name in DESKTOP_DEFAULT_SHOWN)


def job_desktop_icons(log, states, mode, restart=False):
    """states: {項目名稱: True=顯示/建立, False=隱藏/移除}；restart 只對原生圖示有意義。"""
    if mode == "native":
        # 原生圖示的設定是寫在「目前使用者」的登錄檔。如果這支程式是用另一個管理員帳號提升權限，
        # 寫進去的會是那個帳號的設定，登入者的桌面當然不會有變化，這裡先檢查並提醒。
        me = os.environ.get("USERNAME", "")
        owner = explorer_owner()
        if owner and me and owner.split("\\")[-1].lower() != me.lower():
            log(f"登入桌面的使用者是 {owner}，但程式是以 {me} 的身分執行，設定會寫到 {me} 的登錄檔，"
                f"桌面不會有變化。請改用「公用桌面捷徑」，或用 {owner} 本人的帳號提升權限。", "err")

        before = desktop_item_count()
        previous = {name: desktop_icon_shown(name) for name in states}
        for key in HIDE_ICON_KEYS:                       # 清掉舊版程式誤寫的值
            for stale in STALE_DESKTOP_GUIDS:
                try:
                    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key, 0, winreg.KEY_SET_VALUE) as k:
                        winreg.DeleteValue(k, stale)
                except OSError:
                    pass
        for name, show in states.items():
            guid = DESKTOP_ITEMS[name][0]
            want = 0 if show else 1
            for key in HIDE_ICON_KEYS:
                reg_set_dword(winreg.HKEY_CURRENT_USER, key, guid, want)
            if reg_get(winreg.HKEY_CURRENT_USER, HIDE_ICON_KEYS[0], guid) == want:
                log(f"桌面圖示「{name}」已設為{'顯示' if show else '隱藏'}", "ok")
            else:
                log(f"桌面圖示「{name}」寫入後讀回的值不一致", "err")

        if restart:
            restart_explorer(log)   # 登錄檔要等檔案總管重新載入才會生效，這是最可靠的做法
        else:
            refresh_shell()
            refresh_desktop_view()
            time.sleep(1.5)

        # 用桌面實際的項目數量驗證：數量應該剛好增減「這次有變動的項目」
        change = sum(1 for n, s in states.items() if s and not previous[n]) \
            - sum(1 for n, s in states.items() if not s and previous[n])
        after = wait_desktop_count()
        if before >= 0 and after >= 0:
            expected = before + change
            if after == expected:
                log(f"桌面項目數 {before} → {after}，與預期相符", "ok")
            else:
                log(f"桌面項目數 {before} → {after}（預期 {expected}），桌面可能還沒更新；"
                    f"請勾選「套用後重啟檔案總管」，或改用「公用桌面捷徑」", "warn")
        return

    PUBLIC_DESKTOP.mkdir(parents=True, exist_ok=True)
    script = []
    for name, show in states.items():
        _, target, icon = DESKTOP_ITEMS[name]
        lnk = PUBLIC_DESKTOP / (safe_name(re.split(r"[（(]", name)[0]) + ".lnk")
        if show:
            lines = ["$s=(New-Object -ComObject WScript.Shell).CreateShortcut(" + ps_quote(str(lnk)) + ")",
                     "$s.TargetPath=" + ps_quote(EXPLORER),
                     "$s.Arguments=" + ps_quote(target)]
            if icon:
                lines.append("$s.IconLocation=" + ps_quote(icon))
            lines.append("$s.Save()")
            script.append(";".join(lines))
        elif lnk.exists():
            try:
                lnk.unlink()
                log(f"刪除捷徑：{lnk.name}", "ok")
            except PermissionError:
                log(f"權限不足，無法刪除 {lnk}", "err")
    if script:
        rc, out = run_ps("\r\n".join(script), log, echo=False)
        if rc != 0:
            log("建立捷徑時 PowerShell 回報錯誤：" + out.strip()[:200], "err")
        for name, show in states.items():
            lnk = PUBLIC_DESKTOP / (safe_name(re.split(r"[（(]", name)[0]) + ".lnk")
            if show:
                log(f"已建立捷徑：{lnk.name}" if lnk.exists() else f"捷徑沒有建立成功：{lnk.name}",
                    "ok" if lnk.exists() else "err")
    refresh_shell()
    refresh_desktop_view()


EXPLORER_OPTION_LABELS = {
    "HideFileExt": "顯示副檔名",
    "Hidden": "顯示隱藏檔案",
    "LaunchTo": "檔案總管預設開啟「本機」",
    "TaskbarAl": "工作列圖示靠左",
}


def job_explorer_options(log, values):
    """values: {登錄值名稱: 數值}"""
    for name, value in values.items():
        reg_set_dword(winreg.HKEY_CURRENT_USER, EXPLORER_ADV_KEY, name, value)
        log(f"已設定：{EXPLORER_OPTION_LABELS.get(name, name)}", "ok")
    refresh_shell()
    log("已開啟的檔案總管視窗請按 F5；工作列對齊需要重新啟動檔案總管才會生效", "info")


def job_deploy_urls(log, entries):
    if not entries:
        log("網址清單是空的，沒有可部署的項目", "warn")
        return 0
    PUBLIC_DESKTOP.mkdir(parents=True, exist_ok=True)
    done = 0
    for e in entries:
        path = PUBLIC_DESKTOP / (safe_name(e["name"]) + ".url")
        url = quote(e["url"], safe=":/?#[]@!$&'()*+,;=%~-._")  # .url 檔不適合放非 ASCII 字元
        try:
            path.write_text(f"[InternetShortcut]\r\nURL={url}\r\n", encoding="utf-8")
            log(f"已建立：{path.name}", "ok")
            done += 1
        except PermissionError:
            log(f"權限不足，無法寫入 {path}（請確認是以系統管理員執行）", "err")
        except OSError as ex:
            log(f"{path.name}：{ex}", "err")
    refresh_shell()
    return done


def job_remove_urls(log, entries):
    removed = 0
    for e in entries:
        path = PUBLIC_DESKTOP / (safe_name(e["name"]) + ".url")
        try:
            path.unlink()
            log(f"已從公用桌面移除：{path.name}", "ok")
            removed += 1
        except FileNotFoundError:
            log(f"公用桌面上沒有：{path.name}", "info")
        except PermissionError:
            log(f"權限不足，無法刪除 {path.name}", "err")
    refresh_shell()
    return removed


def job_scan_printer_inf(log, folder: Path):
    """掃描資料夾；回傳 [(inf 路徑, 型號清單)]。優先只列出 Class=Printer 的檔案。"""
    log(f"掃描：{folder}", "info")
    all_inf = list(folder.rglob("*.inf"))
    printers, others = [], []
    for p in all_inf:
        try:
            text = read_inf(p)
        except OSError:
            continue
        (printers if is_printer_inf(text) else others).append((p, inf_models(text)))
    if not all_inf:
        log("資料夾內沒有找到 .inf 檔", "warn")
    elif not printers:
        log("沒有找到 Class=Printer 的 INF，改為列出全部 INF，請自行確認", "warn")
        return others
    else:
        log(f"找到 {len(printers)} 個印表機驅動 INF（另有 {len(others)} 個非印表機 INF 已略過）", "ok")
    return printers


def job_install_printers(log, files, register):
    """files: [(inf 路徑, 型號清單)]"""
    if register:
        rc, out = run_cmd([sys32("sc.exe"), "query", "spooler"], log, echo=False)
        if "RUNNING" not in out.upper():
            log("列印多工緩衝處理器未執行，嘗試啟動…", "warn")
            run_cmd([sys32("net.exe"), "start", "spooler"], log)
    for path, models in files:
        log(f"安裝驅動：{path.name}", "info")
        rc, _ = run_cmd([sys32("pnputil.exe"), "/add-driver", str(path), "/install"], log)
        if rc == 0:
            log(f"{path.name} 已加入驅動存放區", "ok")
        elif rc == 3010:
            log(f"{path.name} 安裝完成，但需要重新開機才會生效", "warn")
        else:
            log(f"{path.name} 安裝失敗（結束碼 {rc}）", "err")
            continue
        if register and models:
            log(f"註冊 {len(models)} 個型號（Add-PrinterDriver）…", "info")
            names = ",".join(ps_quote(m) for m in models)
            script = ("foreach($n in @(" + names + ")){ try{ Add-PrinterDriver -Name $n -ErrorAction Stop;"
                      " Write-Output ('OK|'+$n) }catch{ Write-Output ('FAIL|'+$n+'|'+$_.Exception.Message) } }")
            _, out = run_ps(script, log, echo=False)
            ok = sum(1 for l in out.splitlines() if l.startswith("OK|"))
            for l in out.splitlines():
                if l.startswith("FAIL|"):
                    log("型號註冊失敗：" + l[5:].replace("|", " - "), "warn")
            log(f"型號註冊完成：成功 {ok} / {len(models)}", "ok" if ok == len(models) else "warn")
    log("驅動安裝流程結束", "info")


def job_install_fonts(log, folder: Path, recursive: bool):
    exts = {".ttf", ".otf", ".ttc"}
    items = folder.rglob("*") if recursive else folder.glob("*")
    files = [p for p in items if p.suffix.lower() in exts]
    if not files:
        log("資料夾內沒有找到字型檔（.ttf / .otf / .ttc）", "warn")
        return
    log(f"找到 {len(files)} 個字型檔，開始安裝", "info")
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    installed = skipped = failed = 0
    reg = winreg.CreateKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
    try:
        for p in files:
            dest = fonts_dir / p.name
            try:
                if dest.exists():
                    log(f"略過（系統已有同名檔案）：{p.name}", "info")
                    skipped += 1
                    continue
                shutil.copy2(p, dest)
                kind = "OpenType" if p.suffix.lower() == ".otf" else "TrueType"
                winreg.SetValueEx(reg, f"{p.stem} ({kind})", 0, winreg.REG_SZ, p.name)
                ctypes.windll.gdi32.AddFontResourceW(str(dest))
                log(f"已安裝：{p.name}", "ok")
                installed += 1
            except PermissionError:
                log(f"權限不足：{p.name}（請以系統管理員執行）", "err")
                failed += 1
            except OSError as ex:
                log(f"{p.name}：{ex}", "err")
                failed += 1
    finally:
        winreg.CloseKey(reg)
    ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001D, 0, 0, 0x2, 1000, None)  # WM_FONTCHANGE
    level = "ok" if failed == 0 else "warn"
    log(f"字型安裝結果：成功 {installed}、略過 {skipped}、失敗 {failed}", level)


# ---------------------------------------------------------------- 授權與 Win 鍵檢測
LICENSE_STATUS = {
    0: ("未授權", "err"),
    1: ("已啟用", "ok"),
    2: ("初始寬限期（尚未啟用）", "warn"),
    3: ("額外寬限期（尚未啟用）", "warn"),
    4: ("非正版寬限期", "warn"),
    5: ("通知模式（尚未啟用）", "err"),
    6: ("延長寬限期", "warn"),
}


class Report:
    """收集檢測結果：每一列同時寫進執行紀錄，並整理成彈出視窗要顯示的內容。"""

    def __init__(self, log):
        self.log = log
        self.rows = []   # [(項目, 內容, 等級)]

    def add(self, label, value, level="info"):
        self.rows.append((label, value, level))
        self.log(f"{label}：{value}", level)

    def done(self, headline, level):
        return headline, level, self.rows


def job_license_check(log):
    """查詢 Windows 啟用狀態、金鑰後五碼，以及主機板韌體內嵌的 OEM 金鑰。"""
    script = r"""
$ErrorActionPreference = 'Stop'
try {
  $os = Get-CimInstance Win32_OperatingSystem
  Write-Output ('OS|' + $os.Caption + '|' + $os.Version + '|' + $os.BuildNumber)
  $f = "ApplicationId='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL"
  $p = Get-CimInstance SoftwareLicensingProduct -Filter $f | Select-Object -First 1
  if ($p) {
    Write-Output ('PROD|' + $p.Name + '|' + $p.Description + '|' + $p.LicenseStatus + '|' + $p.PartialProductKey + '|' + $p.GracePeriodRemaining)
  } else { Write-Output 'PROD|NONE' }
  $s = Get-CimInstance SoftwareLicensingService
  Write-Output ('OEM|' + $s.OA3xOriginalProductKey)
} catch { Write-Output ('ERR|' + $_.Exception.Message) }
"""
    rep = Report(log)
    log("查詢 Windows 授權資訊…", "info")
    _, out = run_ps(script, log, echo=False)
    headline, level = "沒有取得授權資訊", "warn"
    for line in out.splitlines():
        parts = line.strip().split("|")
        tag = parts[0]
        if tag == "OS" and len(parts) >= 4:
            rep.add("系統", f"{parts[1]}（版本 {parts[2]}，組建 {parts[3]}）")
        elif tag == "PROD":
            if len(parts) < 3:
                rep.add("授權產品", "找不到已安裝金鑰的 Windows 授權（可能尚未輸入金鑰）", "warn")
                headline, level = "找不到已安裝的授權金鑰", "warn"
                continue
            name, desc, status, partial, grace = (parts + [""] * 6)[1:6]
            rep.add("授權產品", name)
            rep.add("授權類型", desc)
            rep.add("金鑰後五碼", partial)
            text, lv = LICENSE_STATUS.get(int(status) if status.isdigit() else -1, (f"未知狀態 {status}", "warn"))
            rep.add("啟用狀態", text, lv)
            headline, level = f"Windows {text}", lv
            if grace.isdigit() and int(grace) > 0:
                rep.add("剩餘時間", f"約 {int(grace) // 1440} 天")
        elif tag == "OEM":
            key = parts[1].strip() if len(parts) > 1 else ""
            rep.add("OEM 金鑰", key or "主機板韌體沒有內嵌金鑰（自組機或零售版常見）")
        elif tag == "ERR":
            rep.add("查詢失敗", parts[1] if len(parts) > 1 else line, "err")
            headline, level = "無法取得授權資訊", "err"
    return rep.done(headline, level)


def job_license_details(log):
    """呼叫 slmgr 的詳細授權資訊（用 cscript 才能取得文字輸出，而不是跳出視窗）。"""
    rep = Report(log)
    log("讀取詳細授權資訊（slmgr /dlv）…", "info")
    rc, out = run_cmd([sys32("cscript.exe"), "//nologo", sys32("slmgr.vbs"), "/dlv"], log, echo=False)
    if rc != 0 or not out.strip():
        rep.add("slmgr 執行失敗", f"結束碼 {rc}", "err")
        return rep.done("無法取得詳細授權資訊", "err")
    for line in out.splitlines():
        if ":" in line:
            key, value = line.split(":", 1)
            if key.strip() and value.strip():
                rep.add(key.strip(), value.strip())
    return rep.done("詳細授權資訊", "info")


def job_install_gpedit(log):
    """家用版沒有群組原則編輯器：把系統內建的 GroupPolicy 元件套件（.mum）用 DISM 安裝回來。"""
    rep = Report(log)
    gpedit = Path(sys32("gpedit.msc"))
    if gpedit.exists():
        rep.add("群組原則編輯器", "已經安裝，不需要再安裝（可到「系統工具」開啟 gpedit.msc）", "ok")
        return rep.done("群組原則編輯器已存在", "ok")
    packages = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "servicing" / "Packages"
    found = []
    # 與常見的安裝批次檔相同：檔名 Package~3* 才是主套件（先 ClientExtensions、再 ClientTools）
    for pattern in ("Microsoft-Windows-GroupPolicy-ClientExtensions-Package~3*.mum",
                    "Microsoft-Windows-GroupPolicy-ClientTools-Package~3*.mum"):
        found += sorted(packages.glob(pattern))
    if not found:
        rep.add("找不到元件套件", f"{packages} 內沒有 GroupPolicy 套件，這個 Windows 版本無法用此方式安裝", "err")
        return rep.done("無法安裝群組原則編輯器", "err")
    log(f"找到 {len(found)} 個套件，開始用 DISM 安裝（約需 1～5 分鐘）…", "info")
    failed = 0
    for mum in found:
        rc, _ = run_cmd([sys32("dism.exe"), "/Online", "/NoRestart", "/Add-Package", f"/PackagePath:{mum}"],
                        log, echo=False, timeout=1800)
        if rc in (0, 3010):
            log(f"已安裝：{mum.name}", "ok")
        else:
            failed += 1
            log(f"安裝失敗（結束碼 {rc}）：{mum.name}", "err")
    if gpedit.exists():
        rep.add("群組原則編輯器", "安裝完成，可以到「系統工具」開啟 gpedit.msc", "ok")
        rep.add("提醒", "家用版的部分原則選項不一定生效；若開不起來請重新開機後再試", "info")
        return rep.done("已安裝群組原則編輯器", "ok")
    rep.add("安裝結果", f"{failed} 個套件失敗，gpedit.msc 仍不存在，詳細輸出請看執行紀錄", "err")
    return rep.done("安裝群組原則編輯器失敗", "err")


PHOTO_VIEWER_EXTS = (".jpg", ".jpeg", ".jpe", ".jfif", ".png", ".bmp", ".dib", ".gif", ".tif", ".tiff", ".wdp", ".jxr")


def job_enable_photo_viewer(log):
    """把「Windows 相片檢視器」登錄成可選的預設程式（Win10 / Win11 內建的檔案還在，只是被隱藏）。"""
    rep = Report(log)
    dll = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Windows Photo Viewer" / "PhotoViewer.dll"
    if not dll.exists():
        rep.add("找不到相片檢視器", f"{dll} 不存在，這台電腦的 Windows 已經移除了舊版相片檢視器", "err")
        return rep.done("無法啟用舊版相片瀏覽器", "err")
    flags = winreg.KEY_WRITE | winreg.KEY_WOW64_64KEY
    cap = r"SOFTWARE\Microsoft\Windows Photo Viewer\Capabilities"
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, cap, 0, flags) as k:
        winreg.SetValueEx(k, "ApplicationDescription", 0, winreg.REG_SZ,
                          r"@%ProgramFiles%\Windows Photo Viewer\photoviewer.dll,-3069")
        winreg.SetValueEx(k, "ApplicationName", 0, winreg.REG_SZ,
                          r"@%ProgramFiles%\Windows Photo Viewer\photoviewer.dll,-3009")
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, cap + r"\FileAssociations", 0, flags) as k:
        for ext in PHOTO_VIEWER_EXTS:
            winreg.SetValueEx(k, ext, 0, winreg.REG_SZ, "PhotoViewer.FileAssoc.Tiff")
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\RegisteredApplications", 0, flags) as k:
        winreg.SetValueEx(k, "Windows Photo Viewer", 0, winreg.REG_SZ, cap)
    refresh_shell()
    rep.add("已登錄", f"Windows 相片檢視器已加入可選程式（{len(PHOTO_VIEWER_EXTS)} 種圖片格式）", "ok")
    rep.add("下一步", "對圖片按右鍵 → 開啟檔案 → 選擇其他應用程式 → 「Windows 相片檢視器」，"
                      "勾選「一律使用此應用程式」即可設為預設", "info")
    return rep.done("已啟用舊版相片瀏覽器", "ok")


def job_get_sid(log):
    """取得目前使用者與本機所有帳號的 SID，並推算電腦 SID。"""
    script = r"""
$ErrorActionPreference = 'Stop'
try {
  $me = [System.Security.Principal.WindowsIdentity]::GetCurrent()
  Write-Output ('ME|' + $me.Name + '|' + $me.User.Value)
  Get-CimInstance Win32_UserAccount -Filter "LocalAccount=True" | ForEach-Object {
    Write-Output ('USER|' + $_.Name + '|' + $_.SID + '|' + $_.Disabled)
  }
} catch { Write-Output ('ERR|' + $_.Exception.Message) }
"""
    rep = Report(log)
    log("查詢 SID…", "info")
    _, out = run_ps(script, log, echo=False)
    machine_sid = ""
    ok = False
    for line in out.splitlines():
        parts = line.strip().split("|")
        tag = parts[0]
        if tag == "ME" and len(parts) >= 3:
            rep.add("目前使用者", parts[1])
            rep.add("目前使用者 SID", parts[2], "ok")
            ok = True
        elif tag == "USER" and len(parts) >= 3:
            note = "（已停用）" if len(parts) > 3 and parts[3].lower() == "true" else ""
            rep.add(f"本機帳號 {parts[1]}", parts[2] + note)
            if not machine_sid and parts[2].startswith("S-1-5-21-"):
                machine_sid = parts[2].rsplit("-", 1)[0]
        elif tag == "ERR":
            rep.add("查詢失敗", parts[1] if len(parts) > 1 else line, "err")
    if machine_sid:
        rep.add("電腦 SID", machine_sid)
    if not ok:
        return rep.done("無法取得 SID", "err")
    return rep.done("已取得 SID（可用「複製結果」複製）", "ok")


def job_netplwiz_unlock(log):
    """netplwiz 的「使用者必須輸入使用者名稱和密碼」核取方塊：
    DevicePasswordLessBuildVersion 設為 1 時方塊才會打勾（可操作），之後就能取消勾選做自動登入。"""
    rep = Report(log)
    key = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\PasswordLess\Device"
    old = reg_get(winreg.HKEY_LOCAL_MACHINE, key, "DevicePasswordLessBuildVersion")
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, key, 0, winreg.KEY_WRITE | winreg.KEY_WOW64_64KEY) as k:
        winreg.SetValueEx(k, "DevicePasswordLessBuildVersion", 0, winreg.REG_DWORD, 1)
    rep.add("登錄設定", f"DevicePasswordLessBuildVersion：{'（原本沒有）' if old is None else old} → 1", "ok")
    try:
        subprocess.Popen([sys32("netplwiz.exe")])
        rep.add("netplwiz", "已開啟「使用者帳戶」視窗，可以取消勾選「使用者必須輸入使用者名稱和密碼」", "ok")
    except OSError as ex:
        rep.add("netplwiz", f"無法開啟：{ex}", "err")
        return rep.done("設定完成，但無法開啟 netplwiz", "warn")
    rep.add("提醒", "若仍看不到該選項，請到 設定 → 帳戶 → 登入選項，關閉「為了提高安全性，僅允許 Windows Hello 登入」", "info")
    return rep.done("已開啟 netplwiz 限制", "ok")


def job_touch_keyboard(log):
    """啟動觸控鍵盤（TabTip）：先寫入目前使用者的停靠與版面偏好，再啟動程式。"""
    rep = Report(log)
    key = r"Software\Microsoft\TabletTip\1.7"
    reg_set_dword(winreg.HKEY_CURRENT_USER, key, "EdgeTargetDockedState", 1)
    reg_set_dword(winreg.HKEY_CURRENT_USER, key, "KeyboardLayoutPreference", 1)
    rep.add("登錄設定", "EdgeTargetDockedState = 1、KeyboardLayoutPreference = 1（目前使用者）", "ok")
    common = os.environ.get("CommonProgramFiles", r"C:\Program Files\Common Files")
    tabtip = Path(common) / "microsoft shared" / "ink" / "TabTip.exe"
    if not tabtip.exists():
        rep.add("TabTip.exe", f"找不到 {tabtip}", "err")
        return rep.done("無法啟動觸控鍵盤", "err")
    try:
        subprocess.Popen([str(tabtip)], creationflags=NO_WINDOW)
        rep.add("觸控鍵盤", "已啟動；若沒有出現，請到 設定 → 時間與語言 → 輸入 → 觸控鍵盤，選擇「一律顯示」", "ok")
    except OSError as ex:
        rep.add("TabTip.exe", f"無法啟動：{ex}", "err")
        return rep.done("無法啟動觸控鍵盤", "err")
    return rep.done("已啟動觸控鍵盤", "ok")


# ---------------------------------------------------------------- Windows 更新
WU_KEY = r"SOFTWARE\Microsoft\WindowsUpdate\UX\Settings"
WU_PAUSE_END = ("PauseUpdatesExpiryTime", "PauseFeatureUpdatesEndTime", "PauseQualityUpdatesEndTime")
WU_PAUSE_START = ("PauseUpdatesStartTime", "PauseFeatureUpdatesStartTime", "PauseQualityUpdatesStartTime")


def wu_iso(dt):
    return dt.strftime("%Y-%m-%dT%H:%M:%SZ")


def job_wu_extend(log, target_date):
    """延長「暫停更新」的期限：放寬最大暫停天數，再把暫停起訖時間寫成指定日期。target_date 為 datetime.date。"""
    rep = Report(log)
    now = datetime.now(timezone.utc).replace(microsecond=0, tzinfo=None)
    end = datetime(target_date.year, target_date.month, target_date.day, 0, 0, 0)
    days = (end - now).days + 1
    if days < 1:
        rep.add("日期無效", "指定的日期必須晚於今天", "err")
        return rep.done("未變更 Windows 更新設定", "err")
    flags = winreg.KEY_WRITE | winreg.KEY_WOW64_64KEY
    with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, WU_KEY, 0, flags) as k:
        winreg.SetValueEx(k, "FlightSettingsMaxPauseDays", 0, winreg.REG_DWORD, days)
        for name in WU_PAUSE_START:
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, wu_iso(now))
        for name in WU_PAUSE_END:
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, wu_iso(end))
    rep.add("暫停到", f"{end:%Y-%m-%d}（約 {days} 天）", "ok")
    rep.add("最大暫停天數", f"FlightSettingsMaxPauseDays = {days}", "ok")
    rep.add("提醒", "可到 設定 → Windows Update 確認「暫停更新」的日期；若沒更新請重新開啟設定頁或重新開機", "info")
    return rep.done("已延長 Windows 更新期限", "ok")


def job_wu_reset(log):
    """移除上面寫入的暫停設定，恢復 Windows 預設行為。"""
    rep = Report(log)
    removed = 0
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, WU_KEY, 0, winreg.KEY_SET_VALUE | winreg.KEY_WOW64_64KEY) as k:
            for name in ("FlightSettingsMaxPauseDays",) + WU_PAUSE_START + WU_PAUSE_END:
                try:
                    winreg.DeleteValue(k, name)
                    removed += 1
                except FileNotFoundError:
                    pass
    except FileNotFoundError:
        pass
    rep.add("已移除", f"{removed} 項暫停設定", "ok" if removed else "info")
    return rep.done("已恢復 Windows 更新預設值", "ok")


SCANCODE_NAMES = {0xE05B: "左 Win 鍵", 0xE05C: "右 Win 鍵", 0x3A: "CapsLock", 0x1D: "左 Ctrl",
                  0x38: "左 Alt", 0xE05D: "選單鍵", 0x2A: "左 Shift", 0x36: "右 Shift"}


def parse_scancode_map(data: bytes):
    """解析 Scancode Map，回傳 [(原按鍵, 對應後的按鍵)]；對應後為 0 代表停用。"""
    if len(data) < 16:
        return []
    count = struct.unpack_from("<I", data, 8)[0]  # 包含結尾的空項目
    result = []
    for i in range(max(0, count - 1)):
        offset = 12 + 4 * i
        if offset + 4 > len(data):
            break
        new, old = struct.unpack_from("<HH", data, offset)
        result.append((old, new))
    return result


def job_winkey_check(log):
    """檢查鍵盤上的 Windows 鍵是否被原則或按鍵對應停用。"""
    rep = Report(log)
    log("檢查 Win 鍵是否被停用…", "info")
    worst = "ok"
    policy = r"Software\Microsoft\Windows\CurrentVersion\Policies\Explorer"
    for root, label in ((winreg.HKEY_LOCAL_MACHINE, "原則（所有使用者）"), (winreg.HKEY_CURRENT_USER, "原則（目前使用者）")):
        if reg_get(root, policy, "NoWinKeys", 0) == 1:
            rep.add(label, "NoWinKeys = 1，Win 鍵組合鍵已被停用", "err")
            worst = "err"
        else:
            rep.add(label, "沒有停用 Win 鍵", "ok")
    data = reg_get(winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\Keyboard Layout", "Scancode Map")
    if data:
        for old, new in parse_scancode_map(bytes(data)):
            old_name = SCANCODE_NAMES.get(old, f"0x{old:04X}")
            new_name = SCANCODE_NAMES.get(new, f"0x{new:04X}")
            if old in (0xE05B, 0xE05C):
                if new == 0:
                    rep.add("按鍵對應", f"{old_name} 已被停用（Scancode Map）", "err")
                    worst = "err"
                else:
                    rep.add("按鍵對應", f"{old_name} 被重新對應為 {new_name}", "warn")
                    worst = worst if worst == "err" else "warn"
            else:
                rep.add("其他按鍵對應", f"{old_name} → {'停用' if new == 0 else new_name}")
    else:
        rep.add("按鍵對應", "沒有自訂的按鍵對應（Scancode Map）", "ok")
    if worst == "ok":
        rep.add("建議", "系統層面沒有問題；若按了仍沒反應，請檢查鍵盤本身的「Win 鎖定」或 Fn 組合鍵")
        return rep.done("Win 鍵沒有被系統停用", "ok")
    rep.add("提醒", "修改相關設定後，需要登出或重新開機才會生效")
    return rep.done("發現 Win 鍵被停用或重新對應", worst)


# ============================================================================
# 背景執行緒
# ============================================================================
class Worker(QThread):
    """在背景執行一項工作。回傳值存在 self.value，由主視窗在工作結束後（回到主執行緒）取用。"""
    message = pyqtSignal(str, str)   # (訊息, 等級)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn
        self.value = None
        self.counts = Counter()

    def run(self):
        def log(msg, level="info"):
            self.counts[level] += 1
            self.message.emit(msg, level)

        try:
            self.value = self.fn(log)
        except Exception as ex:  # 任何未預期的錯誤都轉成紀錄，不讓程式崩潰
            log(f"發生未預期的錯誤：{ex}", "err")
            log(traceback.format_exc().strip(), "cmd")
            self.value = None


# ============================================================================
# 共用 UI 元件
# ============================================================================
_ICON_FONT = None


def icon_font_family() -> str:
    global _ICON_FONT
    if _ICON_FONT is None:
        families = set(QFontDatabase.families())
        _ICON_FONT = next((f for f in ("Segoe Fluent Icons", "Segoe MDL2 Assets") if f in families), "")
    return _ICON_FONT


def glyph_icon(char: str, color: str, on_color=None, size=20) -> QIcon:
    """用 Windows 內建的圖示字型畫圖示。on_color 是按鈕被選取（checked）時的顏色。"""
    icon = QIcon()
    family = icon_font_family()
    if not family:
        return icon

    def render(color_):
        pm = QPixmap(size * 2, size * 2)
        pm.setDevicePixelRatio(2)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
        font = QFont(family)
        font.setPixelSize(size - 2)
        p.setFont(font)
        p.setPen(QColor(color_))
        p.drawText(0, 0, size, size, Qt.AlignmentFlag.AlignCenter, char)
        p.end()
        return pm

    icon.addPixmap(render(color), QIcon.Mode.Normal, QIcon.State.Off)
    icon.addPixmap(render(on_color or color), QIcon.Mode.Normal, QIcon.State.On)
    return icon


class HoverIconButton(QPushButton):
    """滑鼠移上去時換成另一個圖示。QSS 沒辦法改圖示顏色，所以改用進出事件切換。"""

    def __init__(self, text="", name=None, slot=None, tip=None):
        super().__init__(text)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        if name:
            self.setObjectName(name)
        if slot:
            self.clicked.connect(slot)
        if tip:
            self.setToolTip(tip)
        self._normal = QIcon()
        self._hover = QIcon()

    def set_icons(self, normal: QIcon, hover: QIcon):
        self._normal, self._hover = normal, hover
        self.setIcon(hover if self.underMouse() else normal)

    def enterEvent(self, event):
        self.setIcon(self._hover)
        super().enterEvent(event)

    def leaveEvent(self, event):
        self.setIcon(self._normal)
        super().leaveEvent(event)


def make_button(text, name=None, slot=None, tip=None):
    b = QPushButton(text)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    b.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    if name:
        b.setObjectName(name)
    if slot:
        b.clicked.connect(slot)
    if tip:
        b.setToolTip(tip)
    return b


def make_hint(text):
    label = QLabel(text)
    label.setObjectName("hint")
    label.setWordWrap(True)
    return label


def make_card(title=None, sub=None):
    frame = QFrame()
    frame.setObjectName("card")
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(20, 16, 20, 16)
    lay.setSpacing(12)
    if title:
        t = QLabel(title)
        t.setObjectName("cardtitle")
        lay.addWidget(t)
    if sub:
        lay.addWidget(make_hint(sub))
    return frame, lay


def make_page(title, desc):
    """每個頁面外面包一層捲動區，視窗縮小時也不會被截掉。"""
    scroll = QScrollArea()
    scroll.setWidgetResizable(True)
    scroll.setFrameShape(QFrame.Shape.NoFrame)
    page = QWidget()
    page.setObjectName("page")
    lay = QVBoxLayout(page)
    lay.setContentsMargins(28, 24, 28, 16)
    lay.setSpacing(14)
    t = QLabel(title)
    t.setObjectName("title")
    d = QLabel(desc)
    d.setObjectName("desc")
    d.setWordWrap(True)
    lay.addWidget(t)
    lay.addWidget(d)
    scroll.setWidget(page)
    return scroll, lay


class FlowGrid(QWidget):
    """會依寬度自動換欄的格狀容器：視窗寬就多欄並排，視窗窄就自動變成單欄往下排。"""

    def __init__(self, min_col=300, spacing=12, uniform=False):
        super().__init__()
        self.uniform = uniform   # True：欄數只看寬度，項目少也維持同樣的欄寬（各區塊卡片大小一致）
        self.min_col = min_col
        self.spacing = spacing
        self.items = []
        self.cols = 0
        self.grid = QGridLayout(self)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setSpacing(spacing)
        self.grid.setAlignment(Qt.AlignmentFlag.AlignTop)

    def add(self, widget):
        widget.setSizePolicy(QSizePolicy.Policy.Expanding, widget.sizePolicy().verticalPolicy())
        self.items.append(widget)
        self.relayout(force=True)

    def minimumSizeHint(self):
        # 最小寬度只要容得下「一欄」。不這樣寫的話，目前的欄數會撐住視窗寬度，窄視窗就沒辦法重新換行。
        return QSize(self.min_col, super().minimumSizeHint().height())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.relayout()

    def relayout(self, force=False):
        width = self.width()
        fit = (width + self.spacing) // (self.min_col + self.spacing)
        cols = max(1, fit if self.uniform else min(len(self.items), fit)) if width > 1 else 1
        if cols == self.cols and not force:
            return
        self.cols = cols
        while self.grid.count():
            self.grid.takeAt(0)
        for i, w in enumerate(self.items):
            self.grid.addWidget(w, i // cols, i % cols)
        for c in range(max(12, cols)):
            self.grid.setColumnStretch(c, 1 if c < cols else 0)


class CheckTile(QFrame):
    """整塊都可以點的勾選方塊：標題在上，說明文字在下。"""

    def __init__(self, title, sub=None):
        super().__init__()
        self.setObjectName("tile")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(2)
        self.box = QCheckBox(title)
        lay.addWidget(self.box)
        if sub:
            hint = make_hint(sub)
            hint.setContentsMargins(30, 0, 0, 0)
            lay.addWidget(hint)

    def mousePressEvent(self, event):
        self.box.toggle()


class DropLineEdit(QLineEdit):
    """可以把資料夾直接拖進來的輸入框。"""

    def __init__(self, placeholder=""):
        super().__init__()
        self.setPlaceholderText(placeholder)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        urls = e.mimeData().urls()
        if urls:
            p = Path(urls[0].toLocalFile())
            self.setText(str(p if p.is_dir() else p.parent))


CURRENT_THEME = "light"   # 目前套用的主題；對話框建立時用它決定顏色


class TitleBar(QWidget):
    """自訂標題列：拖曳可以移動視窗、雙擊可以最大化，右側是最小化 / 最大化 / 關閉。"""
    HEIGHT = 44

    def __init__(self, window, title, dialog=False, minimize=True, maximize=True):
        super().__init__()
        self.win = window
        self.can_max = maximize
        self._maximized = False
        self._pal = PALETTES["light"]
        self.setObjectName("dlgtitlebar" if dialog else "titlebar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)   # 一般 QWidget 要加這個，QSS 底色才會生效
        self.setFixedHeight(self.HEIGHT)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(16, 0, 0, 0)
        lay.setSpacing(10)
        logo = load_app_icon()
        if logo:
            icon = QLabel()
            icon.setPixmap(logo.pixmap(22, 22))
            lay.addWidget(icon)
        self.title_label = QLabel(title)
        self.title_label.setObjectName("wintitle")
        lay.addWidget(self.title_label)
        self.left_box = QHBoxLayout()           # 標題右邊，給主視窗放狀態標籤
        self.left_box.setSpacing(8)
        lay.addLayout(self.left_box)
        lay.addStretch(1)
        self.right_box = QHBoxLayout()          # 視窗按鈕左邊，給主視窗放主題切換
        self.right_box.setSpacing(8)
        self.right_box.setContentsMargins(0, 0, 8, 0)
        lay.addLayout(self.right_box)

        self.min_btn = HoverIconButton("", "winbtn", window.showMinimized, "最小化")
        self.max_btn = HoverIconButton("", "winbtn", window.toggle_maximize, "最大化")
        self.close_btn = HoverIconButton("", "winbtn_close", window.close, "關閉")
        for btn, show in ((self.min_btn, minimize), (self.max_btn, maximize), (self.close_btn, True)):
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            lay.addWidget(btn)          # 先放進版面（有了父視窗）再決定顯示與否；
            btn.setVisible(show)        # 沒有父視窗時 setVisible(True) 會讓按鈕變成獨立的小視窗閃一下
        self.set_maximized(False)

    def add_left(self, widget):
        self.left_box.addWidget(widget)

    def add_right(self, widget):
        self.right_box.addWidget(widget)

    def apply_theme(self, pal):
        self._pal = pal
        self._refresh_icons()

    def _refresh_icons(self):
        pal = self._pal
        if not icon_font_family():
            self.min_btn.setText("—")
            self.max_btn.setText("❐" if self._maximized else "☐")
            self.close_btn.setText("✕")
            return
        same = lambda ch, color: (glyph_icon(ch, color, size=16), glyph_icon(ch, color, size=16))
        self.min_btn.set_icons(*same("\uE921", pal["text"]))
        self.max_btn.set_icons(*same("\uE923" if self._maximized else "\uE922", pal["text"]))
        self.close_btn.set_icons(glyph_icon("\uE8BB", pal["text"], size=16), glyph_icon("\uE8BB", "#FFFFFF", size=16))

    def set_maximized(self, maximized):
        """最大化時視窗貼齊螢幕，所以四個角不再需要圓角。"""
        self._maximized = maximized
        r = 0 if maximized else 9
        self.max_btn.setToolTip("還原" if maximized else "最大化")
        self.close_btn.setStyleSheet(f"QPushButton#winbtn_close {{ border-top-right-radius: {r}px; }}")
        if self.objectName() == "titlebar":
            self.setStyleSheet(f"QWidget#titlebar {{ border-top-left-radius: {r}px; border-top-right-radius: {r}px; }}")
        self._refresh_icons()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and self.win.windowHandle():
            self.win.windowHandle().startSystemMove()   # 交給系統處理拖曳，視窗貼靠與還原動畫都會正常
            event.accept()
        else:
            super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and self.can_max:
            self.win.toggle_maximize()
        else:
            super().mouseDoubleClickEvent(event)


class FrameMixin:
    """把視窗改成自訂外框。
    結構：最外層是一圈透明邊距（畫陰影，同時也是拖曳縮放的感應區），裡面是圓角的視窗框，
    視窗框最上面是自訂標題列，其餘是內容。"""
    SHADOW = 10
    RADIUS = 10

    def setup_frame(self, host, title, *, dialog=False, resizable=True, minimize=True, maximize=True):
        flags = Qt.WindowType.FramelessWindowHint | Qt.WindowType.WindowSystemMenuHint
        if minimize:
            flags |= Qt.WindowType.WindowMinimizeButtonHint
        if maximize:
            flags |= Qt.WindowType.WindowMaximizeButtonHint
        self.setWindowFlags(self.windowFlags() | flags)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setMouseTracking(True)
        host.setMouseTracking(True)
        self._resizable = resizable

        m = self.SHADOW
        self._margin_layout = QVBoxLayout(host)
        self._margin_layout.setContentsMargins(m, m, m, m)
        self._margin_layout.setSpacing(0)
        self._frame = QFrame()
        self._frame.setObjectName("dlgframe" if dialog else "winframe")
        frame_layout = QVBoxLayout(self._frame)
        frame_layout.setContentsMargins(0, 0, 0, 0)
        frame_layout.setSpacing(0)
        self.title_bar = TitleBar(self, title, dialog, minimize, maximize)
        frame_layout.addWidget(self.title_bar)
        body = QWidget()
        frame_layout.addWidget(body, 1)
        self._margin_layout.addWidget(self._frame)
        return body

    # ---- 最大化 / 還原
    def toggle_maximize(self):
        self.showNormal() if self.isMaximized() else self.showMaximized()

    def refresh_frame_state(self):
        maximized = self.isMaximized()
        m = 0 if maximized else self.SHADOW
        self._margin_layout.setContentsMargins(m, m, m, m)
        r = 0 if maximized else self.RADIUS
        name = self._frame.objectName()
        self._frame.setStyleSheet(f"QFrame#{name} {{ border-radius: {r}px; {'border: none;' if maximized else ''} }}")
        self.title_bar.set_maximized(maximized)
        self.on_frame_state(maximized)
        self.update()

    def on_frame_state(self, maximized):
        """子類別可以覆寫，用來調整自己貼著視窗角落的元件圓角。"""

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.Type.WindowStateChange:
            state = self.windowState()
            if state & Qt.WindowState.WindowMinimized:
                # 記住最小化之前是不是最大化
                self._max_before_min = bool(event.oldState() & Qt.WindowState.WindowMaximized) or self.isMaximized()
            elif event.oldState() & Qt.WindowState.WindowMinimized:
                restore_max = getattr(self, "_max_before_min", False)
                self._max_before_min = False
                if restore_max and not (state & Qt.WindowState.WindowMaximized):
                    QTimer.singleShot(0, self.showMaximized)   # 從工作列還原時回到最大化
            self.refresh_frame_state()

    # ---- 陰影（用幾圈逐漸變淡的圓角線畫出來，比圖形特效效能好很多）
    def paintEvent(self, event):
        if self.isMaximized() or self.isFullScreen():
            super().paintEvent(event)
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        m = self.SHADOW
        for i in range(m):                       # i = 0 是最外圈
            # 最外圈也保留一點點透明度：完全透明的像素會讓滑鼠點擊穿透到後面的視窗，縮放感應區就失效了
            alpha = int(3 + 42 * (i / m) ** 2.2)
            painter.setPen(QPen(QColor(0, 0, 0, alpha), 1))
            rect = QRectF(self.rect()).adjusted(i + 0.5, i + 0.5, -i - 0.5, -i - 0.5)
            radius = self.RADIUS + (m - i)
            painter.drawRoundedRect(rect, radius, radius)
        painter.end()

    # ---- 從視窗邊緣拖曳縮放
    def _edges_at(self, pos):
        edges = Qt.Edge(0)
        if not self._resizable or self.isMaximized():
            return edges
        m = self.SHADOW + 2
        if pos.x() < m:
            edges |= Qt.Edge.LeftEdge
        elif pos.x() >= self.width() - m:
            edges |= Qt.Edge.RightEdge
        if pos.y() < m:
            edges |= Qt.Edge.TopEdge
        elif pos.y() >= self.height() - m:
            edges |= Qt.Edge.BottomEdge
        return edges

    @staticmethod
    def _edge_cursor(edges):
        left, right = Qt.Edge.LeftEdge, Qt.Edge.RightEdge
        top, bottom = Qt.Edge.TopEdge, Qt.Edge.BottomEdge
        if edges in (left | top, right | bottom):
            return Qt.CursorShape.SizeFDiagCursor
        if edges in (left | bottom, right | top):
            return Qt.CursorShape.SizeBDiagCursor
        if edges in (left, right):
            return Qt.CursorShape.SizeHorCursor
        return Qt.CursorShape.SizeVerCursor

    def mouseMoveEvent(self, event):
        edges = self._edges_at(event.position().toPoint())
        if edges:
            self.setCursor(self._edge_cursor(edges))
        else:
            self.unsetCursor()
        super().mouseMoveEvent(event)

    def mousePressEvent(self, event):
        edges = self._edges_at(event.position().toPoint())
        if event.button() == Qt.MouseButton.LeftButton and edges and self.windowHandle():
            self.windowHandle().startSystemResize(edges)
            event.accept()
            return
        super().mousePressEvent(event)

    def leaveEvent(self, event):
        self.unsetCursor()
        super().leaveEvent(event)


class FramelessDialog(FrameMixin, QDialog):
    """所有對話框共用的自訂外框：標題列只有關閉按鈕，內容請加到 self.body。"""

    def __init__(self, parent, title, width=480):
        super().__init__(parent)
        self.setWindowTitle(title)
        content = self.setup_frame(self, title, dialog=True, resizable=False, minimize=False, maximize=False)
        self.setMinimumWidth(width + 2 * self.SHADOW)
        self.body = QVBoxLayout(content)
        self.body.setContentsMargins(26, 8, 26, 22)
        self.body.setSpacing(16)
        self.title_bar.apply_theme(PALETTES[CURRENT_THEME])


MESSAGE_ICONS = {
    QMessageBox.Icon.Information: ("\uE946", "info"),
    QMessageBox.Icon.Question: ("\uE897", "info"),
    QMessageBox.Icon.Warning: ("\uE7BA", "warn"),
    QMessageBox.Icon.Critical: ("\uE783", "err"),
}


def _frameless_exec(self):
    """先把視窗設為全透明並預先排好版，等第一次繪製完成再顯示，避免閃出空白外框。"""
    self.setWindowOpacity(0.0)
    self.ensurePolished()
    if self.layout():
        self.layout().activate()
    # 先把最終大小與位置算好再顯示，否則視窗會先以預設的小尺寸出現、再被拉到正確大小
    width = max(self.minimumWidth(), self.sizeHint().width())
    lay = self.layout()
    height = max(self.minimumHeight(), lay.totalHeightForWidth(width) if lay and lay.hasHeightForWidth()
                 else self.sizeHint().height())
    height = max(height, self.sizeHint().height())
    self.resize(width, height)
    parent = self.parentWidget()
    area = parent.frameGeometry() if parent and parent.isVisible() else \
        (self.screen() or QApplication.primaryScreen()).availableGeometry()
    self.move(area.center().x() - width // 2, area.center().y() - height // 2)
    self.setWindowModality(Qt.WindowModality.ApplicationModal)
    dwm_set = None
    if sys.platform == "win32":
        try:
            import ctypes
            dwm_set = ctypes.windll.dwmapi.DwmSetWindowAttribute
            hwnd = int(self.winId())        # 先建立（尚未顯示的）原生視窗
            one, zero = ctypes.c_int(1), ctypes.c_int(0)
            dwm_set(hwnd, 3, ctypes.byref(one), 4)    # 關掉視窗淡入動畫
            dwm_set(hwnd, 13, ctypes.byref(one), 4)   # DWM 隱藏：視窗在畫好之前完全不會出現在畫面上
        except Exception:
            dwm_set = None
    self.show()                       # 隱藏狀態下先真正顯示並繪製一次
    QApplication.processEvents()
    self.repaint()
    QApplication.processEvents()
    if dwm_set:
        try:
            dwm_set(hwnd, 13, ctypes.byref(zero), 4)  # 畫好了，一次顯示完整的視窗
        except Exception:
            pass
    self.setWindowOpacity(1.0)
    return QDialog.exec(self)


FramelessDialog.exec = _frameless_exec


class MessageDialog(FramelessDialog):
    """提示 / 確認對話框：左邊依等級上色的圖示，右邊是訊息，下面是按鈕。"""

    def __init__(self, parent, title, text, icon, ask, buttons=None):
        """buttons：自訂按鈕 [(文字, 樣式名稱或 None, 回傳值)]，最右邊的是預設按鈕；回傳值 0 等同關閉。"""
        super().__init__(parent, title, width=460)
        pal = PALETTES[CURRENT_THEME]
        glyph, level = MESSAGE_ICONS.get(icon, MESSAGE_ICONS[QMessageBox.Icon.Information])
        fg, bg = LEVEL_COLORS[CURRENT_THEME][level]
        self.body.setContentsMargins(0, 0, 0, 0)
        self.body.setSpacing(0)

        # ---- 內容：左邊圓形圖示，右邊「第一行當標題、其餘當說明」
        content = QWidget()
        row = QHBoxLayout(content)
        row.setContentsMargins(28, 10, 28, 26)
        row.setSpacing(18)
        badge = QLabel(glyph if icon_font_family() else "!")
        badge.setFixedSize(52, 52)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        family = icon_font_family() or "Microsoft JhengHei UI"
        badge.setStyleSheet(f"font-family:'{family}'; font-size:24px; color:{fg}; background:{bg}; border-radius:26px;")
        lead, _, rest = text.partition("\n")
        texts = QVBoxLayout()
        texts.setSpacing(8)
        lead_label = QLabel(lead)
        lead_label.setWordWrap(True)
        lead_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lead_label.setStyleSheet("font-size:16px; font-weight:600;")
        texts.addWidget(lead_label)
        if rest.strip():
            detail = QLabel(rest.strip())
            detail.setWordWrap(True)
            detail.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            detail.setStyleSheet(f"font-size:13px; color:{pal['muted']};")
            texts.addWidget(detail)
        texts.addStretch(1)
        row.addWidget(badge, 0, Qt.AlignmentFlag.AlignTop)
        row.addLayout(texts, 1)
        self.body.addWidget(content, 1)

        # ---- 底部按鈕列：淡色底、上方一條分隔線，按鈕靠右
        footer = QFrame()
        footer.setObjectName("dlgfooter")
        bar = QHBoxLayout(footer)
        bar.setContentsMargins(24, 14, 24, 14)
        bar.setSpacing(10)
        bar.addStretch()
        if buttons is None:
            buttons = ([("取消", None, 0)] if ask else []) + [("確定", "primary", 1)]
        default_btn = None
        for text_, style, code in buttons:
            btn = make_button(text_, style, (lambda _=False, c=code: self.done(c)))
            btn.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            bar.addWidget(btn)
            default_btn = btn
        default_btn.setDefault(True)
        self.body.addWidget(footer)
        default_btn.setFocus()


def apply_app_style(theme):
    """設定全域主題（樣式表）。主視窗建立之前也要能用，例如啟動時的權限提示視窗。"""
    global CURRENT_THEME
    CURRENT_THEME = theme
    pal = PALETTES[theme]
    assets = make_assets(pal)
    assets["iconfont"] = icon_font_family() or "Segoe UI Symbol"
    QApplication.instance().setStyleSheet(QSS.substitute(**pal, **assets))
    return pal


def message_box(parent, title, text, icon=QMessageBox.Icon.Information, ask=False):
    """顯示自訂外框的提示視窗；ask=True 時有「取消」，回傳使用者是否按了「確定」。
    文字的第一行會當成標題顯示，後面的行是較小的說明文字。"""
    return MessageDialog(parent, title, text, icon, ask).exec() == 1


class EntryDialog(FramelessDialog):
    def __init__(self, parent, name="", url="", title="新增網址"):
        super().__init__(parent, title, width=500)
        self.e_name = QLineEdit(name)
        self.e_url = QLineEdit(url)
        self.e_name.setPlaceholderText("例如：公司入口網站")
        self.e_url.setPlaceholderText("例如：https://example.com（沒寫 https:// 會自動補上）")
        form = QFormLayout()
        form.setVerticalSpacing(12)
        form.setHorizontalSpacing(18)
        form.addRow("名稱", self.e_name)
        form.addRow("網址", self.e_url)
        self.body.addLayout(form)
        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(make_button("取消", slot=self.reject))
        save = make_button("儲存", "primary", self._validate)
        save.setDefault(True)
        row.addWidget(save)
        self.body.addLayout(row)
        self.e_name.setFocus()

    def _validate(self):
        if not self.e_name.text().strip() or not self.e_url.text().strip():
            message_box(self, "資料不完整", "名稱與網址都要填寫。", QMessageBox.Icon.Warning)
            return
        self.accept()

    def values(self):
        return self.e_name.text().strip(), normalize_url(self.e_url.text())


class ReportDialog(FramelessDialog):
    """檢測結果的彈出視窗：最上面是總結，下面逐項列出，每項依等級上色。
    寬度依內容最長的一行決定，高度依內容決定；內容太多才出現捲軸。"""

    def __init__(self, parent, title, headline, level, rows, theme):
        super().__init__(parent, title, width=520)
        self.rows = rows
        self.headline = headline
        colors = STATUS_COLORS[theme]
        dot = "●" if level != "info" else "○"
        screen = (self.screen() or QApplication.primaryScreen()).availableGeometry()

        # ---- 先量好文字，決定欄寬與視窗寬度
        fm = QFontMetrics(self.font())
        name_w = min(170, max([fm.horizontalAdvance(label) for label, _, _ in rows] + [60]) + 8)
        value_w = max([fm.horizontalAdvance(line) for _, v, _ in rows for line in (v.splitlines() or [""])] + [100])
        badge_w, gap, tile_pad, outer_pad = 46, 14, 36, 52 + 4
        wanted = badge_w + name_w + value_w + 2 * gap + tile_pad + outer_pad + 18
        total_w = max(560, min(wanted + 2 * self.SHADOW, 960, int(screen.width() * 0.85)))
        self.setFixedWidth(total_w)
        inner_w = total_w - 2 * self.SHADOW - 52 - 4        # 捲動區內可用寬度

        head = QLabel(f'<span style="color:{colors[level]};font-size:21px;font-weight:700;">'
                      f'{dot}&nbsp;{html.escape(headline)}</span>')
        head.setWordWrap(True)
        self.body.addWidget(head)

        tile = QFrame()
        tile.setObjectName("reporttile")
        grid = QGridLayout(tile)
        grid.setContentsMargins(18, 14, 18, 14)
        grid.setHorizontalSpacing(gap)
        grid.setVerticalSpacing(11)
        grid.setColumnStretch(2, 1)
        for i, (label, value, lv) in enumerate(rows):
            fg, bg = LEVEL_COLORS[theme][lv]
            badge = QLabel(LEVEL_LABEL[lv])
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            badge.setFixedWidth(badge_w)
            badge.setStyleSheet(f"background:{bg};color:{fg};border-radius:4px;padding:1px 0;"
                                f"font-size:12px;font-weight:600;")
            name = QLabel(label)
            name.setObjectName("fieldlabel")
            name.setWordWrap(True)
            name.setFixedWidth(name_w)
            val = QLabel(value)
            val.setWordWrap(True)
            val.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            if lv in ("err", "warn"):
                val.setStyleSheet(f"font-weight:600;color:{colors[lv]};")
            grid.addWidget(badge, i, 0, Qt.AlignmentFlag.AlignTop)
            grid.addWidget(name, i, 1, Qt.AlignmentFlag.AlignTop)
            grid.addWidget(val, i, 2, Qt.AlignmentFlag.AlignTop)

        # 外面多包一層留 2px 的邊，卡片的邊框才不會被捲動區裁掉
        wrap = QWidget()
        wrap.setObjectName("reportwrap")
        wl = QVBoxLayout(wrap)
        wl.setContentsMargins(2, 2, 2, 2)
        wl.addWidget(tile)
        wl.addStretch(1)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(wrap)
        scroll.viewport().setAutoFillBackground(False)
        scroll.setStyleSheet("QScrollArea { background: transparent; border: none; }")
        max_h = max(160, int(screen.height() * 0.8) - 260)
        content_h = grid.totalHeightForWidth(inner_w - 4) + 4 if grid.hasHeightForWidth() else tile.sizeHint().height() + 4
        scroll.setFixedHeight(min(content_h, max_h))
        self.body.addWidget(scroll)

        row = QHBoxLayout()
        row.addWidget(make_button("複製結果", slot=self.copy_text))
        row.addStretch()
        close = make_button("關閉", "primary", self.accept)
        close.setDefault(True)
        row.addWidget(close)
        self.body.addLayout(row)

    def copy_text(self):
        lines = [self.headline] + [f"{label}：{value}" for label, value, _ in self.rows]
        QApplication.clipboard().setText("\n".join(lines))


# ============================================================================
# 紀錄面板（依等級上色，可篩選）
# ============================================================================
class LogPanel(QWidget):
    FILTERS = ["全部訊息", "隱藏命令輸出", "只看警告與失敗"]
    MAX_ENTRIES = 3000
    HEADER_HEIGHT = 46
    fold_requested = pyqtSignal()      # 使用者點了收合 / 展開

    def __init__(self):
        super().__init__()
        self.entries = []
        self.theme = "light"
        self.status_text, self.status_level = "就緒", "info"
        self.collapsed = False
        self.unread, self.unread_level = 0, "info"

        header = QWidget()
        header.setObjectName("logheader")
        header.setFixedHeight(self.HEADER_HEIGHT)
        header.setCursor(Qt.CursorShape.PointingHandCursor)
        header.mousePressEvent = lambda e: self.fold_requested.emit() if e.button() == Qt.MouseButton.LeftButton else None
        hl = QHBoxLayout(header)
        hl.setContentsMargins(12, 0, 16, 0)
        hl.setSpacing(8)
        self.fold_btn = HoverIconButton("", "foldbtn", self.fold_requested.emit, "收合 / 展開執行紀錄")
        self.fold_btn.setIconSize(QSize(16, 16))
        self.fold_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        title = QLabel("執行紀錄")
        title.setObjectName("cardtitle")
        self.status = QLabel()
        self.hint = QLabel()
        self.hint.setObjectName("foldhint")
        self.hint.hide()
        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setTextVisible(False)
        self.progress.setFixedWidth(110)
        self.progress.hide()
        self.filter = QComboBox()
        self.filter.setObjectName("logcombo")
        self.filter.addItems(self.FILTERS)
        self.filter.setFixedHeight(30)
        self.filter.currentIndexChanged.connect(self.render_all)
        self.copy_btn = HoverIconButton("複製", "logbtn", self.copy_all, "複製全部紀錄到剪貼簿")
        self.clear_btn = HoverIconButton("清除", "logbtn_danger", self.clear, "清除畫面上的紀錄")
        for b in (self.copy_btn, self.clear_btn):
            b.setIconSize(QSize(16, 16))
            b.setFixedHeight(30)
        hl.addWidget(self.fold_btn)
        hl.addWidget(title)
        hl.addSpacing(10)
        hl.addWidget(self.status, 1)
        hl.addWidget(self.hint)
        hl.addWidget(self.progress)
        hl.addWidget(self.filter)
        hl.addWidget(self.copy_btn)
        hl.addWidget(self.clear_btn)

        self.view = QTextEdit()
        self.view.setObjectName("log")
        self.view.setReadOnly(True)
        self.view.setMinimumHeight(1)   # 0 會被當成「沒設定」而改用預設最小高度，所以用 1

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(header)
        lay.addWidget(self.view, 1)
        self.setMinimumHeight(self.HEADER_HEIGHT + 1)   # 最矮只能拉到剩標題列，內容區可以完全收起來
        self.set_status(self.status_text, self.status_level)
        self.set_collapsed(False)

    def set_collapsed(self, collapsed):
        self.collapsed = collapsed
        if not collapsed:
            self.unread, self.unread_level = 0, "info"
        for w in (self.filter, self.copy_btn, self.clear_btn):
            w.setVisible(not collapsed)
        self._refresh_fold()

    def _refresh_fold(self):
        pal = PALETTES[self.theme]
        if icon_font_family():
            glyph = "\uE70E" if self.collapsed else "\uE70D"      # 收起時顯示向上箭頭，展開時顯示向下箭頭
            self.fold_btn.set_icons(glyph_icon(glyph, pal["muted"], size=16), glyph_icon(glyph, pal["text"], size=16))
        else:
            self.fold_btn.setText("▲" if self.collapsed else "▼")
        self.fold_btn.setToolTip("展開執行紀錄" if self.collapsed else "收合執行紀錄")
        color = {"err": pal["danger"], "warn": pal["warn"]}.get(self.unread_level, pal["primary"])
        self.hint.setVisible(self.collapsed and self.unread > 0)
        self.hint.setText(f"{self.unread} 則新訊息")
        self.hint.setStyleSheet(f"color:{color};")

    def set_theme(self, theme):
        self.theme = theme
        pal = PALETTES[theme]
        self.copy_btn.set_icons(glyph_icon("\uE8C8", pal["muted"], size=16),
                                glyph_icon("\uE8C8", pal["text"], size=16))
        self.clear_btn.set_icons(glyph_icon("\uE74D", pal["muted"], size=16),
                                 glyph_icon("\uE74D", pal["danger"], size=16))
        self._refresh_fold()
        self.render_all()
        self.set_status(self.status_text, self.status_level)

    def _visible(self, level):
        mode = self.filter.currentIndex()
        if mode == 1:
            return level != "cmd"
        if mode == 2:
            return level in ("warn", "err")
        return True

    def _format(self, entry):
        stamp, level, msg = entry
        fg, bg = LEVEL_COLORS[self.theme][level]
        pal = PALETTES[self.theme]
        stripped = msg.lstrip(" ")
        body = "&nbsp;" * (len(msg) - len(stripped)) + html.escape(stripped)
        body_color = pal["muted"] if level == "cmd" else pal["text"]
        weight = "600" if level in ("err", "warn") else "400"
        return (f'<div style="margin:3px 0;">'
                f'<span style="color:{pal["muted"]};">{stamp}</span>&nbsp;&nbsp;'
                f'<span style="background-color:{bg};color:{fg};font-weight:600;">&nbsp;{LEVEL_LABEL[level]}&nbsp;</span>'
                f'&nbsp;&nbsp;<span style="color:{body_color};font-weight:{weight};">{body}</span></div>')

    def add(self, msg, level="info"):
        entry = (datetime.now().strftime("%H:%M:%S"), level, msg)
        self.entries.append(entry)
        if len(self.entries) > self.MAX_ENTRIES:
            del self.entries[:200]
        if self.collapsed:       # 收起來時累計新訊息數，讓使用者知道有東西可以看
            self.unread += 1
            if level == "err" or (level == "warn" and self.unread_level != "err"):
                self.unread_level = level
            self._refresh_fold()
        if self._visible(level):
            self.view.append(self._format(entry))
            bar = self.view.verticalScrollBar()
            bar.setValue(bar.maximum())

    def render_all(self):
        self.view.setHtml("".join(self._format(e) for e in self.entries if self._visible(e[1])))
        bar = self.view.verticalScrollBar()
        bar.setValue(bar.maximum())

    def clear(self):
        self.entries.clear()
        self.view.clear()

    def copy_all(self):
        text = "\n".join(f"{t} [{LEVEL_LABEL[l]}] {m}" for t, l, m in self.entries)
        QApplication.clipboard().setText(text)
        self.set_status("紀錄已複製到剪貼簿", "info")

    def set_status(self, text, level="info"):
        self.status_text, self.status_level = text, level
        color = STATUS_COLORS[self.theme][level]
        dot = "●" if level != "info" else "○"
        self.status.setText(f'<span style="color:{color};font-weight:600;">{dot}&nbsp;{html.escape(text)}</span>')

    def set_busy(self, busy):
        self.progress.setVisible(busy)


# ============================================================================
# 主視窗
# ============================================================================
class DatePicker(QFrame):
    """自製月曆：整個月份直接攤開，每個日期都是按鈕（有 hover 與選取色），年月用下拉選單切換。"""
    dateChanged = pyqtSignal(QDate)

    def __init__(self, date, min_date, years=120):
        super().__init__()
        self.setObjectName("datepicker")
        self._min = min_date
        self._date = date
        self._view = QDate(date.year(), date.month(), 1)
        self._syncing = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 16)
        lay.setSpacing(10)

        head = QHBoxLayout()
        head.setSpacing(8)
        self.prev = QPushButton("\u2039")
        self.next = QPushButton("\u203A")
        for b, step in ((self.prev, -1), (self.next, 1)):
            b.setObjectName("calnav")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.clicked.connect(lambda _=False, s=step: self.shift_month(s))
        self.year_box = QComboBox()
        for y in range(min_date.year(), min_date.year() + years + 1):
            self.year_box.addItem(f"{y} 年", y)
        self.month_box = QComboBox()
        for m in range(1, 13):
            self.month_box.addItem(f"{m} 月", m)
        for box in (self.year_box, self.month_box):
            box.setMaxVisibleItems(10)
            box.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            box.currentIndexChanged.connect(self.combo_changed)
        head.addWidget(self.prev)
        head.addStretch()
        head.addWidget(self.year_box)
        head.addWidget(self.month_box)
        head.addStretch()
        head.addWidget(self.next)
        lay.addLayout(head)

        grid = QGridLayout()
        grid.setHorizontalSpacing(4)
        grid.setVerticalSpacing(4)
        for c, name in enumerate("日一二三四五六"):
            w = QLabel(name)
            w.setObjectName("calweek")
            w.setAlignment(Qt.AlignmentFlag.AlignCenter)
            grid.addWidget(w, 0, c)
        self.cells = []
        for i in range(42):
            b = QPushButton()
            b.setObjectName("daycell")
            b.setMinimumSize(40, 36)
            b.setMaximumHeight(64)
            b.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.clicked.connect(lambda _=False, k=i: self.pick(k))
            grid.addWidget(b, 1 + i // 7, i % 7)
            self.cells.append([b, QDate()])
        lay.addLayout(grid)
        self.refresh()

    def resizeEvent(self, event):
        """格子變大時，日期數字跟著放大（14～22px）。"""
        super().resizeEvent(event)
        size = max(14, min(22, int(self.cells[0][0].height() * 0.4)))
        font = QFont(self.cells[0][0].font())
        font.setPixelSize(size)
        for cell in self.cells:
            cell[0].setFont(font)

    def date(self):
        return self._date

    def setDate(self, d):
        d = max(d, self._min)
        self._view = QDate(d.year(), d.month(), 1)
        if d != self._date:
            self._date = d
            self.refresh()
            self.dateChanged.emit(d)
        else:
            self.refresh()

    def pick(self, k):
        self.setDate(self.cells[k][1])

    def shift_month(self, step):
        self._view = self._view.addMonths(step)
        self.refresh()

    def combo_changed(self):
        if self._syncing:
            return
        self._view = QDate(self.year_box.currentData(), self.month_box.currentData(), 1)
        self.refresh()

    def refresh(self):
        self._syncing = True
        self.year_box.setCurrentIndex(max(0, self.year_box.findData(self._view.year())))
        self.month_box.setCurrentIndex(self._view.month() - 1)
        self._syncing = False
        first_view = QDate(self._min.year(), self._min.month(), 1)
        self.prev.setEnabled(self._view > first_view)
        last_year = self.year_box.itemData(self.year_box.count() - 1)
        self.next.setEnabled(not (self._view.year() == last_year and self._view.month() == 12))
        start = self._view.addDays(-(self._view.dayOfWeek() % 7))
        today = QDate.currentDate()
        for i, cell in enumerate(self.cells):
            b = cell[0]
            d = start.addDays(i)
            cell[1] = d
            b.setText(str(d.day()))
            b.setEnabled(d >= self._min)
            b.setProperty("other", d.month() != self._view.month())
            b.setProperty("today", d == today)
            b.setProperty("picked", d == self._date)
            b.style().unpolish(b)
            b.style().polish(b)


class MainWindow(FrameMixin, QMainWindow):
    NAV = [
        ("快速部署", "\uE945"),
        ("網址捷徑", "\uE71B"),
        ("電源設定", "\uE7E8"),
        ("印表機驅動", "\uE749"),
        ("字型安裝", "\uE8D2"),
        ("桌面圖示", "\uE7F4"),
        ("檔案總管", "\uE838"),
        ("延長更新", ""),
        ("系統工具", "\uE713"),
    ]

    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        margin = 2 * self.SHADOW      # 透明邊距（陰影與縮放區）也算在視窗大小裡
        self.resize(1180 + margin, 820 + margin)
        self.setMinimumSize(900 + margin, 600 + margin)
        self.workers = []
        self.startup_notice = None
        self.settings = self.load_settings()
        self.theme = self.settings.get("theme", "light")
        self.entries = self.load_entries()
        self.printer_files = []

        host = QWidget()
        self.setCentralWidget(host)
        content = self.setup_frame(host, APP_NAME, resizable=True)
        self.build_title_extras()
        outer = QHBoxLayout(content)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.sidebar = self.build_sidebar()
        outer.addWidget(self.sidebar)

        self.stack = QStackedWidget()
        for page in (self.page_quick(), self.page_shortcuts(), self.page_power(), self.page_printer(),
                     self.page_fonts(), self.page_desktop(), self.page_explorer(), self.page_update(), self.page_tools()):
            self.stack.addWidget(page)

        self.log_panel = LogPanel()
        splitter = self.splitter = QSplitter(Qt.Orientation.Vertical)
        splitter.addWidget(self.stack)
        splitter.addWidget(self.log_panel)
        splitter.setSizes([600, 200])
        splitter.setChildrenCollapsible(False)   # 紀錄面板最矮是標題列，由 LogPanel 自己的最小高度處理
        splitter.setHandleWidth(8)
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 0)
        self.log_height = 200
        splitter.splitterMoved.connect(lambda *_: self.sync_log_state())
        self.log_panel.fold_requested.connect(self.toggle_log)
        outer.addWidget(splitter, 1)

        self.apply_theme(self.theme)
        self.nav_buttons[0].setChecked(True)
        self.refresh_table()

        if not is_admin():
            self.log("目前不是系統管理員：寫入公用桌面、安裝驅動與字型都會失敗，請關閉後重新以系統管理員執行", "warn")
        self.first_run_import()
        self.refresh_frame_state()
        if self.printer_dir.text().strip() and resolve_path(self.printer_dir.text()).is_dir():
            QTimer.singleShot(600, self.scan_inf)       # 有預設資料夾就直接掃描，開啟後可立即安裝
        if self.startup_notice:
            self.log(self.startup_notice, "warn")
            notice = self.startup_notice
            QTimer.singleShot(300, lambda: message_box(self, "讀取失敗", notice, QMessageBox.Icon.Warning))

    def sync_log_state(self):
        """依分隔條位置判斷紀錄是否已收起，並同步標題列的提示。"""
        sizes = self.splitter.sizes()
        collapsed = sizes[1] <= LogPanel.HEADER_HEIGHT + 6
        if not collapsed:
            self.log_height = sizes[1]
        self.log_panel.set_collapsed(collapsed)

    def toggle_log(self):
        total = sum(self.splitter.sizes())
        if self.log_panel.collapsed:
            target = min(max(self.log_height, 160), max(160, total // 2))
        else:
            target = LogPanel.HEADER_HEIGHT
        self.splitter.setSizes([total - target, target])
        self.sync_log_state()

    def on_frame_state(self, maximized):
        """貼著視窗角落的元件（側邊欄左下、紀錄面板右下）圓角要跟著視窗框走。"""
        r = 0 if maximized else self.RADIUS - 1
        if hasattr(self, "sidebar"):
            self.sidebar.setStyleSheet(f"QWidget#sidebar {{ border-bottom-left-radius: {r}px; }}")
        if hasattr(self, "log_panel"):
            self.log_panel.view.setStyleSheet(f"QTextEdit#log {{ border-bottom-right-radius: {r}px; }}")

    # ------------------------------------------------------------ 共用功能
    def log(self, msg, level="info"):
        self.log_panel.add(msg, level)

    def load_settings(self):
        try:
            data = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                raise ValueError("內容不是設定物件")
            return data
        except FileNotFoundError:
            return {}
        except (OSError, ValueError) as ex:
            # 檔案壞掉時先備份，避免下次儲存把使用者的網址清單蓋掉
            backup = SETTINGS_PATH.with_suffix(".broken.json")
            try:
                shutil.copy2(SETTINGS_PATH, backup)
            except OSError:
                pass
            self.startup_notice = f"Windows_Toolbox_Max_Settings.json 無法讀取（{ex}）。已備份為 {backup.name}，將以預設值開始。"
            return {}

    def save_settings(self):
        try:
            SETTINGS_PATH.write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    def run_task(self, title, fn, on_done=None):
        """在背景執行一項工作；同一時間只允許一項，避免互相干擾。
        on_done(結果) 會在工作完全結束、畫面恢復可操作之後，於主執行緒呼叫。"""
        if self.workers:
            message_box(self, "請稍候", "上一項工作還在執行中，等它完成後再試一次。", QMessageBox.Icon.Information)
            return
        self.log(f"開始：{title}", "info")
        self.log_panel.set_status(f"執行中：{title}", "info")
        self.log_panel.set_busy(True)
        self.stack.setEnabled(False)
        worker = Worker(fn)
        worker.message.connect(self.log)
        worker.finished.connect(lambda: self.task_finished(worker, title, on_done))
        self.workers.append(worker)
        worker.start()

    def task_finished(self, worker, title, on_done=None):
        worker.wait()                      # 確認執行緒已經完全結束才釋放，避免物件在執行緒收尾時被銷毀
        if worker in self.workers:
            self.workers.remove(worker)
        worker.deleteLater()
        self.log_panel.set_busy(False)
        self.stack.setEnabled(True)
        c = worker.counts
        if c["err"]:
            self.log(f"{title}：完成，但有 {c['err']} 項失敗", "err")
            self.log_panel.set_status(f"{title}：有 {c['err']} 項失敗", "err")
        elif c["warn"]:
            self.log(f"{title}：完成，有 {c['warn']} 項警告", "warn")
            self.log_panel.set_status(f"{title}：完成（{c['warn']} 項警告）", "warn")
        else:
            self.log(f"{title}：全部完成", "ok")
            self.log_panel.set_status(f"{title}：完成", "ok")
        if on_done:
            try:
                on_done(worker.value)
            except Exception as ex:
                self.log(f"處理「{title}」的結果時發生錯誤：{ex}", "err")

    def confirm(self, text):
        return message_box(self, "請確認", text, QMessageBox.Icon.Question, ask=True)

    def pick_folder(self, edit: QLineEdit):
        start = str(resolve_path(edit.text())) if edit.text().strip() else str(APP_DIR)
        d = QFileDialog.getExistingDirectory(self, "選擇資料夾", start)
        if d:
            edit.setText(portable_path(Path(d)))

    def initial_dir(self, key, default_name):
        """啟動時帶入的資料夾：Windows_Toolbox_Max_Settings.json 記錄的路徑還在就用它，否則改用程式旁的預設資料夾。"""
        saved = self.settings.get(key, "")
        if saved and resolve_path(saved).is_dir():
            return saved
        if (APP_DIR / default_name).is_dir():
            return default_name
        return saved

    def folder_from(self, edit: QLineEdit, what="資料夾"):
        folder = resolve_path(edit.text()) if edit.text().strip() else Path("")
        if not edit.text().strip() or not folder.is_dir():
            message_box(self, "找不到資料夾", f"請先選擇有效的{what}。", QMessageBox.Icon.Warning)
            return None
        return folder

    # ------------------------------------------------------------ 側邊欄與主題
    def build_title_extras(self):
        """標題列上：標題右邊顯示權限狀態，視窗按鈕左邊放主題切換。"""
        admin = QLabel("● 系統管理員" if is_admin() else "● 非系統管理員")
        admin.setObjectName("pill_ok" if is_admin() else "pill_warn")
        admin.setToolTip("已取得系統管理員權限，所有功能都可以使用" if is_admin()
                         else "沒有系統管理員權限：寫入公用桌面、安裝驅動與字型會失敗")
        self.title_bar.add_left(admin)

        # 主題切換：只放一個圖示按鈕（淺色模式顯示月亮，深色模式顯示太陽）
        self.theme_btn = HoverIconButton("", "iconbtn")
        self.theme_btn.setIconSize(QSize(20, 20))
        self.theme_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.theme_btn.clicked.connect(self.toggle_theme)
        self.title_bar.add_right(self.theme_btn)

    def build_sidebar(self):
        side = QWidget()
        side.setObjectName("sidebar")
        side.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        side.setFixedWidth(232)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(14, 16, 14, 16)
        lay.setSpacing(4)
        self.nav_buttons = []
        for index, (name, _) in enumerate(self.NAV):
            b = HoverIconButton("  " + name, "navbtn")
            b.setCheckable(True)
            b.setAutoExclusive(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setIconSize(QSize(20, 20))
            b.clicked.connect(lambda _=False, i=index: self.stack.setCurrentIndex(i))
            lay.addWidget(b)
            self.nav_buttons.append(b)
        lay.addStretch()
        return side

    def apply_theme(self, theme):
        self.theme = theme
        pal = apply_app_style(theme)
        for button, (_, glyph) in zip(self.nav_buttons, self.NAV):
            button.set_icons(glyph_icon(glyph, pal["muted"], pal["sel_text"]),
                             glyph_icon(glyph, pal["text"], pal["sel_text"]))
        if icon_font_family():
            glyph = "\uE708" if theme == "light" else "\uE706"   # 月亮 / 太陽
            self.theme_btn.set_icons(glyph_icon(glyph, pal["toggle"], size=20),
                                     glyph_icon(glyph, pal["toggle_hi"], size=20))
            self.theme_btn.setText("")
        else:
            self.theme_btn.setText("☾" if theme == "light" else "☀")
        self.theme_btn.setToolTip("目前是淺色模式，點一下切換為深色" if theme == "light"
                                  else "目前是深色模式，點一下切換為淺色")
        self.title_bar.apply_theme(pal)
        if hasattr(self, "restart_btn") and icon_font_family():
            self.restart_btn.set_icons(glyph_icon("\uE72C", pal["muted"], size=18),
                                       glyph_icon("\uE72C", pal["primary"], size=18))
        self.log_panel.set_theme(theme)
        self.refresh_table()

    def toggle_theme(self):
        self.apply_theme("dark" if self.theme == "light" else "light")
        self.settings["theme"] = self.theme
        self.save_settings()

    # ============================================================ 快速部署
    QUICK_ITEMS = [
        ("power", "電源全部設為永不", "螢幕、硬碟、待機與休眠都不會自動關閉（插電與電池）"),
        ("context", "還原舊版右鍵選單", "不必再多按一次「顯示其他選項」"),
        ("desktop", "桌面顯示本機與控制台", "使用原生桌面圖示（目前使用者）"),
        ("ext", "顯示檔案副檔名", "檔案總管顯示 .exe、.pdf 等副檔名"),
        ("fonts", "安裝字型", "安裝「字型安裝」頁指定的資料夾（預設為程式旁的 Fonts）"),
        ("urls", "部署網址捷徑", "把「網址捷徑」清單全部建立到公用桌面"),
    ]

    def page_quick(self):
        page, lay = make_page("快速部署", "勾選要套用的項目後按「執行」。每一項的細部設定，可以到左側對應的頁面調整。")
        card, cl = make_card("套用項目")
        saved = self.settings.get("quick", {})
        self.quick_checks = {}
        grid = FlowGrid(340)
        for key, title, sub in self.QUICK_ITEMS:
            tile = CheckTile(title, sub)
            tile.box.setChecked(saved.get(key, True))
            self.quick_checks[key] = tile.box
            grid.add(tile)
        restart = CheckTile("完成後重啟檔案總管", "舊版右鍵選單與桌面圖示需要重啟才會生效")
        restart.box.setChecked(saved.get("restart", True))
        self.quick_restart = restart.box
        grid.add(restart)
        cl.addWidget(grid)
        row = QHBoxLayout()
        row.addWidget(make_button("全選", slot=lambda: self.quick_set_all(True)))
        row.addWidget(make_button("全不選", slot=lambda: self.quick_set_all(False)))
        row.addStretch()
        row.addWidget(make_button("執行", "primary", self.run_quick))
        cl.addLayout(row)
        lay.addWidget(card)
        lay.addStretch()
        return page

    def quick_set_all(self, on):
        for box in self.quick_checks.values():
            box.setChecked(on)

    def run_quick(self):
        opts = {k: b.isChecked() for k, b in self.quick_checks.items()}
        opts["restart"] = self.quick_restart.isChecked()
        if not any(v for k, v in opts.items() if k != "restart"):
            message_box(self, "沒有項目", "請至少勾選一個要執行的項目。")
            return
        if (opts["context"] or opts["desktop"]) and opts["restart"] and not self.confirm("執行過程會重新啟動檔案總管，桌面會短暫消失，要繼續嗎？"):
            return
        font_folder, font_missing, font_recursive = None, None, self.font_sub.isChecked()
        if opts["fonts"]:
            candidate = resolve_path(self.font_dir.text() or DEFAULT_FONT_DIR)
            font_folder = candidate if candidate.is_dir() else None   # 找不到就在工作裡略過並提示
            font_missing = candidate
        self.settings["quick"] = opts
        self.save_settings()
        entries = [dict(e) for e in self.entries]

        def job(log):
            def step(label, fn):
                log(f"▶ {label}", "info")
                try:
                    fn()
                except Exception as ex:
                    log(f"{label} 失敗：{ex}", "err")

            need_restart = False
            if opts["power"]:
                step("電源設定", lambda: job_power(log, 0, 0, 0, True))
            if opts["context"]:
                step("舊版右鍵選單", lambda: job_context_menu(log, True, False))
                need_restart = True
            if opts["desktop"]:
                step("桌面圖示", lambda: job_desktop_icons(
                    log, {"本機（此電腦）": True, "控制台": True}, "native", False))
                need_restart = True
            if opts["ext"]:
                step("顯示副檔名", lambda: job_explorer_options(log, {"HideFileExt": 0}))
            if opts["fonts"]:
                if font_folder:
                    step("安裝字型", lambda: job_install_fonts(log, font_folder, font_recursive))
                else:
                    log(f"略過安裝字型：找不到資料夾 {font_missing}（請到「字型安裝」頁設定，或在程式旁建立 {DEFAULT_FONT_DIR}）", "warn")
            if opts["urls"]:
                step("部署網址捷徑", lambda: job_deploy_urls(log, entries))
            if opts["restart"] and need_restart:
                step("重新啟動檔案總管", lambda: restart_explorer(log))

        self.run_task("快速部署", job, on_done=lambda _: self.refresh_table())

    # ============================================================ 網址捷徑
    @staticmethod
    def clean_entries(data):
        return [{"name": str(e["name"]), "url": str(e["url"])}
                for e in data if isinstance(e, dict) and "name" in e and "url" in e]

    def load_entries(self):
        """網址清單放在設定檔的 "shortcuts" 欄位。"""
        data = self.settings.get("shortcuts", [])
        return self.clean_entries(data) if isinstance(data, list) else []

    def save_entries(self):
        self.settings["shortcuts"] = self.entries
        self.save_settings()

    def merge_entries(self, found):
        """合併新的網址，名稱與網址都相同的視為重複。回傳實際新增的筆數。"""
        known = {(e["name"].lower(), e["url"].lower()) for e in self.entries}
        added = 0
        for e in found:
            key = (e["name"].lower(), e["url"].lower())
            if key not in known:
                self.entries.append(e)
                known.add(key)
                added += 1
        if added:
            self.save_entries()
            self.refresh_table()
        return added

    def first_run_import(self):
        """第一次啟動時，把桌面上現有的網址捷徑讀進清單，避免使用者面對空白清單。"""
        if self.settings.get("first_import_done"):
            return
        found = scan_desktop_urls()
        added = self.merge_entries(found)
        self.settings["first_import_done"] = True
        self.save_settings()
        if added:
            self.log(f"首次啟動：已從桌面讀取 {added} 筆現有的網址捷徑，可到「網址捷徑」頁面查看", "ok")
        else:
            self.log("首次啟動：桌面上沒有找到網址捷徑，可以到「網址捷徑」頁面新增", "info")

    def page_shortcuts(self):
        page, lay = make_page("網址捷徑", f"名稱與網址和其他設定一起記錄在 {SETTINGS_PATH.name}，可新增、編輯、刪除，並部署到公用桌面讓所有使用者都看得到。")
        card, cl = make_card()

        top = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setPlaceholderText("搜尋名稱或網址…（Ctrl+F）")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.apply_filter)
        top.addWidget(self.search, 1)
        top.addWidget(make_button("新增", slot=self.add_entry, tip="Ctrl+N"))
        top.addWidget(make_button("編輯", slot=self.edit_entry, tip="Enter 或雙擊"))
        top.addWidget(make_button("刪除", "danger", self.del_entry, tip="Delete"))
        cl.addLayout(top)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["名稱", "網址", "公用桌面"])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.setColumnWidth(0, 240)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(40)
        self.table.setShowGrid(False)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setMinimumHeight(240)
        self.table.doubleClicked.connect(self.edit_entry)
        cl.addWidget(self.table, 1)

        bottom = QHBoxLayout()
        bottom.addWidget(make_button("匯入桌面", slot=self.import_from_desktop,
                                     tip="讀取公用桌面與目前使用者桌面上的 .url 網址捷徑"))
        more = make_button("更多 ▾")
        menu = QMenu(more)
        menu.addAction("匯入 JSON…", self.import_json)
        menu.addAction("匯出 JSON…", self.export_json)
        menu.addSeparator()
        menu.addAction("從公用桌面移除所選項目", self.remove_deployed)
        more.setMenu(menu)
        bottom.addWidget(more)
        self.count_label = make_hint("")
        bottom.addSpacing(8)
        bottom.addWidget(self.count_label)
        bottom.addStretch()
        bottom.addWidget(make_button("部署", "primary", self.deploy_shortcuts,
                                     tip="部署到公用桌面；有選取列只部署選取項目，沒有選取就部署全部"))
        cl.addLayout(bottom)
        cl.addWidget(make_hint(f"部署位置：{PUBLIC_DESKTOP}　有選取列時只部署選取項目，沒有選取就部署全部。"))
        lay.addWidget(card, 1)

        # 鍵盤快速鍵
        for seq, fn in (("Ctrl+N", self.add_entry), ("Delete", self.del_entry),
                        ("Return", self.edit_entry), ("Ctrl+F", lambda: self.search.setFocus())):
            sc = QShortcut(QKeySequence(seq), self.table if seq in ("Delete", "Return") else page)
            sc.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            sc.activated.connect(fn)
        return page

    def refresh_table(self):
        if not hasattr(self, "table"):
            return
        pal = PALETTES[self.theme]
        ok_color, dim_color = QColor(STATUS_COLORS[self.theme]["ok"]), QColor(pal["muted"])
        self.table.setRowCount(len(self.entries))
        for i, e in enumerate(self.entries):
            deployed = (PUBLIC_DESKTOP / (safe_name(e["name"]) + ".url")).exists()
            status = QTableWidgetItem("● 已部署" if deployed else "—")
            status.setForeground(ok_color if deployed else dim_color)
            self.table.setItem(i, 0, QTableWidgetItem(e["name"]))
            self.table.setItem(i, 1, QTableWidgetItem(e["url"]))
            self.table.setItem(i, 2, status)
        self.count_label.setText(f"共 {len(self.entries)} 筆")
        self.apply_filter()

    def apply_filter(self, *_):
        text = self.search.text().strip().lower()
        for i, e in enumerate(self.entries):
            self.table.setRowHidden(i, bool(text) and text not in e["name"].lower() and text not in e["url"].lower())

    def selected_rows(self):
        return sorted({i.row() for i in self.table.selectedIndexes()})

    def add_entry(self):
        dlg = EntryDialog(self)
        if not dlg.exec():
            return
        name, url = dlg.values()
        if any(e["url"].lower() == url.lower() for e in self.entries):
            if not self.confirm("清單中已經有相同的網址，仍要新增嗎？"):
                return
        self.entries.append({"name": name, "url": url})
        self.save_entries()
        self.refresh_table()
        self.table.selectRow(len(self.entries) - 1)
        self.log(f"已新增：{name}", "ok")

    def edit_entry(self, *_):
        rows = self.selected_rows()
        if not rows:
            message_box(self, "提示", "請先選取要編輯的項目。")
            return
        r = rows[0]
        old = self.entries[r]
        dlg = EntryDialog(self, old["name"], old["url"], "編輯網址")
        if not dlg.exec():
            return
        name, url = dlg.values()
        self.entries[r] = {"name": name, "url": url}
        self.save_entries()
        self.refresh_table()
        self.table.selectRow(r)
        note = "（公用桌面上舊名稱的捷徑不會自動刪除，需要的話請用「更多」選單移除）" if name != old["name"] else ""
        self.log(f"已更新：{name}{note}", "ok")

    def del_entry(self):
        rows = self.selected_rows()
        if not rows:
            message_box(self, "提示", "請先選取要刪除的項目。")
            return
        if not self.confirm(f"確定要從清單刪除選取的 {len(rows)} 筆資料嗎？\n（不會刪除公用桌面上已建立的捷徑）"):
            return
        for r in reversed(rows):
            self.log(f"已刪除：{self.entries[r]['name']}", "ok")
            del self.entries[r]
        self.save_entries()
        self.refresh_table()

    def import_from_desktop(self):
        found = scan_desktop_urls()
        added = self.merge_entries(found)
        if added:
            self.log(f"已從桌面匯入 {added} 筆網址捷徑", "ok")
        else:
            self.log("桌面上沒有新的網址捷徑可以匯入" if found else "桌面上沒有找到網址捷徑", "info")

    def import_json(self):
        path, _ = QFileDialog.getOpenFileName(self, "匯入 JSON", str(Path.home()), "JSON (*.json)")
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            found = [{"name": str(e["name"]), "url": normalize_url(str(e["url"]))}
                     for e in data if isinstance(e, dict) and "name" in e and "url" in e]
        except (OSError, ValueError, TypeError) as ex:
            self.log(f"匯入失敗：{ex}", "err")
            return
        self.log(f"已匯入 {self.merge_entries(found)} 筆（重複的已略過）", "ok")

    def export_json(self):
        path, _ = QFileDialog.getSaveFileName(self, "匯出 JSON", str(Path.home() / "shortcuts.json"), "JSON (*.json)")
        if path:
            try:
                Path(path).write_text(json.dumps(self.entries, ensure_ascii=False, indent=2), encoding="utf-8")
                self.log(f"已匯出到 {path}", "ok")
            except OSError as ex:
                self.log(f"匯出失敗：{ex}", "err")

    def chosen_entries(self):
        rows = self.selected_rows()
        return [dict(self.entries[r]) for r in rows] if rows else [dict(e) for e in self.entries]

    def deploy_shortcuts(self):
        items = self.chosen_entries()
        if not items:
            message_box(self, "提示", "清單是空的，請先新增或從桌面匯入。")
            return
        self.run_task("部署網址捷徑", lambda log: job_deploy_urls(log, items),
                      on_done=lambda _: self.refresh_table())

    def remove_deployed(self):
        rows = self.selected_rows()
        if not rows:
            message_box(self, "提示", "請先選取要從公用桌面移除的項目。")
            return
        items = [dict(self.entries[r]) for r in rows]
        if not self.confirm(f"要從公用桌面刪除 {len(items)} 個捷徑嗎？（清單中的資料會保留）"):
            return
        self.run_task("移除公用桌面捷徑", lambda log: job_remove_urls(log, items),
                      on_done=lambda _: self.refresh_table())

    # ============================================================ 電源設定
    def page_power(self):
        page, lay = make_page("電源設定", "插電與電池兩種模式會同時套用。選擇「永不」代表不會自動關閉或進入待機。")
        card, cl = make_card("逾時時間")
        grid = FlowGrid(230)
        self.power_boxes = {}
        saved = self.settings.get("power", {})
        for key, label in (("monitor", "螢幕關閉"), ("disk", "硬碟關閉"), ("standby", "進入待機")):
            box = QComboBox()
            for text, value in TIME_OPTIONS:
                box.addItem(text, value)
            box.setCurrentIndex(saved.get(key, 0))
            self.power_boxes[key] = box
            tile = QFrame()
            tile.setObjectName("tile")
            tl = QVBoxLayout(tile)
            tl.setContentsMargins(16, 12, 16, 14)
            tl.setSpacing(8)
            name = QLabel(label)
            name.setObjectName("fieldlabel")
            tl.addWidget(name)
            tl.addWidget(box)
            grid.add(tile)
        cl.addWidget(grid)

        hib = CheckTile("休眠逾時也設為永不", "避免電腦閒置一段時間後自動進入休眠")
        self.power_hib = hib.box
        self.power_hib.setChecked(saved.get("hibernate", True))
        cl.addWidget(hib)

        row = QHBoxLayout()
        row.setSpacing(10)
        row.addWidget(make_hint("選擇會自動記住，下次開啟時帶入。"), 1)
        row.addWidget(make_button("全部永不", slot=self.power_all_never, tip="把三個時間都設為永不並立刻套用"))
        row.addWidget(make_button("套用", "primary", self.apply_power))
        cl.addSpacing(4)
        cl.addLayout(row)
        lay.addWidget(card)
        lay.addStretch()
        return page

    def power_all_never(self):
        for box in self.power_boxes.values():
            box.setCurrentIndex(0)
        self.power_hib.setChecked(True)
        self.apply_power()

    def apply_power(self):
        values = {k: b.currentData() for k, b in self.power_boxes.items()}
        hib = self.power_hib.isChecked()
        self.settings["power"] = {**{k: b.currentIndex() for k, b in self.power_boxes.items()}, "hibernate": hib}
        self.save_settings()
        self.run_task("電源設定", lambda log: job_power(log, values["monitor"], values["disk"], values["standby"], hib))

    # ============================================================ 印表機驅動
    def page_printer(self):
        page, lay = make_page("印表機驅動", "選擇存放驅動的資料夾（可直接拖曳進來），掃描其中的 .inf 檔後安裝到系統的驅動存放區。")
        card, cl = make_card()
        row = QHBoxLayout()
        self.printer_dir = DropLineEdit("選擇或拖曳驅動資料夾…")
        self.printer_dir.setText(self.initial_dir("printer_dir", DEFAULT_PRINTER_DIR))
        self.printer_dir.returnPressed.connect(self.scan_inf)
        row.addWidget(self.printer_dir, 1)
        row.addWidget(make_button("瀏覽", slot=lambda: self.pick_folder(self.printer_dir)))
        row.addWidget(make_button("掃描", "primary", self.scan_inf))
        cl.addLayout(row)
        self.inf_list = QListWidget()
        self.inf_list.setObjectName("list")
        self.inf_list.setMinimumHeight(200)
        cl.addWidget(self.inf_list, 1)
        self.printer_register = QCheckBox("同時註冊所有型號")
        self.printer_register.setToolTip("安裝後以 Add-PrinterDriver 註冊 INF 內的每個型號，型號很多時會比較久")
        cl.addWidget(self.printer_register)
        cl.addWidget(make_hint("勾選後會多執行 Add-PrinterDriver，讓「新增印表機」清單直接出現這些型號；型號很多時會比較久。"))
        cl.addWidget(make_hint(f"預設資料夾：程式旁的 {DEFAULT_PRINTER_DIR}；資料夾在程式底下時，會以相對路徑記錄在 Windows_Toolbox_Max_Settings.json。"))
        row2 = QHBoxLayout()
        row2.addWidget(make_button("全選", slot=lambda: self.set_all_inf(True)))
        row2.addWidget(make_button("全不選", slot=lambda: self.set_all_inf(False)))
        row2.addStretch()
        row2.addWidget(make_button(
            "裝置和印表機",
            slot=lambda: self.open_tool("裝置和印表機", "run", [EXPLORER, SHELL_DEVICES]),
            tip=f"開啟傳統的裝置和印表機視窗\nexplorer.exe {SHELL_DEVICES}"))
        row2.addWidget(make_button("安裝", "primary", self.install_printers, tip="安裝勾選的驅動"))
        cl.addLayout(row2)
        lay.addWidget(card, 1)
        return page

    def scan_inf(self):
        folder = self.folder_from(self.printer_dir, "驅動資料夾")
        if not folder:
            return
        self.settings["printer_dir"] = portable_path(folder)
        self.save_settings()

        def fill(result):
            self.inf_list.clear()
            self.printer_files = result or []
            for path, models in self.printer_files:
                try:
                    shown = str(path.relative_to(folder))
                except ValueError:
                    shown = str(path)
                item = QListWidgetItem(f"{shown}　（{len(models)} 個型號）")
                item.setToolTip("\n".join(models[:40]) + ("\n…" if len(models) > 40 else ""))
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setCheckState(Qt.CheckState.Checked)
                self.inf_list.addItem(item)

        self.run_task("掃描驅動資料夾", lambda log: job_scan_printer_inf(log, folder), on_done=fill)

    def set_all_inf(self, on):
        for i in range(self.inf_list.count()):
            self.inf_list.item(i).setCheckState(Qt.CheckState.Checked if on else Qt.CheckState.Unchecked)

    def install_printers(self):
        chosen = [self.printer_files[i] for i in range(self.inf_list.count())
                  if self.inf_list.item(i).checkState() == Qt.CheckState.Checked]
        if not chosen:
            message_box(self, "提示", "請先掃描資料夾，並勾選要安裝的驅動。")
            return
        register = self.printer_register.isChecked()
        self.run_task("安裝印表機驅動", lambda log: job_install_printers(log, chosen, register))

    # ============================================================ 字型安裝
    def page_fonts(self):
        page, lay = make_page("字型安裝", "把資料夾內的 .ttf / .otf / .ttc 安裝給所有使用者（複製到 C:\\Windows\\Fonts 並登錄）。")
        card, cl = make_card()
        row = QHBoxLayout()
        self.font_dir = DropLineEdit("選擇或拖曳字型資料夾…")
        self.font_dir.setText(self.initial_dir("font_dir", DEFAULT_FONT_DIR))
        row.addWidget(self.font_dir, 1)
        row.addWidget(make_button("瀏覽", slot=lambda: self.pick_folder(self.font_dir)))
        row.addWidget(make_button("安裝", "primary", self.install_fonts, tip="安裝資料夾內的全部字型"))
        cl.addLayout(row)
        self.font_sub = QCheckBox("包含子資料夾")
        self.font_sub.setChecked(True)
        cl.addWidget(self.font_sub)
        cl.addWidget(make_hint("系統已經有同名檔案的字型會自動略過；安裝後已開啟的程式可能需要重開才看得到新字型。"))
        lay.addWidget(card)
        lay.addStretch()
        return page

    def install_fonts(self):
        folder = self.folder_from(self.font_dir, "字型資料夾")
        if not folder:
            return
        self.settings["font_dir"] = portable_path(folder)
        self.save_settings()
        recursive = self.font_sub.isChecked()
        self.run_task("安裝字型", lambda log: job_install_fonts(log, folder, recursive))

    # ============================================================ 桌面圖示
    def page_desktop(self):
        page, lay = make_page("桌面圖示", "勾選代表「要顯示在桌面」，取消勾選代表「隱藏或移除」，按下套用後一次生效。")
        card, cl = make_card()
        form = QFormLayout()
        self.desk_mode = QComboBox()
        self.desk_mode.addItem("原生桌面圖示（目前使用者）", "native")
        self.desk_mode.addItem("公用桌面捷徑（所有使用者）", "shortcut")
        self.desk_mode.currentIndexChanged.connect(self.refresh_desktop_states)
        form.addRow("建立方式", self.desk_mode)
        cl.addLayout(form)
        grid = FlowGrid(200, 10)
        self.desk_checks = {}
        for name in DESKTOP_ITEMS:
            tile = CheckTile(name)
            self.desk_checks[name] = tile.box
            grid.add(tile)
        cl.addWidget(grid)
        self.desk_restart = QCheckBox("套用後重啟檔案總管")
        self.desk_restart.setChecked(self.settings.get("desk_restart", True))
        self.desk_restart.setToolTip("原生圖示的設定要等檔案總管重新載入才會生效")
        cl.addWidget(self.desk_restart)
        self.desk_hint = make_hint("原生圖示與「個人化 > 桌面圖示設定」相同，只影響目前登入的使用者，"
                                   "需要重啟檔案總管才會生效（桌面會短暫閃爍）。")
        cl.addWidget(self.desk_hint)
        row = QHBoxLayout()
        row.addStretch()
        row.addWidget(make_button("套用", "primary", self.apply_desktop))
        cl.addLayout(row)
        lay.addWidget(card)
        lay.addStretch()
        self.refresh_desktop_states()
        return page

    def refresh_desktop_states(self, *_):
        native = self.desk_mode.currentData() == "native"
        self.desk_restart.setVisible(native)
        self.desk_hint.setText(
            "原生圖示與「個人化 > 桌面圖示設定」相同，只影響目前登入的使用者，需要重啟檔案總管才會生效（桌面會短暫閃爍）。"
            if native else "公用桌面捷徑會出現在所有使用者的桌面，建立後立即可見，不需要重啟。")
        for name, box in self.desk_checks.items():
            if native:
                box.setChecked(desktop_icon_shown(name))
            else:
                lnk = PUBLIC_DESKTOP / (safe_name(re.split(r"[（(]", name)[0]) + ".lnk")
                box.setChecked(lnk.exists())

    def apply_desktop(self):
        states = {n: b.isChecked() for n, b in self.desk_checks.items()}
        mode = self.desk_mode.currentData()
        restart = self.desk_restart.isChecked()
        self.settings["desk_restart"] = restart
        self.save_settings()
        self.run_task("桌面圖示", lambda log: job_desktop_icons(log, states, mode, restart),
                      on_done=lambda _: self.refresh_desktop_states())

    # ============================================================ 檔案總管
    def page_explorer(self):
        page, lay = make_page("檔案總管", "右鍵選單與常用的檔案總管顯示選項；桌面或工作列異常時可以直接重啟檔案總管。")

        card, cl = make_card("右鍵選單")
        row_menu = QHBoxLayout()
        self.menu_state = QLabel()
        row_menu.addWidget(self.menu_state, 1)
        row_menu.addWidget(make_button("舊版選單", "primary", lambda: self.set_context(True),
                                       tip="還原為 Windows 10 的完整右鍵選單"))
        row_menu.addWidget(make_button("新版選單", slot=lambda: self.set_context(False),
                                       tip="恢復 Windows 11 的精簡右鍵選單"))
        cl.addLayout(row_menu)
        cl.addWidget(make_hint("設定寫入目前使用者的登錄檔，並重新啟動檔案總管（桌面會短暫閃爍）。"))
        lay.addWidget(card)

        card2, c2 = make_card("顯示選項")
        tiles = FlowGrid(380)
        self.exp_checks = {}
        for key, label, sub in (("HideFileExt", "顯示副檔名", "顯示 .exe、.pdf 等副檔名"),
                                ("Hidden", "顯示隱藏檔案", "包含隱藏的資料夾與檔案"),
                                ("LaunchTo", "預設開啟「本機」", "不要先進入「常用」首頁"),
                                ("TaskbarAl", "工作列圖示靠左", "僅適用於 Windows 11")):
            tile = CheckTile(label, sub)
            self.exp_checks[key] = tile.box
            tiles.add(tile)
        c2.addWidget(tiles)
        row2 = QHBoxLayout()
        self.restart_btn = HoverIconButton("  重啟檔案總管", None, self.restart_explorer_ui,
                                           "結束 explorer.exe 並重新啟動（桌面會短暫消失）\n桌面或工作列沒有反應時使用")
        self.restart_btn.setIconSize(QSize(16, 16))
        row2.addWidget(self.restart_btn)
        row2.addWidget(make_hint("目前的設定會自動讀取並勾選，按「套用」後生效。"), 1)
        row2.addWidget(make_button("套用", "primary", self.apply_explorer_options))
        c2.addLayout(row2)
        lay.addWidget(card2)
        lay.addStretch()
        self.refresh_explorer_states()
        return page

    def refresh_explorer_states(self):
        classic = reg_get(winreg.HKEY_CURRENT_USER, CLASSIC_MENU_KEY + r"\InprocServer32", "") is not None
        color = STATUS_COLORS[self.theme]["ok" if classic else "info"]
        text = "目前使用：舊版右鍵選單" if classic else "目前使用：Windows 11 新版右鍵選單"
        self.menu_state.setText(f'<span style="color:{color};font-weight:600;">●&nbsp;{text}</span>')
        read = lambda name, default: reg_get(winreg.HKEY_CURRENT_USER, EXPLORER_ADV_KEY, name, default)
        self.exp_checks["HideFileExt"].setChecked(read("HideFileExt", 1) == 0)
        self.exp_checks["Hidden"].setChecked(read("Hidden", 2) == 1)
        self.exp_checks["LaunchTo"].setChecked(read("LaunchTo", 2) == 1)
        self.exp_checks["TaskbarAl"].setChecked(read("TaskbarAl", 1) == 0)

    def set_context(self, classic):
        if not self.confirm("要重新啟動檔案總管，桌面會短暫消失，繼續嗎？"):
            return
        label = "還原舊版右鍵選單" if classic else "恢復新版右鍵選單"
        self.run_task(label, lambda log: job_context_menu(log, classic, True),
                      on_done=lambda _: self.refresh_explorer_states())

    def apply_explorer_options(self):
        c = self.exp_checks
        values = {"HideFileExt": 0 if c["HideFileExt"].isChecked() else 1,
                  "Hidden": 1 if c["Hidden"].isChecked() else 2,
                  "LaunchTo": 1 if c["LaunchTo"].isChecked() else 2,
                  "TaskbarAl": 0 if c["TaskbarAl"].isChecked() else 1}
        self.run_task("檔案總管選項", lambda log: job_explorer_options(log, values),
                      on_done=lambda _: self.refresh_explorer_states())

    def restart_explorer_ui(self):
        if self.confirm("要重新啟動檔案總管，桌面會短暫消失，繼續嗎？"):
            self.run_task("重新啟動檔案總管", restart_explorer)

    # ============================================================ 系統工具
    def page_tools(self):
        page, lay = make_page("系統工具", "點一下卡片即可開啟，卡片上的灰色文字是實際執行的指令。")
        lay.addWidget(self.license_card())
        lay.addWidget(self.extras_card())
        for title, tools in TOOL_SECTIONS:
            card, cl = make_card(title)
            grid = FlowGrid(270, uniform=True)
            for tool in tools:
                grid.add(self.tool_card(*tool))
            cl.addWidget(grid)
            lay.addWidget(card)
        lay.addStretch()
        return page

    def license_card(self):
        card = QFrame()
        card.setObjectName("card")
        outer = QVBoxLayout(card)
        outer.setContentsMargins(20, 16, 20, 16)
        outer.setSpacing(14)

        head = QHBoxLayout()
        head.setSpacing(14)
        if icon_font_family():
            icon = QLabel("\uE192")
            icon.setObjectName("toolicon")
            icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
            head.addWidget(icon, 0, Qt.AlignmentFlag.AlignTop)
        titles = QVBoxLayout()
        titles.setSpacing(2)
        title = QLabel("Windows 授權與金鑰")
        title.setObjectName("cardtitle")
        titles.addWidget(title)
        titles.addWidget(make_hint("確認啟用狀態、金鑰與鍵盤 Win 鍵。檢測結果會用視窗顯示，同時也會寫進下方的執行紀錄。"))
        head.addLayout(titles, 1)
        outer.addLayout(head)

        grid = FlowGrid(380)   # 寬時排成 2×2，窄時單欄；欄寬不能太小，不然指令文字會被截斷
        actions = [
            ("授權檢測", "狀態、金鑰後五碼、OEM 金鑰", "\uE930", "SoftwareLicensing（WMI）", self.check_license),
            ("詳細報告", "完整的授權詳細資訊", "\uE8A5", "slmgr /dlv", self.license_details),
            ("啟用設定", "開啟 Windows 的啟用頁面", "\uE713", "ms-settings:activation",
             lambda: self.open_tool("啟用設定", "start", "ms-settings:activation")),
            ("Win 鍵檢測", "原則與按鍵對應是否停用", "\uE765", "NoWinKeys · Scancode Map", self.check_winkey),
        ]
        for name, desc, glyph, command, fn in actions:
            grid.add(self.tool_card(name, desc, glyph, command, "action", fn))
        outer.addWidget(grid)
        return card

    def extras_card(self):
        """家用版補強與帳號相關的工具：需要寫入系統設定的項目，結果同樣用視窗顯示。"""
        card, cl = make_card("家用版與帳號工具")
        cl.addWidget(make_hint("需要系統管理員權限；執行後會用視窗顯示結果，詳細過程在下方執行紀錄。"))
        grid = FlowGrid(380, uniform=True)
        actions = [
            ("安裝群組原則編輯器", "家用版補上 gpedit.msc（DISM 安裝，約數分鐘）", "\uE8A5", "DISM /Add-Package GroupPolicy", self.install_gpedit),
            ("啟用舊版相片瀏覽器", "讓「Windows 相片檢視器」可選為預設程式", "\uEB9F", "Windows Photo Viewer 登錄", self.enable_photo_viewer),
            ("用舊版相片瀏覽器開圖", "選一張圖片，直接用相片檢視器開啟", "\uEB9F", "rundll32 PhotoViewer.dll", self.open_with_photo_viewer),
            ("取得 SID", "目前使用者、本機帳號與電腦 SID", "\uE77B", "whoami /user · Win32_UserAccount", self.get_sid),
            ("開啟 netplwiz 限制", "讓「必須輸入使用者名稱和密碼」打勾，可取消勾選做自動登入", "\uE77B",
             "DevicePasswordLessBuildVersion=1", self.unlock_netplwiz),
            ("啟動觸控鍵盤", "寫入停靠設定並開啟螢幕小鍵盤（TabTip）", "", "TabTip.exe", self.touch_keyboard),
        ]
        for name, desc, glyph, command, fn in actions:
            grid.add(self.tool_card(name, desc, glyph, command, "action", fn))
        cl.addWidget(grid)
        return card

    def install_gpedit(self):
        if Path(sys32("gpedit.msc")).exists():
            message_box(self, "群組原則編輯器", "這台電腦已經有 gpedit.msc，不需要安裝。")
            return
        if self.confirm("要為這台電腦安裝群組原則編輯器嗎？\n過程使用 DISM，約需數分鐘，期間請不要關閉程式。"):
            self.run_task("安裝群組原則編輯器", job_install_gpedit,
                          on_done=lambda r: self.show_report("安裝群組原則編輯器", r))

    def enable_photo_viewer(self):
        self.run_task("啟用舊版相片瀏覽器", job_enable_photo_viewer,
                      on_done=lambda r: self.show_report("舊版相片瀏覽器", r))

    def open_with_photo_viewer(self):
        dll = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Windows Photo Viewer" / "PhotoViewer.dll"
        if not dll.exists():
            message_box(self, "舊版相片瀏覽器", "這台電腦找不到 PhotoViewer.dll，無法使用。", QMessageBox.Icon.Warning)
            return
        path, _ = QFileDialog.getOpenFileName(self, "選擇圖片", str(Path.home() / "Pictures"),
                                              "圖片 (*.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff *.ico);;所有檔案 (*.*)")
        if not path:
            return
        try:
            subprocess.Popen([sys32("rundll32.exe"), f"{dll},ImageView_Fullscreen", os.path.normpath(path)])
            self.log(f"已用舊版相片瀏覽器開啟：{path}", "ok")
        except OSError as ex:
            self.log(f"無法開啟圖片：{ex}", "err")

    def get_sid(self):
        self.run_task("取得 SID", job_get_sid, on_done=lambda r: self.show_report("SID 序號", r))

    def unlock_netplwiz(self):
        self.run_task("開啟 netplwiz 限制", job_netplwiz_unlock,
                      on_done=lambda r: self.show_report("netplwiz", r))

    def touch_keyboard(self):
        self.run_task("啟動觸控鍵盤", job_touch_keyboard,
                      on_done=lambda r: self.show_report("觸控鍵盤", r))

    # ============================================================ Windows 更新
    WU_QUICK = [("1 個月", 1), ("3 個月", 3), ("6 個月", 6), ("1 年", 12), ("100 年", 1200)]

    def page_update(self):
        page, lay = make_page("延長更新", "延長 Windows「暫停更新」的期限，突破設定頁面預設的 5 週上限。需要系統管理員權限。")
        card, cl = make_card("暫停更新到")

        row = QHBoxLayout()
        row.setSpacing(24)
        today = QDate.currentDate()
        self.wu_date = DatePicker(today.addMonths(1), today.addDays(1))
        self.wu_date.dateChanged.connect(self.wu_refresh)
        self.wu_date.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.wu_date.setMaximumWidth(760)
        row.addWidget(self.wu_date, 3)

        side = QVBoxLayout()
        side.setSpacing(6)
        label = QLabel("已選擇")
        label.setObjectName("fieldlabel")
        side.addWidget(label)
        self.wu_big = QLabel()
        self.wu_big.setObjectName("wubig")
        self.wu_big.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        side.addWidget(self.wu_big)
        self.wu_span = QLabel()
        self.wu_span.setObjectName("hint")
        self.wu_span.setWordWrap(True)
        side.addWidget(self.wu_span)
        side.addSpacing(18)
        label = QLabel("快速選擇（從今天起算）")
        label.setObjectName("fieldlabel")
        side.addWidget(label)
        grid = QGridLayout()
        grid.setSpacing(8)
        self.wu_chips = []
        for i, (text, months) in enumerate(self.WU_QUICK):
            b = make_button(text, "chipbtn", lambda _=False, m=months: self.wu_pick(m))
            b.setCheckable(True)
            b.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            grid.addWidget(b, i // 2, i % 2)
            self.wu_chips.append((b, months))
        for c in range(2):
            grid.setColumnStretch(c, 1)
        side.addLayout(grid)
        side.addStretch()
        row.addLayout(side, 2)
        cl.addLayout(row, 1)

        act = QHBoxLayout()
        act.addStretch()
        act.addWidget(make_button("恢復預設", slot=self.wu_reset, tip="移除暫停設定，Windows 更新恢復正常"))
        act.addWidget(make_button("套用", "primary", self.wu_apply))
        cl.addLayout(act)
        lay.addWidget(card, 1)      # 卡片隨視窗高度伸展，月曆格子跟著變大
        self.wu_refresh()
        return page

    def wu_pick(self, months):
        self.wu_date.setDate(QDate.currentDate().addMonths(months))

    def wu_refresh(self):
        d = self.wu_date.date()
        today = QDate.currentDate()
        days = today.daysTo(d)
        years, rest = divmod(days, 365)
        months, rest = divmod(rest, 30)
        parts = [f"{n} {unit}" for n, unit in ((years, "年"), (months, "個月"), (rest, "天")) if n]
        self.wu_big.setText(d.toString("yyyy-MM-dd"))
        self.wu_span.setText(f"約 {days:,} 天後（{' '.join(parts)}）")
        for b, months in self.wu_chips:
            b.setChecked(d == today.addMonths(months))

    def wu_apply(self):
        d = self.wu_date.date()
        target = datetime(d.year(), d.month(), d.day()).date()
        if self.confirm(f"要把 Windows 更新暫停到 {d.toString('yyyy-MM-dd')} 嗎？\n期間不會收到任何更新，包括安全性更新。"):
            self.run_task("延長 Windows 更新期限", lambda log: job_wu_extend(log, target),
                          on_done=lambda r: self.show_report("Windows 更新", r))

    def wu_reset(self):
        if self.confirm("要移除暫停設定，恢復 Windows 更新預設行為嗎？"):
            self.run_task("恢復 Windows 更新", job_wu_reset,
                          on_done=lambda r: self.show_report("Windows 更新", r))

    def show_report(self, title, result):
        """把檢測結果用彈出視窗顯示（工作失敗時 result 會是 None，錯誤已經寫在紀錄裡）。"""
        if not result:
            return
        headline, level, rows = result
        ReportDialog(self, title, headline, level, rows, self.theme).exec()

    def check_license(self):
        self.run_task("Windows 授權檢測", job_license_check,
                      on_done=lambda r: self.show_report("Windows 授權檢測", r))

    def license_details(self):
        self.run_task("詳細授權資訊", job_license_details,
                      on_done=lambda r: self.show_report("詳細授權資訊", r))

    def check_winkey(self):
        self.run_task("Win 鍵檢測", job_winkey_check,
                      on_done=lambda r: self.show_report("Win 鍵檢測", r))

    def tool_card(self, title, desc, glyph, command, kind, target):
        frame = QFrame()
        frame.setObjectName("toolcard")
        frame.setCursor(Qt.CursorShape.PointingHandCursor)
        if callable(target):
            full = command
        elif isinstance(target, (list, tuple)):
            full = subprocess.list2cmdline([str(t) for t in target])
        else:
            full = str(target)
        frame.setToolTip(f"點擊執行：{full}")   # 提示顯示完整指令（卡片上的晶片文字可能被縮短）
        outer = QHBoxLayout(frame)
        outer.setContentsMargins(14, 12, 14, 12)
        outer.setSpacing(12)
        if icon_font_family():
            icon = QLabel(glyph)
            icon.setObjectName("toolicon")
            icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
            outer.addWidget(icon, 0, Qt.AlignmentFlag.AlignTop)
        text = QVBoxLayout()
        text.setSpacing(3)
        name = QLabel(title)
        name.setStyleSheet("font-weight: 600;")
        # 指令太長會把這一欄撐寬、讓各欄寬度不一致，所以超過 24 字就截短（完整指令在提示文字裡）
        chip = QLabel(command if len(command) <= 24 else command[:23] + "…")
        chip.setObjectName("chip")
        chip.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        text.addWidget(name)
        text.addWidget(chip, 0, Qt.AlignmentFlag.AlignLeft)
        text.addWidget(make_hint(desc))
        outer.addLayout(text, 1)
        frame.mousePressEvent = lambda e: (self.open_tool(title, kind, target)
                                           if e.button() == Qt.MouseButton.LeftButton else None)
        return frame

    def open_tool(self, title, kind, target):
        try:
            if kind == "action":          # 程式內部的功能，直接呼叫
                target()
                return
            if kind == "start":
                if str(target).lower().endswith(".msc") and not os.path.exists(sys32(target)):
                    self.log(f"這個 Windows 版本沒有「{title}」（{target}），家用版通常不含這項工具", "warn")
                    return
                os.startfile(target)
            elif kind == "console":
                subprocess.Popen(target, creationflags=NEW_CONSOLE)
            else:
                subprocess.Popen(target)
            self.log(f"已開啟：{title}", "ok")
        except OSError as ex:
            self.log(f"無法開啟「{title}」：{ex}", "err")

    # ============================================================ 關閉視窗
    def closeEvent(self, event):
        if self.workers:
            if not self.confirm("還有工作正在執行，現在關閉可能會讓設定只做到一半。\n要等它完成後再關閉嗎？"):
                event.ignore()
                return
            self.setEnabled(False)
            deadline = time.time() + 300
            # 一邊等待一邊處理畫面事件，視窗才不會顯示「沒有回應」
            while any(w.isRunning() for w in self.workers) and time.time() < deadline:
                QApplication.processEvents()
                for w in list(self.workers):
                    w.wait(50)
        event.accept()


def main():
    if sys.platform != "win32":
        print("這個程式只支援 Windows。")
        return
    need_admin = "--no-elevate" not in sys.argv and not is_admin()
    if need_admin and relaunch_as_admin():     # 沒有權限就自動提升（跳出 UAC），成功後這個行程直接結束
        return
    try:  # 讓工作列把這支程式當成獨立的應用程式，才會顯示自己的圖示
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("WinToolbox.App")
    except Exception:
        pass
    app = QApplication(sys.argv)
    app.setFont(QFont("Microsoft JhengHei UI", 10))
    QLocale.setDefault(QLocale("zh_TW"))
    translations = QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)
    for name in ("qtbase_zh_TW", "qt_zh_TW"):
        translator = QTranslator(app)
        if translator.load(name, translations):
            app.installTranslator(translator)
    app_icon = load_app_icon()
    if app_icon:
        app.setWindowIcon(app_icon)
    if need_admin:       # 自動提升被拒絕（UAC 按了「否」）才會走到這裡，這時才跳出提示
        try:
            theme = json.loads(SETTINGS_PATH.read_text(encoding="utf-8")).get("theme", "light")
        except (OSError, ValueError, AttributeError):
            theme = "light"
        apply_app_style(theme if theme in PALETTES else "light")
        while True:
            choice = MessageDialog(
                None, APP_NAME,
                "需要系統管理員權限\n"
                "沒有取得權限，以下功能會執行失敗：\n"
                "•  寫入公用桌面（部署網址捷徑）\n"
                "•  安裝印表機驅動與字型\n"
                "•  修改系統設定與安裝群組原則編輯器\n\n"
                "請在 Windows 詢問時選擇「是」。",
                QMessageBox.Icon.Warning, False,
                buttons=[("結束", None, 0), ("仍要繼續", None, 2), ("重新要求權限", "primary", 1)]).exec()
            if choice == 1:
                if relaunch_as_admin():
                    return
                continue                  # 又被拒絕，回到提示
            if choice == 2:
                break                     # 以一般權限繼續；主視窗會在紀錄與狀態列標示
            return                        # 結束
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()



