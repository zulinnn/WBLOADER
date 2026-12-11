# -*- coding: utf-8 -*-
"""WB Loader v159 Dashboard — автоматический запуск WB и скачивание PDF листа подбора.

Содержимое исходных модулей объединено в один файл в исходном порядке.
"""



########################################################################################
# BEGIN SOURCE: 01_core.py
########################################################################################

# Запуск, зависимости, Chrome, общие настройки и логирование
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

import collections
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import threading
import os
import shutil
import re
import time
import json
import subprocess
import socket


# ============================================================
# SINGLE INSTANCE: закрываем только СТАРЫЕ окна WB Loader
# ============================================================
def close_old_wb_loader_instances():
    """Закрывает другие уже открытые окна WB Loader на Windows.

    Важно: здесь НЕТ поиска/убийства python.exe по имени файла.
    Мы работаем только с реально существующими окнами "WB LOADER".
    На момент вызова окно новой копии ещё не создано, поэтому новая версия
    физически не может попасть в список найденных окон.
    """
    if os.name != "nt":
        return

    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        current_pid = os.getpid()

        WM_CLOSE = 0x0010
        PROCESS_TERMINATE = 0x0001
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

        found = []
        EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

        def _enum_window(hwnd, lparam):
            try:
                if not user32.IsWindowVisible(hwnd):
                    return True

                length = user32.GetWindowTextLengthW(hwnd)
                if length <= 0:
                    return True

                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                title = (buf.value or "").strip()

                if not re.match(r"(?i)^WB\s*LOADER", title):
                    return True

                pid = wintypes.DWORD()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                pid_value = int(pid.value)

                # Жёсткая защита: текущий процесс никогда не трогаем.
                if pid_value and pid_value != current_pid:
                    found.append((int(hwnd), pid_value, title))
            except Exception:
                pass
            return True

        callback = EnumWindowsProc(_enum_window)
        user32.EnumWindows(callback, 0)

        # Сначала просим старые окна закрыться штатно.
        old_pids = set()
        for hwnd, pid, title in found:
            old_pids.add(pid)
            try:
                user32.PostMessageW(hwnd, WM_CLOSE, 0, 0)
            except Exception:
                pass

        if not old_pids:
            return

        time.sleep(0.8)

        # Если какое-то старое окно не закрылось — добиваем только ЕГО PID.
        # Никаких масок WB_Loader*.py / python.exe здесь больше нет.
        for pid in old_pids:
            if pid == current_pid:
                continue
            try:
                handle = kernel32.OpenProcess(
                    PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION,
                    False,
                    pid,
                )
                if handle:
                    try:
                        exit_code = wintypes.DWORD()
                        STILL_ACTIVE = 259
                        if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                            if exit_code.value == STILL_ACTIVE:
                                kernel32.TerminateProcess(handle, 0)
                    finally:
                        kernel32.CloseHandle(handle)
            except Exception:
                pass

        time.sleep(0.2)

    except Exception:
        # Даже если проверка старых окон не сработает, новая версия должна запускаться.
        pass


# Вызываем ДО создания Tk-окна новой версии.
close_old_wb_loader_instances()


# ============================================================
# AUTO SETUP: только нужная папка и обязательные Excel-файлы
# ============================================================
import sys
import importlib
import subprocess
import base64
import zlib
from pathlib import Path

# Встроенные шаблоны: если Excel-файлы удалили, программа восстановит их.
# Существующие файлы не перезаписываются.
LIST_PODBORA_TEMPLATE_Z = (
    'eNrtegVXm+vSdtDi7lJcAsWhuGtxghZ3CO5OcS0SpDgUikMp7lY8QClSPEWLO0WLvuxzzvftffru8wvec2WtJ0+SNZNn3eu6Zu65'
    'Z9SVEBAJAMgAFAAAQAMwP8q1NYYDACCIAAA+AAXeQNrZycPKycNEy9fFyt2I3cfRgfoDIjxzPgAe8F/8n8bH1FHVPk4c2SuFO+kN'
    'NsXvdRIofIehQ3gsGmKf+1MGKywM8sDgx7yYWxypAkI7/lq88e/+3KdjtnVOjk2h0YPtIIy3IdDP2sbk/BwDQwcM3cSkyW76r4/z'
    'CcgluEhNTOKtswEZrs19IF6ZNUnFj2S2hERiwT9yF4d0cFcGWzEq9MsEobCeVVWdZVyBkfJvOD8m8aftwEB/47MfbK8Q39L6fyfy'
    'Mi5Wp9HTBJqDWt1u0pW63JlbeGZMLeCXOSMhnVhLX1eQ27v4n6vwktWVx55X6A9C7Fm7AwwD/LqZE96eq9+0vSS0NWEzyJMIoQmd'
    'mgeo279tIKridhoP7BcnLFQePemlXrplWMOn6F8ht2zLS4RYqpLQOr5YLR7Kk1ET5GcJfVMKHW4R+Kx2aEER4FQy+WwDUfb6keAS'
    'd7ft7LMUzvBnGvrAqMNV6K6w/8HEpkHY0WnabhD3AzIA8PiIAFD/N1k2anPSnT/dKT+pDv1JliZuVg7uHOx/XP8rx//iH3JMVlHr'
    '48SIPFa4i4JezSxBcKSUvCUV2mm03gS/+o7dGF9IT77UzUSBo0UWhiAf1PnmbgS2JBK/B6W5XOf9+BaPQJiuybsqMv3G1fMZC6Nb'
    'mpzrx7V+XK+Zi5nLTHlFX2avzkSWypayAqXhFTq5b6cytTjj7LpkqPjFFJFEopkh+oMqr5fNrz/BzUhpHlZF1jTz5++ljGcHzaWV'
    '7GKKRwsqH0xlEkLdzW0WPgVAHWgufpFpa9oKgmvM89yEaH1NLB0+n8lkd+PfB7Cp5kBBtLx419zj8kMM+RdB+g28p6O5vv38qH2V'
    '0JPh0LdUZctwfycSBXfE3conHWA8SQj76RsfBw5vZzd7c2dn+z/yVpEWTPUHJ06gCfix56e/wnelxXgF3AZZLf389RsQamsMTE/l'
    '4OPhBG14Q1DdSs2U2Bnmkvii6xSRooleNJ5wSm3i+JecLw89tEqToppZSrjmddtm/TL0FuwlNF1dQl6LJGBpWWVNoF40Vcbgs9xq'
    'k8tt0Ngg6CsOAIVyvT9DxMWIkuFFoZ/alnKwDa22HGaG3d6eIRfZfjhXSrHT2FkAf6HhKhqN+nEPJAU1UU9NTnYwvFyCQKkc7kZo'
    'rdW40GrSf5W7wlr2SIZ7FM78i6bTc0X1uDpmEuUILY8cqXn0KRl0pGZs7FPTsio1+LmvGqSJqdNu5peAxSqF4341kXRIFcELL/cT'
    'saLIynnRZr7vNaCHZ69/kb94RIrzeS9HR10FYoWjPw6zHcNsJjs6UPMZcWLZpc3atuGtf6fIpVj+8j6DnCiqBakkp74KuwKaiJYX'
    '2nw0Yy/mJUwuiE1Ion7bN83JUGZmBMRQcJS9r69jqW2PQcQtRL8sXI3t6UbAC3UxLdKQGPJTUAlFexfZQh73iU9GQKh4N/Ut/ktc'
    '5Xg/5fG4L/JhKQ+nrx/Xj37u3X0Q9yuWb2N9eFSnj3eQMlSQkm3wC8rGWa0MbdyLlKPxoTrvkt7i2BWdhqugrH7zDY4+a/pYpgje'
    '7UqvkqoxUb9ouyFmWzh+kH+HSwwsbGTwVhq0z2+wjI9YeEed3MA5XNFPJNSPWbadsJ/KPvt8HQkp0cRWxK9ytPYs2+zQvw4OZu3V'
    't2DYHd2TZes6Kvtim8ZLATPUb/7ldvFZ2hAjHF/jPfKL8q5cTjGVYC5w04EYTqcV0TqbXGfsJJdhAmUTSWs18ztH/LJ3PHjF0+nd'
    'aeOj4qMro9vd4gVKsEH9EjI6wvmUaWpGK+BcNl2WnHTEgSWxX7H7ElT4EfB3vA4RS00/e7pre+I2GQAF7onX/4z/f2X3/8sFcE+5'
    'AO7/fCwEqSj1c+J0oj9EcXpnexHiLnhw0B5o72OjDDcAYYw0PG/OV8hZ2oz0ZpU4EJwjfY/Hhryu+LDWEfAveljLYvEQ/fAdjoWR'
    'nMfOxhBQzA+rnofKI+HjHeztVx6iY2W547eKJUNf5BEIbF0zM5BGFZbQypy3TkXy2n3l9OS2c5+gHHmKhaMNG8E34ZoHVaENzc3U'
    'WUDrzcdWadgl8vtQX6rJM1LUVyKYvoDJnWka1use2UuUnx131iq+X+17Cm8wNikqlZ5X8IkGRHpQR0HlqYKAye6bHzLbtY/XPKRu'
    'R4DdsJ8vRs+PrTeGh2ZW/pYyJT0OEiYYAMCdMABA8mcodLe1svJw5/jHG9cfrPloAHODCeAFrlTcP3u3bJGZnCPAMqpZ1W65xKFa'
    'tUKQ2aSdpFwls81tcHsMo4bDOwhTyDpVtcK7rZncOfqGCU/tcjY0fsh4tbRCNdtjz3dsZLjl/rDP4mPYLaZ79tZ3v89TzBslvTpx'
    'VOVkT/es+076IREW9PBjS77m0cvn9J5ziMwYe+ZOieSIJaLX7GLdOT3qrel298+UUtNuo8i7/YdWl/nD+02Ladt2IAEHhzhR0+iF'
    'vdis+sL7QjofP/3qO7kaP9hNtdlHy2PnNBpYkM/rYyw5mJdnQtuh2+Oh45UZoYP3x/V9v3qsIFnFs9bDiqnAN5iXo9Xkl7elusaf'
    '3MSv7kqhj+nK/LhYoo5zlYEuKHm96LOG0Y5yV+LEYsRplTL4N0FpZNWG87crc7GftbRPjzM3jBjaYsvrpla0Lrk0SnobqzuqqCp/'
    'PRruPYqddOfd7HPfj4rcOj9cbrmOYbBWu/k/lmcxVUu5H7OYtHTGcO+8OXwU0BPf7t2cy+w+1S0Y7/T59f29ZE1uVVpsxz7r/lzB'
    'CFQFo4L+gQxxJbWOnb994w12Et7MsRvhp+5bz6C+qfNqvPTBtZVatj3il0UQPfNHh492suXiy9vP70s3YYw5yOJCDze/GCzP5vOZ'
    '3VkSu8kezAbKv+SaENBd6fREap+stB7qz9CXrv+0OT9OvLC4Bo0FtTEHmiNVNkuTOHT3Z5QevFrk9NXIpn1mzM9iFGB5IU8eOF01'
    'chfm5Om51mpAaM5aCOBNW/t5aU11B3VFq2+NWgJhohjLAmOXOtWRozj2Z5r18++820zWd6pTEyJAvSAqulICN2wosYSA6EdrpCYm'
    'rtgfp06FCsDyLSUR6rpnz5oubg83VdaENbunvOYaoNv9R0LUmBJZwQ0AMMIUXBG6AofciEadXBKlQM5JnSqG5BgKhIsaX6Ik+Asg'
    'E6EOkHJs0a8YyREsIvAd7ztkjYMhCsIh1YtCSlcUB+GRmkJ5TaeSLYt3oVYvE/lqlNIyASIkdYQyTGeZCBGbuhtosmFJeJanPNAq'
    'L2zEX1RU+auOjE4ZTCgLBid5KJQhTAGKUBXQIS+pKSXags95fwKBFz1gpsh8a0QoCQSVWlPCOvgL3Ovg4Ssu83ezfWAmaM07kCTf'
    'ThzkudQbFFRay2gIrVQCFJIKkrrn+c7V8fqIWi1cBpdbVoGQRjfcMsmMtU5UU2GzW0tBMYsJ5RVo1jx4KKWoRnGht2II725PmX7k'
    'dQyyoqEVQxbzKRfrpFSM2uuYl4qGNgxCzKeCrJOyqGodyH610aJTPutIPsRvDZkkD5RMXbgr+lI0KHPj9q4ttZiYCoVESWcWhsu+'
    'qsl7ugpVXOkr6VtjPz0ua24c6264WPKnDahtUvWGAjipZgMKTqrdULBLqtuA2iXVbyjYZzYU4d/qzSZ/PeB1RMXL9GCkIsVS2L6s'
    'BQgnGyDPJy1xf044T4Pz2mjGqKHrsQqmJMWCmxV8yAbYIFum/ULnIWeoQt7w8LjY+MJIBCyxjySJ1vWwO/0GkdCEZ0NtYJhIktCF'
    '7ySJTs+vgLWT1AxKomIU7UqXe9CH1CIy4mUomjKGtCISTZ1HkQgQedGCRWaKjCsQ4A1xIJKfkeEoEQMgjPTx4mC5g9g0DHWqjomi'
    'J+PPaHBsiB04ONKfMeD4ilpjOqCpmM5IHUGon1K1zt4f2uF9y9R/AVKsBCKPoE789hwKK17eXKbaKYjIU+cFWkLJn/Xg8VGVGThT'
    'PhvCo4NvpDEo0IWTePN48cGr5ez+tKuhwRjwL1F2qFfDeGlmi4x5zHVTLINvViMYB37C69HkRwQTw5ujZNDkR/LyJxFn2q0nHd7P'
    'FKWeiNm26UEkjOAxUXkZJpIlDOApUT0YJlI+5yLe4JEomDKHJCEO4mUomLKEZCJu4ekprBrDY+NRwxcho3BKSiDBESNa4tRISjyD'
    'o0IMx+GUkkCFY0IswqmRkkCH40Dsx+GUfsmXOaVB1bDcLmmkqdhvXMOUNubJluI0wQcAD0Y3Xs3FJrE+zEM+DolytTuF5WFRG0n4'
    'TcwZxelV06NifD1xRxGNB5BKr+DHnyCPOd/nhOaRUrtLEE0QT5I6QdamF9Vl0V652x7P2uElguSy5pKLKcH0G0m8SV5RWa9uVRhj'
    'Ch8E2cn9DkUto5nAQo7oGO+H5ulUag+5uRUVgGBVyvYRESTBoENtzamZgEnjkZEBXdG0Wi8J8k865skL01VTVW/TKt/pnTYVVCc4'
    'DcCeg3GjZV2I9S88WPN+lVb1t12zp9UqGsCH8XzgCe+St5GxwZjM7FcAprDTCtXzmHM98yey6Q/dwdB9ZfP2HWpRCl22BC2hwvZb'
    'G0eL3XNoUwqMSsji4MEjlCCxGGE3pxa2S6BBZfe0rSyqH3zOa6mo/pgjsdtfiznh6yaiLuR5ILGrLJhFzCtKx6Vgk+iYqpq2IsvA'
    'w3Qy3XzvrYZGyyayqmcgSBY7ziZjYkrOPDOtDjS6bY7TaoM4Fn7CUvSM12p7OCYF2nNV0NgHACyDI7Emw3EV4ydzY0KmPKcJPMcm'
    'cgXb6iW8oyfQKsyeaXlDSaU+7qSYhY+rlVkQ2vHHYTAQpVsK1G5iAPMaESz0gIv7GtECSzTT3noOGbVsXNN6w/KR5LD6cAp7Wfv5'
    '2gtSP4dxDPEmm8j8+XoHjXvxhNDplvoDlkYsBQQIIzWbxGKwB2AXfgphAwsiRo0gERkcByBF4IazRINiQASp0SVawi3zW0MBvav4'
    'cu9Hn5GZ37X6SKCRUhcFQxA+UUxEvMCZkoAipGPuSDGilFNvhEIwxIoty8eJ4oQuTx+aIfsn0deMoKvVVRWEAkYptvBFFE+cPdrp'
    'b5BAkWGFUxb63BGUH1FlduETJAWoUprh1ihjuPr5p4ZSNuF5lWjm48cM/RThLmYFOWF47Gyp7pDeAaShqrKgNGIEeWws85aMCbxn'
    'fIaqzNvUUehomxiiCUiFpVjBHd1F54KZ57mvEwnOcAc8Ps1NqA8bOxMNnIaVgG3ULs5pCG9PUgSSJwatKb/l3nM1M3exedUaqUnf'
    'fCzPWsSI09pbwbknB+/sZQRZWGi3UWSRRF/Nfvtm1NsDbMoGlzkkIk31tOIqNnMSDXrYl0vv0MwVWPMVQ/Y5BxPcoM4iS1M3OjbR'
    'jXNOsmv0ajS1BQVNHnHy3A4wTV7pTwP0xBxFLN0XExp9xxrcrT6eAh8HHHtPuIRac2qL166ZCwxX2yg+qgD76og1sgJtKujojjlc'
    'AgUY6iVp7MqPwAXnvI7S0gO8M1nIimPOYGYxnudsjIvMM5Lln5IU+1Z41NsgJCTtCaTiMj/kyVhK91NrQ6aSM0igxq0DIcylIJ7U'
    'rMJPEVy9H9K+1ubZE5qPN1aoob/2zMMxvzAlqe0djyiDLcJqFQDpuWn1aNRmA/qjF+M/ac1YxqjzgvZM9SsHwkntLRXLhj/CglHy'
    'wuy+JCvN156T+nUwwy8kg+TRlk1Apz3hyqCRwqg9MsTjiZIQB1t6TfWb8DAjdX1vsqEmcIaiJ6/l6TIfyEsSfOElmfsyEKUkkTcZ'
    'WKqXpM2MT2eVjq8wpq5oFBjzVaGUgj2OX0coyfUGiov6iZHUm52RMlKZS3LDFx6tYNtcSrAvysgjEmJekkF9d4clTBn0pjwEOxL/'
    'LdybMMl527jJzSvCERVKN1SeTNCUWL936Ad/ptOx/GvzL7Mr4vLN0Vit2iclTjcnlMmwbMTZq2yfC/UYxo2OH/TvT3MMl97ECr0b'
    'v27Uj1nOSvASISuz0agza2e9eJHVF22DPYJnYxNoFbU/jEDe86zGqOkMX2z5wEdqjvBCdOy0aFjtui9diVx8DRuUwGTxptckgULN'
    'J25T7oj5pEXf7DIXdz0cdGiIC3pVtCj4npA14BT5cDXCRLbK9xR1vJ7FznizIbevdMuMPZHwzK4kYlx/jvBBMVrAwFDDN15NAJ/l'
    '5k0uNHLRM0LcVeiGQ/uaKHw0m9v/RywzbKSzfREjlrDrV1gb8pPN7M7ej9hbl19crZ9OiE2jGBO69BvazUHWlYaXWIqEXbxrsdqZ'
    'Fpt2PfW6b/AagUWeQf71BmK3YZsPvvd+UMe70p0mKqqf80NzcBwc19uc8+XCwXsfvs9Rb2QHbjUTd/Hun3Ef/gw1KVGTxMkymecs'
    '9t6Kcm7/7tR6dlV/8T5gKUk8A/GWbwUY5zSgc9ZuSnWUvq/uC1I4Olx+wP67okTKjo0sHQEAmMf8o7fwj6LEw9bK0eqf13/UIw26'
    'MLdsTpzAY+XHkLVOLlPyMCYvxpjDS5pcr6xzBEucdBkU7OQfG8ftyQAlZKY83kEOa8+G9sXR166+FyCcfVLdFxy7X7w4KGC9vCw/'
    'ckp4bo/79gxMDeLoyOhAIJF6E6766i2TbsMPwHGXELZ5tQWCsYO4szEPTlPcaNx2Zv6MXn2QDtL6iX5xWIuU8IQBJGRb4CFfQrCR'
    'LRZN3T+b5uH+KkzU+Zwdlbk0B1VSpsK/gPAq+AeTrsQ8azvDu4s46BdkctdW/88c35tQzCmIrJvoqPw5uynywZ0xJ3T+jYGsv6Zv'
    '9zBPU5gcdXbb+PZedJpuNN0wBJ+wO5FGm1SqwasT9Gi842hT9T4QDtG14IPcwAqFc1qk8at3qbwCvKQfB8lJbxgUdqk8x1vQ0t/W'
    'hqRTR1B5n8wleONjYXYgAjtWehLT5vCdwasMzHSCgXsf7l/hXPO1RdAz/JpExw5cyXxhd/0caWYiLZ0zKTWVfOCS9dVPlNHeFxMW'
    'r6sA1MGIpzn6d55h+AQxaHL0JrqtnumlpMTWEwSFzXN0l7NCPtYkL9xuPl388JpRfD8gRJ/lV9OBHYahaDYoczxLz7SR140XMGRp'
    'qPfqpw+SVCbnQpNjigP3tQGMxwUcsSgKrOQr/rKYiqGvi2zyE01MnWGXttSQr0s8hFH3GQNs3YaUtXY/dlnXLfLa+CjOXpCiRZsD'
    'lfZdxzcBalMmYS7SS+FJMgSDSHzMB0qmDRrVS1qckzx1igvaAFaCVf1sQlt29Jg1zudAxUa9cJQE2TyCdrLhu9T+yF6tFbBpwjnj'
    'ZX9GHkQvrYBkznM6AWfnTWcXb2vSYtORGE1jFlVKPj+ZWUpvGDw+lx3oW9XPxBIdl37JbfyKM0DBLBY7wfPzor2VxJPeEvOAEL0S'
    'PGpgITu3FAMqKx1N6kVrvM+H5XErxA9gOWwm1ISW52oqtDZvEQGaFXn7Ru9g4lhEwqNsQzOBRMcf+RZ0gnAafvmsSzVUCdhQ/GSV'
    'xuZwGbBDKfB3Vsek3Yh24Naqb1wu2luka23mA65M92zIBFOTDvGu7BfUqg4c/DoOOX8g4JFXm49LDtvCxy/v/vWV87H3fmdyh/ag'
    'FH1OUCovlkD7deCi1nTOhJH9B3eFskXJ89fA/qFyZQygp4WAlY6d07X8l9x4Qey3WhCw+0CyNod41blavts9SkBNcPtWmkuJUzpH'
    'h5QLFah5Jg11Y/aX+N8eLtgJ0zBJIwEA4WwAAOY/dezu4etg5f6Hgg/0x5x+vMTpIt4RRmljvYnZjMccfetZB080T4SUDN85hWeF'
    'rxSDLFv6k8h/ua9LeqVg6PkN1jC5Z9mjwzoVUPFFoQpAqah/kj+HCiuKxzc7XKt1QITxhZvW2Rd1QgrfL0yTvRpBna6N6NoxSLEB'
    'Mq/DKT3DLC4Oz4eoGGvn1QM6+/WYJWhjKT2B/XYf92ub+2lix+fR5E/oTUVk4LMCCoZYE5KoRiVpZtj6SPZoaJOyNEiilmlkpPrF'
    'q3SzhnoJ8SxVmXGzU9Mqwpev+2jNKcaAEipf4H6m9lO4Kb3yOU1quJr0llp3JaqXyIEzykWCOz2xaKELLKKr/oCYCtPgdlyqeX6S'
    'd5KWiiw01CwTq5arCk8Uo3c6L4SXIATId0MbfE976b8xIk+9dle1S//w8TstmmhJhRoTLprrbJcMRUnqsKrR1GiZKpP7jq3QVkQX'
    'bj5kQgV5Llmik2Gdy9Z8BGKFYbeq+dzcNFRdX3WsNQdpJ0NVIgpxKwkdk6G7e+GjhD+t+lWc8s1yXjMxhaPyqFiAxBfmU4bYAYbC'
    'ONYALm+tOU+2X++Ty2lSkhU0iohNrb+2YL80UFisCwbN8ueqU6Bk4KkSKfkSOiB1uzMiMl96rOM3mOJ+ALUNRDvJh7YDxlfLaC6H'
    'hRBNjUeoYwJyTFc0ojI9QAHADoRnADrMawFIWc5Hm3Fti4RslI2FOAoF6m+QWbSfUiZAaCzDC/wIloJG06mUV5Sfpstypokj3WqM'
    'uwnyO93rjMoTOYq3Bpe5trYuz1m2OrV77HsPMt+DTbM7k/xSwGKft3PyX9rQSLqvPuvHUqHQ9DcSEw1y8WDzJcG6RFa1oLzmePGc'
    'wy7T3zxddTYL64BnJfOz3FBfqvHofb+zZCMsRIITNdWWsq3gGiCMBn0NjbdzRRcuvnsJm4fKkb1wIrfsua4KOxcKx1DHfMvmbazS'
    'A1imh9J8mIl1st71csJWHN78xuxuV1JRNL2hajI1on/M/FqG5mtbCb4W7zuGHxs8HSzugOciQxDaEBkItXGVfOT8q4mcgbPQgVJJ'
    'bQwq/KJANOqoUgCoJAsUf1TfQpOyEAQpXgtuDdomz8pWNNhfWss3xpYB5w7loOqRNbXuzWXHTCFRuDMue7TbXki1CUsE7/IazXpH'
    'lyPxnRRFbDWSGAltDLF8Q1bSfatucxrR2sf5fsCU6czqHVbD+H6BdsU8OF9kT2jiLUPtVKXTdMOWRRf2y0USDVJTzx8equbYZl4d'
    'mcIxCn4eaEkepDXni+2504O7Gc9bDLbd8Nr3vOAYyvyTmEKpy9PgYRY4dYgfFMkv6KQtvDqKUhP2HwnR9uK9GGXNLgKFlq5tsai2'
    'yN8XCjieEVpX64xVIbcwLR8VwnmRL3m0s4rGIHUZLVpWnorSegf8EFbkzMgb+SyofBi+0/NL3de2ENorJ3//WqdgSr/m3clp1uee'
    'CSq5h9KemTRxuQuLjIU+DnC8mSvBu5SO27Oj6lvnK5Pjh9ZHrytvNuGXJvgsCqmUJwrpOqFwLW9AlJakyR8hAxW7uLrDAJLcRISG'
    'kvWSgJ2ymXs1sBXli6NfBt0QA0YQXoL+UlAqUvCW+hsEpnULDE8nF+3ZHMDcsY2znO6xkVI7pzXx4ioFbBGaZwS+XHXz8txMwBht'
    'uQOxZgbK9Tjor6Ev8LpzJgBTZ37mLFDcec5slzXKIYtXncLPex7Q2dt21KtIu49japJjTEZ4cYk08829rKpcM71c9jok82q3Mqsq'
    'yLbW+cDaA7OQlFJ+pQWtgKh3EocjjlEq70TQn1cE+N1w/G20xQr69UAHBwD4wgMABP+KtrZmblaWmh5uYCebfwRdy+QVxT5OgsFj'
    'pJWCjS6lQxmZKSymuJAgMyxv8sUWoqyil+U7uVgcgYinpLG0GJb+kSn83LI4r9jPhFeuKL/KQ3dCdHtE7bWAsqGXyLhoGVBL41ir'
    '0K25lBMcJEXNpG+KaGn58iUTzEtLNIq7n/0iFNULPAPDa0fQBsvJoFmowq3vMEsXxbIZdDz7bD+hDfJWu1DIPsv4BsqnTqma8HK2'
    'vGr60GG/MMwRE8XMUKEco7qGOWttlWdqb5wfhumwhiAU6qnoUn2t6XniaLyGP1vjWpriu/PhfuCLrDTVgNjPGGKPI8b3raZrSfPy'
    'FmoePJ5h1t+UqmO9zxx0miq6Ero+cYzzeg0P1Cqp3m/qGsfUQ9rFnussX6w9wmruhXax/3ZRT8xtil89LSr4aVFxAShwls4W6m7O'
    'Lu4cFs5uVv8acvlvJ+UJcck9Sn2cJAPHoY/Sw50qsPhdKVjIyMmqRM0HH/ThZvb5IpoYr9tjFViVzrYklMGXo7vjKsmhMd3zBHUw'
    'Vm6TOcacINgck7hiZNK9Fataw5RSO2c2PpSC8vMHbVffJC4VPYvVSV6yOHxTBDVQGmduYa57lqnDAhZ9Y5I3M4cTOV35mYGmmcqC'
    'cBWg1LXjMx7F5rTGdzhpUbxJ3OGF6GmqkiO4HLMyyVA3IiaN0O5OrLiGIOOddzGaaN4TXd+4jlLHFqgTjjoJC2sdYWW5F1wBD4jd'
    'Ts/zbioK1Jc+kuTT/ojjRJjmK5mfaMPbe96EphzJJMXfn6XffHq2jLbKH2Wy7L7kfkuGQOGzGpZUMPjKN3Np+Z29VpFrG8qPYhOr'
    'OnpXxa23zUe/qK7a8/tCRCKvn3FlvqtlMk76dRHuA09AKnZLMUD8t/xLr5kGZj+RC/GpHML5K//MXFz+S78/kZPc6QTjJIi4Avg+'
    'C/FXFkQN7c23JfglGUnE9VQWSBstyNiCqJ0R2zW/NSZOFIzj5EuXioTdybUmkxk4CXm2iz+LosIGDlYWq7CgTPqk165RW6EKHLr/'
    '2CJtzzWiDDR9JbPpZtUZFldFU1crIoKTsqqEYkvNaLlmPkgUvRl9VkZco+UqYS+f3RtVLGXXl3P7gZOMveONYaj0m5wSGwodFPao'
    'u7LvZHVfXbXWHrO2jPkDTp2a2FH1YhOtwPE6Cs2p7+OxxG7gU0bfIbP6BAGjndBuuEgMR7VO3rCW6L8WYLJ4zUwuebIkYRhmJ5XN'
    'jP+BgDCBZWJHGm+MOPYwg+GKRSospVYRqZACT4duP6upyaqfep/q4njs2xZsq32VfifScWHu0t6dJaoqODbQzGIiZMKcytV6QqoD'
    'yMiyKh4dFbieVvDjvu+6/k150Mz4xejWvvDI5brHsglTAPcRzXIaT1ABzjLed6rYXSkkKPDcsRcW0lJyEuqo/JV4ZIwm6FuHCe9x'
    '4FygnaAIeRETUNTKmfH66HZE9/8TGg6eDfCfJgd/x9/MEf7u4N9nnP6KPw4N/jLx9Lvh73Mff6ID+X9Ngfxu/O/N9b8iFfUfxv+h'
    '1f67n987rn9iCP0/919/9/L7EcmfMCT52wOT3x38Xpv9CXqK3yq1301/32j8iWSav992/O7h37PqX7FNCwD8rxz7u/m/B8W/wobh'
    'L+b/CpHqSkjIf/yG9vQKfvpDAeY/Pv0PaqEflQ=='
)
STOCKS_TEMPLATE_Z = (
    'eNrtWYVXlOu+HrphBgaU7u4uRVI6pLtBugbpHAmlHTqlOxWkQboZQJCSbqRbULjsfc692+3x/AV3P7O+b96Zd/3eb82s5/mlmiIS'
    'MhiACkAHAADUAPODTBtjBAAgDhkAIACgIxpIOTu5Wzm5m2h6u1hBjDi8HB2ocpERmbIBiIB/8P8a5QlDKl1cQJlLue9S6+wKX96J'
    'o/PvQ/vwWZ6JfeyO7y21MMiytb3Len0DlMwhtBOswYd/8eU5HrF55+T4Afqqt1kdOzK4/6OWMakgZ0/fHn37A2KYm77eYTaYVJyb'
    '2MQk2jodkOJa36XOJ70ioVBOYkNIJBa0ljnXpw1a6m3ELtUvFu6f71hW0V4ECQ2WfAKujRNM2tky+xqfrrHLI0fS+H4h8jAuUKPW'
    '1WA2V290u05WbIMwNfBOmVogLnKFxbXiLowuoTa3CVIo85G8K4k4K9XvjbNnbfcz9PNpZ4qJPFO7bhIgtDFhN8gSD6aGTswA1Owj'
    'a4kqeJzg/t1PCPOUho46qRZu6FcIyLqXSC2bsmLjLFUe0jiyLRf0ZUmrCguyQAOK+gcahD6q7luQ+TkVjqOtI8tc3YEvQDtNpx8l'
    'gQMfqen8w/eX+3dEfffGNgxeHhwn7QTy3KICAHd3SAC1v8myTouL9ux+pXSvOqx7WZq4WTlAODn+uP8jx3/wpxxhyqpdXNhhh3Lf'
    'w/svpxbigJKKnhJyzdSaAUHyX/DqovPoSBfaGcmAmiQvkWQDWwO+D84vPIre7ae+WOUrj8QHi9J+8KwIS752fYHGwuCW9NS1fKUb'
    '5DF1PnWRKqvgzeTRGstS1lCcoziwRPv007F0DRDOoUOCQVBAFkb0ODVYv1dZb9H8qhJhSlJjvyKsul4wezcenh44nVS4g/PklbDS'
    '3kQqYT/E/PlspV+/A/X5NxItDRth22rzLDcRGm8TS4ePp9Lp7QQ//NhVMvrVafjwr3jgsn302eeB+rV8x0OZ3t2CGF1l/UcD0EjK'
    '4kWE34nkg5ctvP1eB+T3EsK7/8bLgdPT2c3e3NnZ/o+4la854DTPBWx9sP0E2CIKa2GKAQq7tFChpk32+3ADx8COoCS5xHxzNInb'
    'nKEcGVUUn+3D7XgRGBtjDKctywxdOO3jtlTvrq48LbIc0UK+5M6+0axoEIEmquGwv98L4fI67omwV0HS6lyUS7zRsSKHS+QcBfpK'
    'BYZUAOBcXw736+d6aWFsDD6qDEpBzxm0lLBT7Jx2pLnxt+O4CWS1Fz4YsTIYLuN3aFR1xL0nLirntCXhNVMA9tCYB7Xheuey1qa0'
    'oXIw2L1h4GdZQ6YqfLS62QboYSpctOHIp/mE3mkszF6rfgRZOZzhmiyL/1gH0RwugemPDlOIG9DvZF6Rz7tlVIDLPSBHIvmFBTPk'
    'cPsGs4Ivgu/cBHUPCFIs7gTTkCZYalclThZffZ5zKVsbXYmS3WtK4KCRd3u62qIOegoatwa6dCFSHr5kTnawlyoYcB2kPRLYe7rQ'
    'o/2cdqsGEcluKRpbA/rwc3xn0OTnyTsdbRQPzgQqc/dRsQJD7m3yOGAIEm0OReouNze1gtb6WpZg4wRwZT1BGsKhMqPExb/D28rF'
    'kxqlgtr1vuPbfs9G32kH3U2av8Ts5R7kgv0m8UfY1Ns92QvIiVKRZT3zrURJyObrd1TCVoCNa6tcKtwNLTsy0lDTx7uBQRGGcaLF'
    'eMVUuvWH6JjLfE4oWlmQmzES3Otop+ZnEN9ojwrvR1+qyA/xTDdmLiTef6Vwz7ylRc4zjFWApbkYXZPN9SkXn8Z8TShnibXwZcbL'
    'snk087UoCc4ZNniZgpZh4jadwX4eL+dGUOHUgL6OD/7sYvBwQWczGIuaA2sJB09pe82n2Svvi6iZHwWiWZGe8xZ5zq4wN6UzaDc5'
    'JOxo8sQsMu486plrOuJ786e52wBHOqOPMrp7hMK9ct7fiO3AQjI4ZXCm19u6OX6DJrVYz1+897xF/B3Xg8USkk/vV033uyQAdIR7'
    'rv8rJvzM+P+NDwj38QHh/71/VFdW7L6XP9ZtOJdnugchaNadk2ZP6yse+kAt8zwDNW/A2RIpS5OR7mdFTiTnMO/DkT6PS37cVSSC'
    '8w7W4gh8ZB8Ch0NRFOeR0xEkdPP9CgqoLAoB/t7u17J9LNw0CEGjGKyfLQsstHnFRE8cnldII33WOBHGZzfK9YLHDjJGPnjvH4dq'
    '14OuQzT2KqC19fVUaczWG3eNUvMXqG+h3pTjp8QY8o9wvAHj25PUrFcdMhfoJy3frZW9R+078q6xN8jKFClK+R/7hblThffLUgYy'
    'wyAbuanNWocr7pI3g8zt8ydsQ2eH1usDfVNLgN9Rxk8U2eP7PQ3U71P7h3+5R4iNlZU7hPPPN+4/WJORoOycwQUMO0y8pmRbeoA0'
    'UIiBmFtbViysWToh4FlF/FGfVGP+pqD0rtUC3aFgxIywO3yfG34T8zhuibKWRrRaJa0yWx6sgZjJlbiXBr29/tbQUNDtvahlmIqL'
    '6YMsezgUS3nSWkM6jegFDRklrD1vgz+E5KKMGFn6bHOpk5Y19lU6pnxlP7LzkmdN6j3G+WTo4U5neYEfVmLPbGrVrS21JfsKpefx'
    'tWfF3oL0p1X8jE2P9/sPOrcpQPYl+U9w1RRq+7PSRnXbtFMuqRs3oWRsWczGOvHDXAGF+QXVvalzsnLWeVunZ4cz5GvmDJlbgSCG'
    'RmsiDx6HZYzENrj6uwy9HQyPc5WZEWysIav3FeWY14wBj4mulDrZxRYKZ0z0NxO7yXH1QFgvJChhexBJvVS881Mas8NbewL49BPx'
    '4KMgEgz6nEfTvQ6d3YxkEW+2wzCC+0OTRa8QFagf8r5ol40G86/OS4SNiFgF2KmmxUrpBdbnQ9OcEwMFbqqo0j/nXeHH40zBtPoI'
    'hYKtIk6eNWWMVDVsWTmNZC0n5elMnx4h0OvpngousUFAm2LLliHCw1Y6vcLzOfzHJF09wj0w4V41awXTyX1vpKUGR8utV1AfrkuM'
    'x/PjAWShMYI/TB0dWwR9bD5c7SOmvaKNmu69Knnp27nZLvEN73eM2Smkb7C+D6YapH8Ug38yxt3GytHqX/c/ybKnN+JEKghse7At'
    'CvRVZZuFmRO/QVJMWhVwNZ9RiCArMbJLBnk2UjGLNhEO1IgH59qOKwYv+jDNocoFGU8UuabnKge3SIavK+jrazowol4/IHdgv1z7'
    'DncJa/LZlxgcowbBTsoJNTl1EKXfxcnyRRp0ZAYcTvgE5XfqhRDD5VhTgMSG8353rWVeUvR09OgXz92Q6qHSJX4WVjJh1VEbVlnx'
    '2Is4jXI1UFlQlTQiJcJCQkW5Nkt0IvgTmzixSvDe/kpcGPI5/4ApRKFlaJlbQ50zRInMZqJ71qx6vLgU5EYjqpQtNayPcPT66tnb'
    'R2oI5rosXuOYLJsE5Q7GRh2kPQyFSXvs+19TVWuqZoDR2jiqIDxrpbJW/dPBi6g2BK66V189mjOdXjyFA1weQgu1k3hG9J1b57Im'
    '2IL3pmXmMhVa1SHH9Nf2WDyC8/serXr95q9J4n7oG3ys0iGpq9BCcxYnMjH5OD1nkKnS1UEa1yNIdNTKOvJ0pIdUrdNGQF/cPvzC'
    'B+Wc2LJ/NuZBG+7RuQLC2zwqEuvxAj1s78KkHv2IQ8g4UhAqT7lN2CQdoxSZJNjTRQQItkf1erk8QdoMHgylH8EaUBszrIPiQbCJ'
    'uYsud79dVmU9kbm/hAOu9q5WVPtiKciffB+fcBM4WGbjcPb7tv88MOAH9/XajiAnZeBK3xDP7TSl2LeNLfgP8f7sRmnONr+T+feM'
    'nG3XZ5eHFL7LBoh4g0diyq+l6/tBc1vM29bYawoqqKt+otcYhaO4GQBHvJ1KBbLlCgxrMcP0ht5m1myvq6DpvktyPTx8bu3Jrm9P'
    'YSIfjUb10rGqEJxsjOmxLvv09p5z9Fp9EesNF1skzxCu3I+BFKd9ynZ3WJJ/RbtJ0ZXayT3wSvKanBK0On5AURBj5GnL1LAuFXrw'
    'bLJ30h4mRi4UzLdUK6VxNNRdxNswVzNyYDS5OVx0LiDs/iYOmOIdckiwmXIsQsGacS134To4iNr+WmuV4MSUppOnkpXQS4QhKs9J'
    'Ov9sv5FdfAn2ydm0WMe4/vCd/C5NaC4t5Uh6yimPW3qsCIYKpGqYT3FwBm8dXRKc97jS78jowPpVAOqTZYeS5kP11YabM0mX8N4Y'
    'uVPAuHNvbvGcyg9l24sm82EmzTXPHi8fEceO8XXF15kE9F7EBya6XvXHQvO0wK+RaPDmppvKA9S7b03NbMlwfcctFKK0dW8Th6Z1'
    'd9v4R/lR5MUYtIIFO/H0ZETP8IiUkZwLG2bHEhiP6pgOcDmIZvYkoGWxxQq4+BlSsUb8tCZsWBM10sLJXPOpVrx+MILaESH5nBGB'
    'eDMjOPYHCrlyD2/L5OnB9ytRUalgC95AFeIKW8TnVh88NvZTtCo0FUc2S7X5c1PVt4oFNIj9GopJ2EbLMYzQoYso5V+CQEZDuO8x'
    'rOkmPOohp5PsaeehTXIMQjShsbWLkWKlJIzKFlYkTykod4QPwZSJDfz8s/XLHkSMibNTSdXpPoeOLXzkTlvGE96+NOR62ioqSTl5'
    '2mPlVZ+RwKsthNhm5aFVtrjGyU3HXWxhzTlqGKQXRQzvMaYbBdNvq8s7lUPrbqCdKuT9oZrzugwCfMNlNMi61mEutHd25MM+zzBn'
    '5AKRmD9/pn54K8D8MabSfsBFTlLLw8O258uzh+LPFL7pglzjpGVtPvaaU768eVEMFQMluoia3Rf1QWV8jo6ng+yjMhOJnNXYo5UW'
    'SYwNTPUiMkWpDisMsc95UhhZK0B47qeDTgmi7SwMG5xyiW4P7+Ca41sYhg/KZeaQqL+sY0a5t31A5NDszMHcwMDxReRoVNoPsgn+'
    'quuFI4FyObDZThV+3T4irNiVz6/kb/e2V05NKFaTBn325TvL3EOw+dTq3js6PYl+aU15w1SDGrT1uOq2ymAc/w9oTMFqglP5TEio'
    'njy3X7ZoXqLWOLndlmTGKm+efkBrEq1mT1oI7DXO12a5LsjL3nl8o6TKz4pWJTwD956ci6jLPrb7MSzriJssJncXfBobETdLyXgW'
    'PLd1o2YA+v7ZdJ4V+Zn/gACF3AM5Awq0MaFZGVKltARH3YiDi855poY3HCILxCb9E4I77nDbPT3I5juI2/H5wta3KCPdmZoXjZ/O'
    'U0hgF5YRuxc2Iv0P+1JM6gafPDru8Hc5EzA8jk2FXdjdIRgedySYBdIFrdeP8hsI3v0+9x1qS2i939G/D004/wpLEHdvByvIn1We'
    'luIfVd7Cg21y9ANChYgN/bD87BhaKnFMsBymu6JignII5ctco0aZaaN13FapZKMz3NFokYTvb97kssOihclwllpSBfPjI59i1loX'
    'buoXCAmdcpuXjtHrnIIDG4ZaQU/rCkrzJVmTVnHKjmUurrXU56NN67F62RDRtYq8zPbdlOSM2FLyz1ONeVBMWBzp6qr5IeqcOHlW'
    '+7jyEpJLlPjyjZ3knbpEd0g0JY0m7K2SQ/R1fr0o9elEWLR6UVVbCqQiBOJ1GKi14spcfNR2w2LyX/1hsied2/o6F9gurytZjKuL'
    '3C3wCfTJ3gC+ectJSH8/yr/ofURgK45tAGGkHIUpsBrkSVYloHAHF9t3XBnvqLJ4vs14HzkIu+bV10DIAsSzMdeOoerF4YpM+4AT'
    'yyMb8qFwbE8zwkRDBxHPbbKKuWahgZzLUXmy2AX1LmqO7mCtbfQgWkVxsaGoQbOXHhcL1hg7hEr6aJ96f9D6OG0zoOctIkwwDMNS'
    'BeiVLmoofXWS0LX1qOyu/Fa0y5KPRD99hl7rqbuJTEdg6iiguXFlZ0AxXL8W3lm8gC5oylVYcuy/SDVvkK3E8CXAnE0lN653vfKv'
    'xb3pqS4uUTlGqJG9CTmjfuzmU+R143+zdrxyPH8xvdZ1wag0hos5om2oW3krTlY9tDmDucRstkDokO7ej0rOrCej07lILlZ4ZdNu'
    'QW8ycAU8z6qqc6RW96t1zjDvGNswjW4tMRs2lWHt0vi+YXfCkGW8kSN4wkjr7DJKwxnDoMFJYqhS+OnRhdTdif0htVcH71ibgR7i'
    'AwdDLC+24coZo9f1siYRvukxAaJl4s3wx7jht/NMR63fv+C1dMTFtIwfPTo5YUIv6upYZxnMo7jcToWHqkKzfb3Ivtk4NFpCy1q1'
    'fUOvjYEYHwKZoXuJVH1PQvcEf5uw7+zgHfTfr5bvL/C/eW5j5mZlqeHuZuv0/E+6S8dIKCBzA2UuoZ7odZ4To5LSsGHJI2SfoDEj'
    'FTSRxA9l+u5FTobN52AazFyu58Vtb0Dg5LvWu5XmEWWKYX6VDExvIUN+07i5Cfo5nwahJ6JCqF34JZFS1Gcukdjp1e1bKT2T7DXh'
    'xpaPapLmKSDrWsRvShvZNGLU12rrHqk8FD0A0eN5LPDJCvRJm87xxHvpvkxlNhrxuk5+uQbOQPafSN5QefKiyHlUweUi/K5pS6H9'
    'zMJ78nIjwHtMZ+GHp4P/w7bfdnKwFwd0le93rO5VDrqvbi2dLdTcnF0gnBbOblb/nkH8U9TeIwomoRrCBQ45ZLhFmxBNgMISAenF'
    's14uBATcJM7KN0n0ExO1WkmBzsFGlnlosf68P0ROJxz8gdGXKHOTFcMgDMn1YEv2KqvEvGS3taq452yJGQIVIWTnpmNNDS39KQp6'
    'ZSvy9Zi1FR1eMXTKg5oxF59LwRZdF1TFGBlSIq7TdhIVoruYrINiNihCmF3IWNUJGorHgLMpJWlZuue86v671sguYTkICBMkSojQ'
    'wBaiWq5A44eJoRqTH3QqP3EfwEZm6UYPXpY8t5h+IfEgltswALr0IRZuodWe1FX5MJtmjc2KpNjxBfeZzo+cgSNzIbbqnF6nhUpP'
    '/qP5tpmJwtINpD26bey7z+SQcq7gYF8OTREtIeaq4wX/RgkZ8NPXqpJPWpjlYb3yPoTtePC3C5SSKkiu2Md45gkJ6z5UsCmoFyLY'
    '4uA09pkf0u84SFO0vht9T7A/+i/Anzlo5uLyDwX/QgZsRIWUGxx6Kecf/uaymyACGPHoKWGtucSUnPwMKTyzu7NGti352YTR7Al6'
    'C3qsxOIrUV4aJQWdhYW3eWvwPu0H6XVwErltc6Zur4RIbGh0AdaQJNvmkxi4TJilpK0fttor9uyGMZOYSb4eEnzhj1HsiETmMpqq'
    '+dLN0LoOUBWSc2nK57AGZUXiskG9hogLM5zgdfmst/IzwBD8wTUfZyafPnmpO3v9p/MnK/t+BrzV2ku7c6L2r5xLAkXSaXoj3h2S'
    'YhkPrKhzL2DvSbnVTjXCurRHyo9dBnqbeCgkBmKDm1A/hQnwc+Ro4yiTVIM1wg4E+zxo3om+HFsF53IPpIpHTQ1eF5b5RyecfT39'
    'OnQAP3C9zKfDujbTwa3rmsvcdWVcXlWbITmjahGSzhA9CWovLZE/w1s9jmuw2Pb2Jcu3OTwmMPG0EtvhPCR9cOD6DL6WSO0FP3Ap'
    'tmaNz15vuJw9QNtNs1Bs4280TK0OOTE69R5vO3O8yzy/ckgIHPkGQuOlfyJWGfB/FEZAZAf8t3Hur/jNcPfXA/4+ePoZyfeP/GkM'
    '9avhr834v9CC+h+t+V+N/97d/BnFGH8a/5de56/n/Nry+gvzWP+9AfbrKb+2Qf4CDu5vmyL/8XN+SVj/Qj74l/T1P579Sw7wk+t/'
    '8PuM4NcT/h5Lf0bY/V/yH5H1V/O/u8GfgUn6k/m/naKaIgrqn3v3r6B7ixHyPz79D8deOgI='
)

REQUIRED_FOLDERS = ["Chrome_Profile"]

REQUIRED_FILES = {
    "List_podbora.xlsx": LIST_PODBORA_TEMPLATE_Z,
    "stocks.xlsx": STOCKS_TEMPLATE_Z,
}

REQUIRED_PACKAGES = {
    "fitz": "PyMuPDF",
    "pymupdf": "PyMuPDF",
    "PIL": "Pillow",
    "openpyxl": "openpyxl",
    "playwright": "playwright",
    "win32com": "pywin32",
    "keyring": "keyring",
}

def setup_folders_and_files():
    """Создаёт только нужную папку и восстанавливает обязательные Excel-файлы."""
    try:
        base = Path(__file__).parent
        for folder in REQUIRED_FOLDERS:
            (base / folder).mkdir(parents=True, exist_ok=True)
        for filename, compressed_template in REQUIRED_FILES.items():
            target = base / filename
            if not target.exists():
                target.write_bytes(zlib.decompress(base64.b64decode(compressed_template)))
                print(f"✓ Восстановлен отсутствующий файл {filename}")
    except Exception as e:
        print(f"Не удалось подготовить папки/Excel-файлы: {e}")

def install_package(package):
    print(f"Установка {package}...")
    subprocess.check_call(
        [sys.executable, "-m", "pip", "install", package]
    )

def check_python_modules():
    for module, package in REQUIRED_PACKAGES.items():
        try:
            importlib.import_module(module)
            print(f"✓ {package}")
        except ImportError:
            install_package(package)

def setup_playwright():
    try:
        subprocess.check_call(
            [
                sys.executable,
                "-m",
                "playwright",
                "install",
                "chromium"
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL
        )
        print("✓ Playwright Chromium")
    except Exception:
        pass

setup_folders_and_files()

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
# Сначала устанавливаем/проверяем зависимости, и только потом импортируем Playwright.
check_python_modules()

from playwright.sync_api import sync_playwright
from playwright.async_api import async_playwright

setup_playwright()


# ============================================================
# AUTO CHROME START: запуск Chrome с remote debugging
# ============================================================

def find_chrome():
    paths = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]

    for p in paths:
        if os.path.exists(p):
            return p

    return None


def ensure_chrome_debug():
    """
    Проверяет порт 9222.
    Если Chrome не запущен — запускает профиль WB Loader.
    """
    start_url = "https://seller.wildberries.ru/"

    def open_start_page_in_existing_chrome():
        """Если специальный Chrome уже работает, переводим его на стартовую страницу WB."""
        try:
            with sync_playwright() as playwright:
                browser = playwright.chromium.connect_over_cdp("http://127.0.0.1:9222")
                context = browser.contexts[0] if browser.contexts else browser.new_context()
                page = None
                for ctx in browser.contexts:
                    for candidate in ctx.pages:
                        if "seller.wildberries.ru" in (candidate.url or ""):
                            page = candidate
                            break
                    if page:
                        break
                if page is None:
                    page = context.new_page()
                if page.url.rstrip("/") != start_url.rstrip("/"):
                    page.goto(start_url, wait_until="domcontentloaded", timeout=45000)
        except Exception as exc:
            print("Не удалось открыть стартовую страницу WB в уже запущенном Chrome:", exc)

    try:
        s = socket.socket()
        s.settimeout(0.5)
        s.connect(("127.0.0.1", 9222))
        s.close()
        print("✓ Chrome Debug уже запущен")
        open_start_page_in_existing_chrome()
        return True

    except Exception:
        pass

    chrome = find_chrome()

    if not chrome:
        print("❌ Chrome не найден")
        return False

    profile = str(Path(__file__).parent / "Chrome_Profile")

    try:
        subprocess.Popen([
            chrome,
            "--remote-debugging-port=9222",
            f"--user-data-dir={profile}",
            start_url,
        ])

        print("✓ Chrome запущен в режиме WB Loader")

        for _ in range(15):
            time.sleep(1)
            try:
                s = socket.socket()
                s.settimeout(0.5)
                s.connect(("127.0.0.1", 9222))
                s.close()
                print("✓ Chrome подключен к порту 9222")
                return True
            except Exception:
                pass

    except Exception as e:
        print("Ошибка запуска Chrome:", e)

    return False


# Chrome не запускается автоматически при старте WB Loader.
# Проверка/подключение выполняется по запросу пользователя.

CHROME_URL = "http://127.0.0.1:9222"
WAIT = 0.7
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HISTORY_FILE = os.path.join(BASE_DIR, "photo_history.json")
DIALOG_HISTORY_FILE = os.path.join(BASE_DIR, "dialog_history.json")

# Отдельная история выбора путей для каждого блока интерфейса.
# Это нужно, чтобы окно выбора в каждом разделе открывалось в своей последней папке.
dialog_history = {
    "photo_folder": "",
    "stock_dir": "",
    "print_pdf_dir": "",
}

def load_dialog_history():
    global dialog_history
    try:
        if os.path.isfile(DIALOG_HISTORY_FILE):
            with open(DIALOG_HISTORY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                for key in dialog_history:
                    value = data.get(key)
                    if isinstance(value, str):
                        dialog_history[key] = value
    except Exception:
        pass

def save_dialog_history():
    try:
        with open(DIALOG_HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(dialog_history, f, ensure_ascii=False, indent=2)
    except Exception as e:
        try:
            log("Не удалось сохранить историю выбора папок: " + str(e))
        except Exception:
            pass

load_dialog_history()

# Папка фото восстанавливается автоматически, если она всё ещё существует.
_saved_photo_folder = dialog_history.get("photo_folder", "")
photo_folder = _saved_photo_folder if os.path.isdir(_saved_photo_folder) else ""
stock_file = ""
stock_output_file = ""

# Пути для сборки принтов
DEFAULT_PRINT_SOURCE_DIR = r"C:\Users\MalginHefner\Desktop\каталог"
DEFAULT_PRINT_DEST_DIR = r"C:\Users\MalginHefner\Desktop\для работы\товары"
PRINT_PATHS_FILE = os.path.join(BASE_DIR, "print_paths.json")

PRINT_SOURCE_DIR = DEFAULT_PRINT_SOURCE_DIR
PRINT_DEST_DIR = DEFAULT_PRINT_DEST_DIR

def load_print_paths():
    """Загружает сохранённые пути. Если файла нет — используются стандартные."""
    global PRINT_SOURCE_DIR, PRINT_DEST_DIR
    try:
        if os.path.isfile(PRINT_PATHS_FILE):
            with open(PRINT_PATHS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            PRINT_SOURCE_DIR = data.get("source", DEFAULT_PRINT_SOURCE_DIR) or DEFAULT_PRINT_SOURCE_DIR
            PRINT_DEST_DIR = data.get("dest", DEFAULT_PRINT_DEST_DIR) or DEFAULT_PRINT_DEST_DIR
    except Exception:
        PRINT_SOURCE_DIR = DEFAULT_PRINT_SOURCE_DIR
        PRINT_DEST_DIR = DEFAULT_PRINT_DEST_DIR

def save_print_paths():
    """Сохраняет выбранные пути между запусками программы."""
    try:
        with open(PRINT_PATHS_FILE, "w", encoding="utf-8") as f:
            json.dump({"source": PRINT_SOURCE_DIR, "dest": PRINT_DEST_DIR}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        try:
            log("Принты: не удалось сохранить пути: " + str(e))
        except Exception:
            pass

load_print_paths()
print_pdf_path = ""
print_pdf_paths = []  # Несколько листов подбора от разных ИП

# Photoshop Action для ручной обработки уже собранных принтов.
# На скриншоте набор называется «Отпечаток 1», операция — «Споты».
PHOTOSHOP_ACTION_SET = "Определить 1"
PHOTOSHOP_ACTION_NAME = "Споты"
PHOTOSHOP_PRINT_EXTENSIONS = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".psd", ".bmp"}

paused = False
stopped = False
current_position = 0
photo_history = {}
photo_mode = 'instant'
start_time = None
chrome_status = None
yandex_status = None


def set_wb_buttons_state(enabled):
    try:
        state = "normal" if enabled else "disabled"
        start_btn.config(state=state)
        stock_upload_btn.config(state=state)
        main_photo_btn.config(state=state)
    except:
        pass


def check_chrome_connection():
    try:
        s = socket.socket()
        s.settimeout(1)
        s.connect(("127.0.0.1", 9222))
        s.close()
        chrome_status.config(text="Chrome: подключен ✅", fg="green") if chrome_status else None
        set_wb_buttons_state(True)
        log("Chrome подключен к порту 9222 ✅")
        return True
    except:
        try:
            chrome_status.config(text="Chrome: не подключен ❌", fg="red") if chrome_status else None
            set_wb_buttons_state(False)
        except:
            pass
        return False


def start_yandex():
    try:
        yandex_paths = [
            r"C:\Users\%USERNAME%\AppData\Local\Yandex\YandexBrowser\Application\browser.exe",
            r"C:\Program Files\Yandex\YandexBrowser\Application\browser.exe",
            r"C:\Program Files (x86)\Yandex\YandexBrowser\Application\browser.exe"
        ]

        yandex_path = None
        for p in yandex_paths:
            p = os.path.expandvars(p)
            if os.path.exists(p):
                yandex_path = p
                break

        if not yandex_path:
            log("Яндекс Браузер не найден ❌")
            return

        subprocess.Popen([yandex_path])

        log("Запуск Яндекс Браузера...")
        try:
            yandex_status.config(
                text="Яндекс: запущен ✅",
                fg="green"
            )
        except:
            pass

    except Exception as e:
        log("Ошибка запуска Яндекс Браузера: " + str(e))


def start_chrome():
    if check_chrome_connection():
        log("Chrome уже запущен ✅")
        return

    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"

    try:
        subprocess.Popen([
            chrome_path,
            "--remote-debugging-port=9222",
            r"--user-data-dir=C:\ChromeDebug"
        ])

        log("Запуск Chrome с remote-debugging...")

        for _ in range(10):
            time.sleep(1)
            if check_chrome_connection():
                try:
                    subprocess.Popen([
                        chrome_path,
                        "--remote-debugging-port=9222",
                        r"--user-data-dir=C:\ChromeDebug",
                        "https://seller.wildberries.ru/"
                    ])
                    log("Открыт сайт WB именно в Chrome ✅")
                except Exception as e:
                    log("Ошибка открытия WB в Chrome: " + str(e))
                return

        log("Chrome запущен, но подключение не найдено ❌")

    except Exception as e:
        log("Ошибка запуска Chrome: " + str(e))


def set_status_color(color, text=None):
    try:
        status_frame.config(bg=color)
        state_label.config(bg=color)
        if text:
            state_label.config(text=text, bg=color)
    except:
        pass


def update_time_info(done, total):
    global start_time
    try:
        if start_time is None:
            return

        elapsed = time.time() - start_time

        if done > 0:
            avg = elapsed / done
            remain = avg * (total - done)

            elapsed_text = time.strftime("%M:%S", time.gmtime(elapsed))
            remain_text = time.strftime("%M:%S", time.gmtime(remain))

            time_label.config(
                text=f"⏱ Время: {elapsed_text}   ⏳ Осталось: ~{remain_text}"
            )
    except:
        pass


def update_progress_bar(done, total):
    try:
        progress_bar.delete("all")
        if total:
            available_width = max(1, progress_bar.winfo_width())
            available_height = max(6, progress_bar.winfo_height())
            width = int(available_width * max(0, min(total, done)) / total)
            if width > 0:
                progress_bar.create_rectangle(
                    0, 0, width, available_height,
                    fill="#7CFC00",
                    outline=""
                )
        progress_label.config(text=f"Обработано: {done} / {total}")
        update_time_info(done, total)
        root.update()
    except:
        pass


def log(msg):
    try:
        text = str(msg)
        upper = text.upper()

        # Ошибки всегда выделяем красным, успешные действия — зелёным.
        error_markers = (
            "❌", "ОШИБКА", "ОШИБКИ", "НЕ УДАЛОСЬ", "НЕ УДАЛАСЬ",
            "НЕ ПОДКЛЮЧЕН", "НЕ ПОДКЛЮЧИЛСЯ", "НЕ НАЙДЕН", "НЕ НАЙДЕНО",
            "НЕ НАЙДЕНА", "ИСКЛЮЧЕНИЕ", "FAILED", "TRACEBACK",
        )
        success_markers = (
            "✅", "ГОТОВО", "УСПЕШНО", "ПОДКЛЮЧЕН", "ПОДКЛЮЧЕНО",
            "ЗАПУЩЕН", "ЗАПУЩЕНО", "ЗАГРУЖЕНО:", "СОХРАНЕНО",
            "СОХРАНЕН", "ОБНОВЛЕН", "ОБНОВЛЕНО", "ПОДТВЕРЖДЕНО",
            "ПОЛНОСТЬЮ ЗАВЕРШЕНЫ", "УСТАНОВЛЕНО",
        )

        if any(marker in upper for marker in error_markers):
            tag = "log_error"
        elif any(marker in upper for marker in success_markers):
            tag = "log_success"
        else:
            tag = "log_info"

        log_box.insert(tk.END, text + "\n", tag)
        log_box.see(tk.END)
    except Exception:
        pass

    try:
        if "Пауза включена" in msg:
            update_photo_control(state="пауза", paused=True)
        elif "Продолжение" in msg:
            update_photo_control(state="загрузка", paused=False)
        elif "Загрузка полностью остановлена" in msg:
            update_photo_control(state="остановлено")
        elif "Загружено:" in msg:
            update_photo_control(state="загрузка")
    except:
        pass

    try:
        status_bar.config(text=msg)
    except Exception:
        pass



########################################################################################
# BEGIN SOURCE: 02_photo_stock.py
########################################################################################

# Фото WB, главное фото, управление загрузкой и STOCK
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

def find_photo(color, article, na_index=None):
    """
    Поиск фото для разных типов товаров.

    Футболки и прежние линейки сохраняют старую привязку:
    FU-.../BL -> BL (номер).png
    FU-.../WH -> WH (номер).png

    Термонаклейки NA- используют нумерованный набор:
    первый артикул NA -> 1 (1).png, второй -> 1 (2).png и т.д.
    Порядковый номер передаётся из полного списка вариантов WB,
    поэтому фильтр диапазона не сдвигает соответствие.
    """
    folder = globals().get("photo_folder", None)
    if not folder:
        folder = globals().get("PHOTO_FOLDER", None)
    if not folder:
        return None

    article = str(article or "").strip().upper()
    color = str(color or "").strip().upper()

    # Термонаклейки: ищем строго файл с номером позиции.
    # Не затрагиваем BL/WH-поиск для футболок.
    if article.startswith("NA-"):
        if na_index is None:
            return None
        try:
            na_index = int(na_index)
        except (TypeError, ValueError):
            return None
        if na_index < 1:
            return None

        supported_ext = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
        candidates = []
        try:
            for f in Path(folder).iterdir():
                if not f.is_file() or f.suffix.lower() not in supported_ext:
                    continue
                # Принимаем ровно "1 (N)" и "1(N)", без случайных совпадений.
                m_file = re.fullmatch(r"1\s*\(\s*(\d+)\s*\)", f.stem, flags=re.IGNORECASE)
                if m_file and int(m_file.group(1)) == na_index:
                    candidates.append(f)
        except Exception:
            return None

        if candidates:
            candidates.sort(key=lambda p: (p.suffix.lower() != ".png", p.name.lower()))
            return str(candidates[0])
        return None

    # Старая логика BL/WH для футболок оставлена без изменения.
    m = re.search(r"(\d+)$", article)
    if not m:
        return None
    number = m.group(1)

    files = list(Path(folder).glob("*"))
    for f in files:
        name = f.stem.upper()
        if f"{color} ({number})" in name:
            return str(f)
        if f"{color}({number})" in name:
            return str(f)
    return None


def click_visible_text(page, text, timeout=5000):
    """Кликает только по ВИДИМОМУ элементу с точным текстом."""
    locator = page.get_by_text(text, exact=True)

    try:
        count = locator.count()
    except Exception:
        count = 0

    for i in range(count):
        item = locator.nth(i)
        try:
            if item.is_visible():
                item.scroll_into_view_if_needed(timeout=timeout)
                item.click(timeout=timeout)
                return True
        except Exception:
            continue

    return False


def click_visible_variant(page, article, color, timeout=5000):
    """Выбирает вариант WB по артикулу/цвету, включая скрытые DOM-дубликаты.

    WB иногда держит карточки вариантов в DOM, но делает часть из них невидимой.
    Поэтому сначала кликаем обычную видимую карточку, а если её нет —
    вызываем DOM click() по карточке с нужным артикулом. Для React это
    надёжнее, чем ждать видимость скрытого дубликата.
    """
    article = str(article or "").strip().upper()
    color = str(color or "").strip().upper()
    target = f"{article}/{color}" if color else article
    target_compact = re.sub(r"\s+", "", target)

    selectors = [
        "div[class*='Variant-item-view']",
        "[class*='Variant-item-view']",
        "[class*='Variant-item']",
    ]

    # 1) Сначала пытаемся нажать обычную ВИДИМУЮ карточку.
    for selector in selectors:
        try:
            cards = page.locator(selector)
            count = cards.count()
        except Exception:
            continue

        for i in range(count):
            card = cards.nth(i)
            try:
                txt = " ".join((card.inner_text() or "").upper().split())
                compact = re.sub(r"\s+", "", txt)
                if target_compact not in compact:
                    continue
                if not card.is_visible():
                    continue
                card.scroll_into_view_if_needed(timeout=timeout)
                card.click(timeout=timeout)
                return True
            except Exception:
                continue

    # 2) WB может оставить нужную карточку скрытой/виртуализованной.
    # Ищем её ВО ВСЁМ DOM и инициируем нативный DOM click().
    try:
        clicked = page.evaluate(r"""
        ({article, color}) => {
            const norm = s => (s || '').replace(/\s+/g, '').toUpperCase();
            const wanted = norm(color ? `${article}/${color}` : article);
            const all = Array.from(document.querySelectorAll('*'));

            // Сначала ищем карточки варианта, даже если они сейчас невидимы.
            const cards = all.filter(el => {
                const cls = String(el.className || '');
                if (!(cls.includes('Variant-item-view') || cls.includes('Variant-item'))) return false;
                return norm(el.innerText).includes(wanted);
            });

            // Берём самый компактный подходящий контейнер.
            cards.sort((a, b) => (a.innerText || '').length - (b.innerText || '').length);
            if (cards.length) {
                const card = cards[0];
                try { card.scrollIntoView({block:'center'}); } catch (_) {}
                card.dispatchEvent(new MouseEvent('mousedown', {bubbles:true, cancelable:true, view:window}));
                card.dispatchEvent(new MouseEvent('mouseup', {bubbles:true, cancelable:true, view:window}));
                card.click();
                return true;
            }

            // Запасной вариант: находим текст артикула и поднимаемся к кликабельному предку.
            const nodes = all.filter(el => norm(el.innerText).includes(wanted));
            nodes.sort((a, b) => (a.innerText || '').length - (b.innerText || '').length);
            for (const el of nodes.slice(0, 20)) {
                let node = el;
                for (let depth = 0; depth < 10 && node; depth++, node = node.parentElement) {
                    const cls = String(node.className || '');
                    if (cls.includes('Variant-item-view') || cls.includes('Variant-item') ||
                        node.getAttribute('role') === 'button' || node.tagName === 'BUTTON') {
                        try { node.scrollIntoView({block:'center'}); } catch (_) {}
                        node.dispatchEvent(new MouseEvent('mousedown', {bubbles:true, cancelable:true, view:window}));
                        node.dispatchEvent(new MouseEvent('mouseup', {bubbles:true, cancelable:true, view:window}));
                        node.click();
                        return true;
                    }
                }
            }
            return false;
        }
        """, {"article": article, "color": color})
        if clicked:
            page.wait_for_timeout(450)
            return True
    except Exception:
        pass

    return False


def scan_variants(page):
    """
    Поиск вариантов товара.
    Поддерживает старый формат AU и новые артикулы FU/WP/SHO/SB/NA.
    """
    variants = {}

    texts = page.locator("text=/FU-|WP-|SHO-|SB-|NA-|AU/").all_inner_texts()

    for text in texts:
        t = text.upper()

        # Новый формат: FU-TRHS22/BL, WP-XXXX/WH, NA-NGPR91 и т.п.
        m = re.search(r"((?:FU|WP|SHO|SB|NA)-[A-Z0-9_-]+)\s*/?\s*(BL|WH)?", t)
        if m:
            article = m.group(1)
            color = m.group(2) or ""
            variants[(article, color)] = text
            continue

        # Старый формат AU123/BL
        m = re.search(r"(AU\d+).*?(BL|WH)", t)
        if m:
            variants[(m.group(1), m.group(2))] = text

    return variants


def safe_save_history(data):
    import tempfile
    try:
        temp_file = HISTORY_FILE + ".tmp"
        with open(temp_file, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(temp_file, HISTORY_FILE)
        return True
    except Exception as e:
        log("Ошибка безопасного сохранения истории: " + str(e))
        return False


def save_photo_history(key, img):
    global photo_history
    photo_history[key] = img
    try:
        if safe_save_history(photo_history):
            log("photo_history обновлен ✅")
    except Exception as e:
        log("Ошибка обновления photo_history: " + str(e))


def get_photo_mode():
    return mode_var.get()


def clear_photo_history():
    global photo_history
    photo_history = {}
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump({}, f, ensure_ascii=False, indent=2)
        log("photo_history.json очищен для новой карточки ✅")
    except Exception as e:
        log("Ошибка очистки истории: " + str(e))


def upload_process():
    global start_time
    start_time = time.time()
    try:
        clear_photo_history()

        with sync_playwright() as p:
            log("Подключение к Chrome...")

            browser = p.chromium.connect_over_cdp(CHROME_URL)

            page = None
            for pg in browser.contexts[0].pages:
                if "seller.wildberries.ru" in pg.url:
                    page = pg
                    break

            if not page:
                log("WB не найден")
                return

            variants = scan_variants(page)
            log(f"Найдено вариантов: {len(variants)}")

            # Номер фото термонаклейки берём из цифрового окончания артикула:
            # NA-NGPR99 -> 1 (99).png, NA-NGPR91 -> 1 (91).png.
            # Не используем порядковый номер карточки в выдаче WB.
            na_photo_index_by_article = {}
            for (variant_article, _variant_color) in variants.keys():
                if variant_article.startswith("NA-"):
                    match_na_number = re.search(r"(\d+)$", variant_article)
                    if match_na_number:
                        na_photo_index_by_article[variant_article] = int(match_na_number.group(1))

            if na_photo_index_by_article:
                log(f"Найдено термонаклеек NA-: {len(na_photo_index_by_article)}")

            selected_variants = list(variants.items())

            # Фильтр диапазона фото
            try:
                if range_var.get():
                    start = int(start_var.get())
                    end = int(end_var.get())
                    selected_variants = selected_variants[start-1:end]
                    log(f"Диапазон фото включен: {start}-{end}")
            except Exception:
                log("Ошибка диапазона фото, используется полный список")

            total = len(selected_variants)
            done = 0

            for (article, color), text in selected_variants:
                    global current_position
                    if stopped:
                        return
                    current_position += 1

                    while paused:
                        if stopped:
                            log("Загрузка остановлена")
                            return
                        time.sleep(0.5)
                    if stopped:
                        log("Загрузка остановлена")
                        return
                    done += 1
                    update_progress_bar(done, total)
                    try:
                        progress_label.config(text=f"Обработано: {done} / {total}")
                        update_time_info(done, total)
                    except:
                        pass

                    if (article, color) not in variants:
                        log(f"{done}/{total} {article}/{color} не найден")
                        continue

                    log(f"{done}/{total} Выбор: {text}")


                    if not click_visible_variant(page, article, color):
                        log(f"{done}/{total} Видимый вариант не найден: {article}/{color}")
                        continue
                    time.sleep(WAIT)

                    na_photo_index = na_photo_index_by_article.get(article) if article.startswith("NA-") else None
                    photo = find_photo(color, article, na_index=na_photo_index)

                    if not photo:
                        log(f"Нет файла: {color} ({article})")
                        continue

                    # Запоминаем количество фото до загрузки
                    before_count = page.locator("[data-testid^='card-media-photo-']").count()

                    page.locator('input[type="file"][multiple]').first.set_input_files(photo)

                    log(f"Загружено: {os.path.basename(photo)}")

                    # Ждем появления нового фото
                    new_photo = None
                    for _ in range(10):
                        time.sleep(1)
                        photos = page.locator("[data-testid^='card-media-photo-']")
                        if photos.count() > before_count:
                            new_photo = photos.nth(photos.count() - 1)
                            break

                    if new_photo:
                        try:
                            log("Новое фото найдено ✅")

                            # Сохраняем ID фото для будущей вкладки "Главное фото"
                            try:
                                img_src = new_photo.get_attribute("src")
                                if img_src:
                                    media_id = img_src.split("/filelocal/")[1].split("/")[0]
                                    save_variant_history(text, media_id)
                                    log(f"{text}: фото сохранено в историю: {media_id}")
                            except Exception as e:
                                log("Не удалось сохранить ID фото: " + str(e))

                            # Переходим к контейнеру фото
                            photo_block = new_photo.locator("xpath=ancestor::*[contains(@class,'Media-render-photo')]").first

                            if get_photo_mode() == "instant":
                                photo_block.locator("button[aria-label='actions']").click()
                                time.sleep(0.5)

                                page.get_by_text("Сделать главной", exact=True).click()

                                log("Фото сделано главным, проверяем...")
                            else:
                                log("Режим: только загрузка. Главное фото будет обработано отдельно.")

                            for _ in range(10):
                                time.sleep(0.5)
                                if page.locator("[data-testid='card-media-photo-0']").count():
                                    log("Главное фото подтверждено ✅")
                                    break

                        except Exception as e:
                            log("Ошибка с этим фото: " + str(e))
                            log("Продолжаем следующий вариант")
                    else:
                        log("Новое фото не найдено, пропускаем этот вариант и продолжаем")

                    time.sleep(WAIT)

            log("ГОТОВО!")

    except Exception as e:
        log("Ошибка: " + str(e))


def set_main_only():
    threading.Thread(target=main_only_process).start()


def save_variant_history(variant_name, media_id):
    try:
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except:
        data = {}

    data[variant_name] = media_id

    if safe_save_history(data):
        log(f"История обновлена: {variant_name} ✅")


def main_only_process():
    try:
        with sync_playwright() as p:
            log("Запуск режима: только главное фото...")

            browser = p.chromium.connect_over_cdp(CHROME_URL)

            page = None
            for pg in browser.contexts[0].pages:
                if "seller.wildberries.ru" in pg.url:
                    page = pg
                    break

            if not page:
                log("WB не найден")
                return

            log("История фото загружена")
            log("Поиск фото и установка главных...")

            try:
                with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                    history = json.load(f)
            except Exception:
                log("Файл photo_history.json не найден")
                return

            for key, media_id in history.items():
                try:
                    log(f"{key}: поиск фото {media_id}")

                    img = page.locator(f"img[src*='/{media_id}/']").first

                    if img.count() == 0:
                        log(f"{key}: фото не найдено")
                        continue

                    # Берем именно сортируемый блок фото
                    photo_block = img.locator(
                        "xpath=ancestor::*[@aria-roledescription='sortable']"
                    ).first

                    photo_block.hover()

                    photo_block.locator(
                        "button[aria-label='actions']"
                    ).wait_for(timeout=5000)

                    photo_block.locator(
                        "button[aria-label='actions']"
                    ).click()

                    time.sleep(0.5)

                    page.get_by_text(
                        "Сделать главной",
                        exact=True
                    ).click()

                    time.sleep(1)

                    log(f"{key}: главное фото установлено ✅")

                except Exception as e:
                    log(f"{key}: ошибка {e}")
                    continue

            log("Режим 'только главное фото' завершён")

    except Exception as e:
        log("Ошибка режима главного фото: " + str(e))


def set_delete_main_photos():
    threading.Thread(target=delete_main_photos_process, daemon=True).start()


def delete_main_photos_process():
    """Удаляет главное фото (позиция 0) у найденных вариантов товара."""
    try:
        with sync_playwright() as p:
            log("Запуск режима: удалить главные фотографии...")

            browser = p.chromium.connect_over_cdp(CHROME_URL)

            page = None
            for ctx in browser.contexts:
                for pg in ctx.pages:
                    if "seller.wildberries.ru" in pg.url:
                        page = pg
                        break
                if page:
                    break

            if not page:
                log("WB не найден")
                return

            variants = scan_variants(page)
            selected_variants = list(variants.items())
            log(f"Найдено вариантов: {len(selected_variants)}")

            # Используем тот же диапазон, что и при загрузке фото.
            try:
                if range_var.get():
                    start = max(1, int(start_var.get()))
                    end = max(start, int(end_var.get()))
                    selected_variants = selected_variants[start - 1:end]
                    log(f"Диапазон удаления включен: {start}-{end}")
            except Exception:
                log("Ошибка диапазона, используется полный список")

            total = len(selected_variants)
            deleted = 0

            for index, ((article, color), text) in enumerate(selected_variants, start=1):
                if stopped:
                    log("Удаление остановлено")
                    return

                while paused:
                    if stopped:
                        log("Удаление остановлено")
                        return
                    time.sleep(0.3)

                try:
                    log(f"{index}/{total} Выбор: {text}")
                    if not click_visible_variant(page, article, color):
                        log(f"{index}/{total} Видимый вариант не найден: {article}/{color}")
                        continue
                    page.wait_for_timeout(500)

                    # Главное фото WB имеет индекс 0.
                    main_photo = page.locator("[data-testid='card-media-photo-0']").first
                    if main_photo.count() == 0:
                        log(f"{index}/{total} Главное фото не найдено: {article}/{color}")
                        continue

                    # Находим контейнер фото, на котором появляется меню действий.
                    photo_block = main_photo.locator(
                        "xpath=ancestor::*[@aria-roledescription='sortable']"
                    ).first
                    if photo_block.count() == 0:
                        photo_block = main_photo.locator(
                            "xpath=ancestor::*[contains(@class,'Media-render-photo')]"
                        ).first
                    if photo_block.count() == 0:
                        photo_block = main_photo

                    photo_block.hover()
                    page.wait_for_timeout(250)

                    # Сначала штатный селектор, затем запасной по SVG с тремя точками.
                    actions_btn = photo_block.locator("button[aria-label='actions']").first
                    if actions_btn.count() == 0:
                        actions_btn = photo_block.locator(
                            "button:has(svg[viewBox='-10 -3 24 24'])"
                        ).first

                    if actions_btn.count() == 0:
                        log(f"{index}/{total} Меню фото не найдено: {article}/{color}")
                        continue

                    actions_btn.click()
                    page.wait_for_timeout(300)

                    # Пункт меню из переданного HTML: кнопка с текстом «Удалить».
                    delete_btn = page.get_by_role("button", name="Удалить", exact=True).first
                    if delete_btn.count() == 0:
                        delete_btn = page.locator(
                            "button[class*='Media-dropdown__button']"
                        ).filter(has_text="Удалить").first

                    if delete_btn.count() == 0:
                        log(f"{index}/{total} Кнопка 'Удалить' не найдена: {article}/{color}")
                        continue

                    delete_btn.click()
                    page.wait_for_timeout(400)

                    # Если WB показывает подтверждение удаления — подтверждаем его.
                    dialog = page.locator("[role='dialog']").last
                    if dialog.count():
                        confirm_btn = dialog.get_by_role("button", name="Удалить", exact=True).last
                        if confirm_btn.count():
                            confirm_btn.click()
                            page.wait_for_timeout(400)

                    deleted += 1
                    log(f"{index}/{total} Главное фото удалено ✅")

                except Exception as e:
                    log(f"{index}/{total} Ошибка удаления {article}/{color}: {e}")
                    continue

            log(f"Удаление главных фото завершено: {deleted}/{total} ✅")

    except Exception as e:
        log("Ошибка режима удаления главных фото: " + str(e))


def resume_upload():
    global stopped, paused
    stopped = False
    paused = False
    log("🔄 Продолжение загрузки с места остановки...")
    threading.Thread(target=upload_process).start()


def stop_upload():
    global stopped, paused
    stopped = True
    paused = False
    pause_btn.config(text="⏸ ПАУЗА")
    log("⛔ Загрузка полностью остановлена")


def toggle_pause():
    global paused
    paused = not paused
    if paused:
        pause_btn.config(text="▶ СНЯТЬ ПАУЗУ")
        log("Пауза включена")
    else:
        pause_btn.config(text="⏸ ПАУЗА")
        log("Продолжение работы")


def clear_history_manual():
    global photo_history
    photo_history = {}
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump({}, f, ensure_ascii=False, indent=2)
        log("photo_history.json очищен вручную ✅")
    except Exception as e:
        log("Ошибка очистки истории: " + str(e))


def choose_stock_excel():
    global stock_file

    initial_dir = dialog_history.get("stock_dir", "")
    if not os.path.isdir(initial_dir):
        initial_dir = os.path.expanduser("~")

    path = filedialog.askopenfilename(
        title="Выберите Excel с баркодами",
        initialdir=initial_dir,
        filetypes=[("Excel files", "*.xlsx")]
    )
    if not path:
        return

    stock_file = path
    dialog_history["stock_dir"] = os.path.dirname(path)
    save_dialog_history()
    stock_file_label.config(text=stock_file)


def install_openpyxl():
    import subprocess
    import sys

    try:
        log("Установка openpyxl...")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "openpyxl"]
        )
        log("openpyxl установлен ✅ Перезапустите программу")
    except Exception as e:
        log("Ошибка установки openpyxl: " + str(e))


def upload_stock_to_wb():
    try:
        import win32com.client
        import glob

        files = glob.glob(os.path.join(BASE_DIR, "stocks*.xlsx"))
        if not files:
            log("STOCK файл не найден. Сначала создайте STOCK")
            return

        stock_path = max(files, key=os.path.getmtime)

        log("Открываем страницу управления остатками WB...")

        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp(CHROME_URL)

            page = None
            for pg in browser.contexts[0].pages:
                if "seller.wildberries.ru" in pg.url:
                    page = pg
                    break

            if not page:
                log("WB не найден")
                return

            page.goto(
                "https://seller.wildberries.ru/marketplace-stocks-management"
            )

            page.wait_for_timeout(5000)

            log("Страница управления остатками открыта ✅")

            log("Открываем меню Действия с Excel...")

            # Новая версия WB: ищем именно кнопку меню, а не текстовый элемент
            excel_menu = page.get_by_text(
                "Действия с Excel",
                exact=True
            ).first

            if excel_menu.count():
                excel_menu.click()
                log("Меню Действия с Excel открыто ✅")
            else:
                # запасной вариант через кнопку
                excel_menu = page.locator("button").filter(
                    has_text="Действия с Excel"
                ).first

                if excel_menu.count():
                    excel_menu.click()
                    log("Меню Действия с Excel открыто через кнопку ✅")
                else:
                    log("Меню Действия с Excel не найдено ❌")
                    return

            page.wait_for_timeout(1000)

            log("Нажимаем Загрузить файл с товарами...")

            upload_button = page.locator(
                '[data-testid="Rt-dropdown-option-Загрузить файл с товарами"]'
            )

            if upload_button.count():
                upload_button.click()
                log("Кнопка загрузки нажата ✅")
            else:
                log("Кнопка загрузки не найдена ❌")
                return

            page.wait_for_timeout(1000)

            page.locator("input[type='file']").set_input_files(stock_path)

            log("Файл stocks.xlsx выбран ✅")
            log("Загрузка остатков начата ✅")

            log("Файл отправлен в WB ✅")
            log("Ожидание подтверждения загрузки...")

            # Не блокируем программу долгим ожиданием окна WB
            page.wait_for_timeout(3000)

            body = page.locator("body").inner_text()

            if "ошиб" in body.lower():
                log("WB сообщает об ошибках ❌")
            elif "успеш" in body.lower() or "загружен" in body.lower() or "принят" in body.lower():
                log("Файл принят WB ✅")
            else:
                log("Файл передан, статус проверяется в кабинете WB")

            log("Загрузка STOCK завершена")


    except Exception as e:
        log("Ошибка загрузки остатков: " + str(e))


def create_stock_file():
    """Создаёт stocks.xlsx из выгрузки WB.

    Колонка с баркодами определяется автоматически по заголовку «Баркоды»,
    поэтому изменение позиции колонки в шаблоне WB больше не ломает импорт.
    """
    excel = None
    book = None

    try:
        if not stock_file:
            log("Выберите Excel WB")
            return

        import win32com.client
        import re

        log("Запуск Excel для чтения шаблона WB...")

        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        book = excel.Workbooks.Open(stock_file)

        # На случай, если WB когда-нибудь слегка изменит имя листа,
        # сначала ищем «Товары», затем используем первый лист.
        sheet = None
        for i in range(1, book.Worksheets.Count + 1):
            ws = book.Worksheets(i)
            if str(ws.Name).strip().lower() == "товары":
                sheet = ws
                break
        if sheet is None:
            sheet = book.Worksheets(1)
            log(f"Лист 'Товары' не найден, используем: {sheet.Name}")

        # ===== АВТООПРЕДЕЛЕНИЕ КОЛОНКИ БАРКОДОВ =====
        # В старом шаблоне это была V (22), в новом шаблоне WB — W (23).
        # Ищем заголовок «Баркоды» в верхней части таблицы, а не полагаемся
        # на фиксированный номер колонки.
        barcode_col = None
        barcode_header_row = None
        used = sheet.UsedRange
        max_scan_rows = min(int(used.Rows.Count), 20)
        max_scan_cols = min(int(used.Columns.Count), 300)

        # 1) Точное совпадение «Баркоды» — самый надёжный вариант.
        for row in range(1, max_scan_rows + 1):
            for col in range(1, max_scan_cols + 1):
                value = sheet.Cells(row, col).Value
                if value is None:
                    continue
                text = str(value).strip().lower().replace("ё", "е")
                if text == "баркоды":
                    barcode_col = col
                    barcode_header_row = row
                    break
            if barcode_col:
                break

        # 2) Запасной поиск, если WB переименует заголовок, но оставит слово barcode.
        if not barcode_col:
            candidates = ("баркод", "barcode", "gtin")
            for row in range(1, max_scan_rows + 1):
                for col in range(1, max_scan_cols + 1):
                    value = sheet.Cells(row, col).Value
                    if value is None:
                        continue
                    text = str(value).strip().lower().replace("ё", "е")
                    if any(word in text for word in candidates):
                        # Не берём длинные подсказки/описания, если можно избежать.
                        if len(text) <= 60:
                            barcode_col = col
                            barcode_header_row = row
                            break
                if barcode_col:
                    break

        if not barcode_col:
            log("❌ Не удалось найти колонку 'Баркоды' в шаблоне WB")
            log("Проверьте, что выбран именно Excel-файл выгрузки товаров WB")
            return

        def excel_col_name(n):
            name = ""
            while n:
                n, rem = divmod(n - 1, 26)
                name = chr(65 + rem) + name
            return name

        col_name = excel_col_name(barcode_col)
        log(f"Колонка баркодов найдена автоматически: {col_name} ({barcode_col}), строка заголовка {barcode_header_row}")

        last_row = sheet.Cells(sheet.Rows.Count, barcode_col).End(-4162).Row  # xlUp
        log(f"Последняя заполненная строка в колонке {col_name}: {last_row}")

        barcodes = []
        invalid_values = 0

        # Начинаем ниже строки заголовка. В новом шаблоне WB заголовок находится в W3.
        first_data_row = (barcode_header_row or 0) + 1

        for row in range(first_data_row, last_row + 1):
            value = sheet.Cells(row, barcode_col).Value
            if value is None or value == "":
                continue

            # Excel COM может вернуть число как float: 2057988767935.0.
            # Преобразуем аккуратно и вытаскиваем только самостоятельные 13 цифр.
            if isinstance(value, float) and value.is_integer():
                text_value = str(int(value))
            else:
                text_value = str(value)

            found = re.findall(r"(?<!\d)\d{13}(?!\d)", text_value)

            if found:
                barcodes.extend(found)
            else:
                # Строки вроде служебного числа «44» в шаблоне игнорируем,
                # но считаем, чтобы диагностика была понятной.
                if any(ch.isdigit() for ch in text_value):
                    invalid_values += 1

        before = len(barcodes)
        barcodes = list(dict.fromkeys(barcodes))

        if not barcodes:
            log(f"❌ В колонке {col_name} баркоды не найдены")
            log("Ожидаются 13-значные коды")
            return

        output = os.path.join(BASE_DIR, "stocks.xlsx")

        # Защита от занятого файла stocks.xlsx
        if os.path.exists(output):
            try:
                os.remove(output)
                log("Старый stocks.xlsx удалён")
            except PermissionError:
                import datetime
                stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                output = os.path.join(BASE_DIR, f"stocks_{stamp}.xlsx")
                log("stocks.xlsx занят, создаём новый файл")

        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        out_ws.title = "stocks"
        out_ws.append(["Баркод", "Количество"])

        qty = stock_qty_var.get()
        log(f"Количество остатков: {qty}")

        for barcode in barcodes:
            # Сохраняем баркод как строку, чтобы Excel не переводил его в экспоненту.
            out_ws.append([str(barcode), qty])

        out_wb.save(output)

        log("Чтение через Excel COM ✅")
        log(f"Строк просмотрено: {max(0, last_row - first_data_row + 1)}")
        log(f"Найдено баркодов: {before}")
        log(f"Уникальных баркодов: {len(barcodes)}")
        if invalid_values:
            log(f"Пропущено значений, не похожих на 13-значный баркод: {invalid_values}")
        log("STOCK создан ✅")

        stock_status.config(text=f"Создано: {len(barcodes)} строк")

    except Exception as e:
        log("Ошибка STOCK: " + str(e))

    finally:
        try:
            if book is not None:
                book.Close(False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass


def choose_folder():
    global photo_folder

    initial_dir = photo_folder or dialog_history.get("photo_folder", "")
    if not os.path.isdir(initial_dir):
        initial_dir = os.path.expanduser("~")

    path = filedialog.askdirectory(
        title="Выберите папку с фото",
        initialdir=initial_dir
    )
    if not path:
        return

    photo_folder = path
    dialog_history["photo_folder"] = photo_folder
    save_dialog_history()

    try:
        count = len([f for f in Path(photo_folder).glob("*") if f.is_file()])
    except:
        count = 0
    folder_label.config(text=f"📁 {photo_folder}\n🖼 Фото найдено: {count}", fg=PURPLE)


def start():
    global stopped, current_position
    stopped = False
    current_position = 0
    if not photo_folder:
        log("Выберите папку")
        return
    threading.Thread(target=upload_process).start()



########################################################################################
# BEGIN SOURCE: 03_build.py
########################################################################################

# Сборка WB, ИП, переносы, размеры и цвета
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

# ===== BUILD BLOCK =====
build_found_ids = []

def build_clear_highlight():
    async def _clear():
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CHROME_URL)
            page = None
            for ctx in browser.contexts:
                for pg in ctx.pages:
                    if "seller.wildberries.ru" in pg.url:
                        page = pg
                        break
                if page:
                    break
            if not page:
                return 0
            return await page.evaluate("""
            () => {
                let cleared = 0;
                document.querySelectorAll('[data-wb-loader-highlight="1"]').forEach(el => {
                    el.style.backgroundColor = el.dataset.wbOldBg || "";
                    el.style.outline = el.dataset.wbOldOutline || "";
                    el.style.boxShadow = el.dataset.wbOldShadow || "";
                    delete el.dataset.wbOldBg;
                    delete el.dataset.wbOldOutline;
                    delete el.dataset.wbOldShadow;
                    el.removeAttribute('data-wb-loader-highlight');
                    cleared++;
                });
                return cleared;
            }
            """)
    try:
        import asyncio
        count = asyncio.run(_clear())
        log(f"Сборка: выделение очищено ({count})")
    except Exception as e:
        log("Сборка очистка ошибка: " + str(e))


def build_find_and_highlight():
    async def _find(query):
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CHROME_URL)
            page = None
            for ctx in browser.contexts:
                for pg in ctx.pages:
                    if "seller.wildberries.ru" in pg.url:
                        page = pg
                        break
                if page:
                    break
            if not page:
                return {"page_found": False, "count": 0, "ids": []}

            await page.evaluate("""
            () => {
                document.querySelectorAll('[data-wb-loader-highlight="1"]').forEach(el => {
                    el.style.backgroundColor = el.dataset.wbOldBg || "";
                    el.style.outline = el.dataset.wbOldOutline || "";
                    el.style.boxShadow = el.dataset.wbOldShadow || "";
                    delete el.dataset.wbOldBg;
                    delete el.dataset.wbOldOutline;
                    delete el.dataset.wbOldShadow;
                    el.removeAttribute('data-wb-loader-highlight');
                });
            }
            """)

            return await page.evaluate("""
            (text) => {
                const selector = 'input[data-testid="Checkbox-table-cell-checkbox-simple-input"]';
                const ids = [];
                let count = 0;

                const searchText = String(text || '').trim().toUpperCase();

                const matches = Array.from(document.querySelectorAll('*')).filter(el =>
                    el.children.length === 0 &&
                    el.innerText &&
                    el.innerText.toUpperCase().includes(searchText)
                );

                for (const el of matches) {
                    count++;

                    el.dataset.wbOldBg = el.style.backgroundColor || "";
                    el.dataset.wbOldOutline = el.style.outline || "";
                    el.dataset.wbOldShadow = el.style.boxShadow || "";
                    el.dataset.wbLoaderHighlight = "1";
                    el.style.outline = "3px solid red";
                    el.style.backgroundColor = "yellow";

                    let row = el;
                    let checkbox = null;

                    for (let depth = 0; depth < 14 && row; depth++) {
                        if (row.querySelector) {
                            checkbox = row.querySelector(selector);
                            if (checkbox) break;
                        }
                        row = row.parentElement;
                    }

                    if (checkbox) {
                        const id = checkbox.getAttribute("name") || checkbox.id;
                        if (id && !ids.includes(id)) ids.push(id);
                    }

                    el.scrollIntoView({behavior:"smooth", block:"center"});
                }

                return {page_found: true, count, ids};
            }
            """, query)

    try:
        query = build_search_var.get().strip()
        if not query:
            log("Сборка: введите текст для поиска")
            return

        # Поиск на странице без учёта регистра: wp- = WP-, fu- = FU- и т.д.
        log(f"Сборка: поиск '{query}' (регистр не важен)")
        import asyncio
        result = asyncio.run(_find(query))

        if not result.get("page_found"):
            log("Сборка: WB не найден")
            return

        global build_found_ids
        build_found_ids = result.get("ids", [])

        log(f"Сборка: найдено элементов: {result.get('count', 0)}")
        log(f"Сборка: чекбоксов строк найдено: {len(build_found_ids)}")

        try:
            build_status.config(
                text=f"Найдено: {result.get('count', 0)} | Галочек: {len(build_found_ids)}"
            )
        except:
            pass

    except Exception as e:
        log("Сборка ошибка: " + str(e))


def build_select_checkboxes():
    async def _select(ids):
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CHROME_URL)
            page = None
            for ctx in browser.contexts:
                for pg in ctx.pages:
                    if "seller.wildberries.ru" in pg.url:
                        page = pg
                        break
                if page:
                    break

            if not page:
                return {"page_found": False, "selected": 0, "already": 0, "missing": len(ids)}

            return await page.evaluate("""
            (ids) => {
                const selector = 'input[data-testid="Checkbox-table-cell-checkbox-simple-input"]';
                let selected = 0;
                let already = 0;
                let missing = 0;

                for (const id of ids) {
                    let cb = null;

                    const all = document.querySelectorAll(selector);
                    for (const el of all) {
                        if (el.getAttribute("name") === String(id) || el.id === String(id)) {
                            cb = el;
                            break;
                        }
                    }

                    if (!cb) {
                        missing++;
                        continue;
                    }

                    if (cb.checked) {
                        already++;
                        continue;
                    }

                    cb.click();

                    if (cb.checked) selected++;
                }

                return {page_found: true, selected, already, missing};
            }
            """, ids)

    try:
        if not build_found_ids:
            log("Сборка: сначала выполните поиск")
            return

        import asyncio
        result = asyncio.run(_select(build_found_ids))

        if not result.get("page_found"):
            log("Сборка: WB не найден")
            return

        log(f"Сборка: выбрано новых: {result.get('selected', 0)}")

        if result.get("already", 0):
            log(f"Сборка: уже были выбраны: {result.get('already', 0)}")

        if result.get("missing", 0):
            log(f"Сборка: чекбоксы не найдены: {result.get('missing', 0)}")

        try:
            build_status.config(
                text=(
                    f"Выбрано: {result.get('selected', 0)} | "
                    f"Уже: {result.get('already', 0)} | "
                    f"Не найдено: {result.get('missing', 0)}"
                )
            )
        except:
            pass

    except Exception as e:
        log("Сборка галочки ошибка: " + str(e))


def open_new_supply_and_enter():
    """Открывает FBS поставки и заходит в существующую поставку NEW (регистр не важен)."""
    try:
        import asyncio

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)

                page = None
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in pg.url:
                            page = pg
                            break
                    if page:
                        break

                if not page:
                    log("NEW: страница WB не найдена ❌")
                    return False

                log("NEW: открываем страницу поставок FBS...")
                await page.goto("https://seller.wildberries.ru/marketplace-orders-fbs/on-assembly")
                await page.wait_for_timeout(5000)

                # Ищем текст NEW без учета регистра
                result = await page.evaluate("""
                () => {
                    const wanted = "NEW";
                    const nodes = Array.from(document.querySelectorAll("*"))
                        .filter(el => {
                            const t = (el.innerText || "").trim().toUpperCase();
                            return el.children.length === 0 && t === wanted;
                        });

                    if (!nodes.length) return false;

                    const el = nodes[0];
                    el.scrollIntoView({block:"center"});
                    el.click();
                    return true;
                }
                """)

                if result:
                    log("NEW: поставка найдена и открыта ✅")
                    return True
                else:
                    log("NEW: поставка не найдена ❌")
                    return False

        return asyncio.run(run())

    except Exception as e:
        log("NEW: ошибка открытия поставки: " + str(e))
        return False


def download_print_picking_list_pdf():
    """Скачивает PDF «Лист подбора» из поставки NEW и проверяет сохранение файла."""
    def worker():
        try:
            import asyncio
            import glob
            import time

            async def run():
                async with async_playwright() as playwright:
                    browser = await playwright.chromium.connect_over_cdp(CHROME_URL)
                    contexts = browser.contexts
                    if not contexts:
                        log("Принты PDF: профиль Chrome не найден ❌")
                        return

                    context = contexts[0]
                    cdp = None
                    try:
                        cdp = await browser.new_browser_cdp_session()
                        await cdp.send("Browser.setDownloadBehavior", {
                            "behavior": "allow",
                            "downloadPath": os.path.abspath(BASE_DIR),
                            "eventsEnabled": True
                        })
                    except Exception as exc:
                        log("Принты PDF: настройка папки загрузки: " + str(exc))

                    wb_page = None
                    for ctx in contexts:
                        for candidate in ctx.pages:
                            if "seller.wildberries.ru" in (candidate.url or ""):
                                wb_page = candidate
                                context = ctx
                                break
                        if wb_page:
                            break
                    if wb_page is None:
                        wb_page = await context.new_page()

                    log("Принты PDF: открываю сборочные задания WB...")
                    await wb_page.goto(
                        "https://seller.wildberries.ru/marketplace-orders-fbs/on-assembly",
                        wait_until="domcontentloaded",
                        timeout=60000
                    )
                    await wb_page.wait_for_timeout(4500)

                    new_supply = wb_page.get_by_text("NEW", exact=True)
                    visible_new = None
                    for idx in range(await new_supply.count()):
                        candidate = new_supply.nth(idx)
                        try:
                            if await candidate.is_visible():
                                visible_new = candidate
                                break
                        except Exception:
                            pass
                    if visible_new is None:
                        log("Принты PDF: поставка NEW не найдена ❌")
                        return

                    await visible_new.scroll_into_view_if_needed()
                    await visible_new.click()
                    log("Принты PDF: поставка NEW открыта, ищу «Лист подбора»...")
                    await wb_page.wait_for_timeout(3000)

                    picking_label = wb_page.locator(
                        'span.caption__4rG4xTylXx[data-testid="text"]'
                    ).filter(has_text="Лист подбора")
                    if await picking_label.count() == 0:
                        picking_label = wb_page.get_by_text("Лист подбора", exact=True)
                    if await picking_label.count() == 0:
                        log("Принты PDF: «Лист подбора» не найден ❌")
                        return

                    await picking_label.first.scroll_into_view_if_needed()
                    await picking_label.first.click()
                    await wb_page.wait_for_timeout(500)

                    pdf_option = wb_page.locator(
                        'button[data-testid="Print-button-dropdown-option"]'
                    ).filter(has_text="Скачать PDF")
                    chosen = None
                    for idx in range(await pdf_option.count()):
                        candidate = pdf_option.nth(idx)
                        try:
                            if await candidate.is_visible():
                                if " ".join((await candidate.inner_text()).split()) == "Скачать PDF":
                                    chosen = candidate
                                    break
                        except Exception:
                            pass
                    if chosen is None:
                        log("Принты PDF: пункт «Скачать PDF» не найден ❌")
                        return

                    before = {
                        os.path.abspath(f): os.path.getmtime(f)
                        for f in glob.glob(os.path.join(BASE_DIR, "*.pdf"))
                        if os.path.isfile(f)
                    }
                    pages_before = {
                        id(page): page.url
                        for ctx in contexts for page in ctx.pages
                    }

                    # Отслеживаем как обычную загрузку, так и открытие PDF в новой вкладке.
                    download_task = asyncio.create_task(
                        wb_page.wait_for_event("download", timeout=12000)
                    )
                    log("Принты PDF: выбираю «Скачать PDF»...")
                    await chosen.click()

                    download = None
                    viewer_page = None
                    deadline = time.monotonic() + 15
                    while time.monotonic() < deadline:
                        if download_task.done():
                            try:
                                download = download_task.result()
                            except Exception:
                                pass
                            if download:
                                break

                        for ctx in browser.contexts:
                            for candidate in ctx.pages:
                                url = (candidate.url or "").lower()
                                is_new_page = id(candidate) not in pages_before
                                url_changed = (
                                    id(candidate) in pages_before
                                    and candidate.url != pages_before[id(candidate)]
                                )
                                if is_new_page or url_changed or "pdf" in url or "chrome-extension://" in url:
                                    try:
                                        save = candidate.locator(
                                            'cr-icon-button#save[aria-label="Скачать"], '
                                            'cr-icon-button#save[title="Скачать"]'
                                        )
                                        if await save.count():
                                            viewer_page = candidate
                                            break
                                    except Exception:
                                        pass
                            if viewer_page:
                                break
                        if viewer_page:
                            break
                        await asyncio.sleep(0.4)

                    # Иногда PDF viewer отображается во фрейме той же вкладки.
                    if download is None and viewer_page is None:
                        for ctx in browser.contexts:
                            for candidate in ctx.pages:
                                try:
                                    save = candidate.locator(
                                        'cr-icon-button#save[aria-label="Скачать"], '
                                        'cr-icon-button#save[title="Скачать"]'
                                    )
                                    if await save.count():
                                        viewer_page = candidate
                                        break
                                    for frame in candidate.frames:
                                        frame_save = frame.locator(
                                            'cr-icon-button#save[aria-label="Скачать"], '
                                            'cr-icon-button#save[title="Скачать"]'
                                        )
                                        if await frame_save.count():
                                            viewer_page = candidate
                                            break
                                except Exception:
                                    pass
                                if viewer_page:
                                    break
                            if viewer_page:
                                break

                    if download is None and viewer_page is not None:
                        log("Принты PDF: PDF открыт в Chrome. Нажимаю значок загрузки на панели...")
                        try:
                            # Встроенный PDF viewer Chrome — browser UI / extension surface.
                            # Кнопка cr-icon-button#save может быть недоступна DOM-локаторам.
                            # Важно слушать download именно на viewer_page, а не на вкладке WB.
                            viewer_download_task = asyncio.create_task(
                                viewer_page.wait_for_event("download", timeout=20000)
                            )

                            try:
                                viewport = await viewer_page.evaluate(
                                    "() => ({w: window.innerWidth, h: window.innerHeight, dpr: window.devicePixelRatio || 1})"
                                )
                                vw = int(viewport.get("w") or 0)
                                vh = int(viewport.get("h") or 0)
                            except Exception:
                                vw, vh = 0, 0

                            # На панели PDF Chrome кнопка «Скачать» расположена левее кнопки «Печать».
                            # Смещаемся на 36 px влево от предыдущей координаты.
                            if vw > 300 and vh > 100:
                                x = max(10, vw - 113)
                                y = 28
                                log(f"Принты PDF: клик по кнопке панели Chrome ({x}, {y}), окно {vw}×{vh}...")
                                try:
                                    await viewer_page.mouse.move(x, y)
                                    await viewer_page.wait_for_timeout(250)
                                    await viewer_page.mouse.click(x, y)
                                except Exception as exc:
                                    log("Принты PDF: клик мышью Playwright: " + str(exc))

                            # Резерв: CDP input dispatch на ту же точку видимой панели.
                            if viewer_download_task.done():
                                try:
                                    download = viewer_download_task.result()
                                except Exception:
                                    download = None

                            if download is None and vw > 300 and vh > 100:
                                try:
                                    page_cdp = await context.new_cdp_session(viewer_page)
                                    await page_cdp.send("Input.dispatchMouseEvent", {
                                        "type": "mouseMoved", "x": x, "y": y
                                    })
                                    await page_cdp.send("Input.dispatchMouseEvent", {
                                        "type": "mousePressed", "x": x, "y": y,
                                        "button": "left", "clickCount": 1
                                    })
                                    await page_cdp.send("Input.dispatchMouseEvent", {
                                        "type": "mouseReleased", "x": x, "y": y,
                                        "button": "left", "clickCount": 1
                                    })
                                    await page_cdp.detach()
                                    log("Принты PDF: отправлен прямой клик через Chrome DevTools Protocol.")
                                except Exception as exc:
                                    log("Принты PDF: CDP-клик не выполнен: " + str(exc))

                            # Ещё один резервный путь: системная команда PDF viewer.
                            if download is None and not viewer_download_task.done():
                                try:
                                    await viewer_page.keyboard.press("Control+s")
                                    log("Принты PDF: отправлена команда Ctrl+S.")
                                except Exception:
                                    pass

                            try:
                                download = await viewer_download_task
                            except Exception:
                                download = None

                            if download is not None:
                                log("Принты PDF: Chrome сообщил о начале скачивания.")
                            else:
                                log("Принты PDF: Chrome не сообщил событие загрузки после клика по панели.")
                        except Exception as exc:
                            log("Принты PDF: ошибка управления панелью Chrome: " + str(exc))

                    if download is not None:
                        filename = os.path.basename(download.suggested_filename or "Лист_подбора.pdf")
                        if not filename.lower().endswith(".pdf"):
                            filename += ".pdf"
                        destination = os.path.join(BASE_DIR, filename)
                        await download.save_as(destination)
                        log("Принты PDF: файл сохранён ✅ " + destination)
                    else:
                        # Проверяем папку программы ограниченное время, не оставляя задачу зависшей.
                        found = None
                        for _ in range(20):
                            pdfs = glob.glob(os.path.join(BASE_DIR, "*.pdf"))
                            fresh = []
                            for path in pdfs:
                                try:
                                    ap = os.path.abspath(path)
                                    if (ap not in before or os.path.getmtime(path) > before[ap] + 0.5) and os.path.getsize(path) > 0:
                                        fresh.append(path)
                                except OSError:
                                    pass
                            if fresh:
                                found = max(fresh, key=os.path.getmtime)
                                break
                            await asyncio.sleep(1)

                        if found:
                            log("Принты PDF: файл успешно скачан через Chrome ✅ " + found)
                        else:
                            urls = []
                            for ctx in browser.contexts:
                                for page in ctx.pages:
                                    urls.append((page.url or "")[:160])
                            log("Принты PDF: файл не появился. Открытые вкладки: " + " | ".join(urls[:5]))
                            log("Пришлите этот журнал и скриншот окна Chrome после выбора «Скачать PDF».")

                    if not download_task.done():
                        download_task.cancel()
                    if cdp is not None:
                        try:
                            await cdp.detach()
                        except Exception:
                            pass

            asyncio.run(run())
        except Exception as exc:
            log("Принты PDF: ошибка — " + str(exc))

    threading.Thread(target=worker, daemon=True).start()


# ===== BUILD ANALYTICS: ЦВЕТА И РАЗМЕРЫ =====

def move_to_existing_supply():
    """Перемещает отмеченные товары в уже существующую поставку по префиксу поиска.

    Примеры:
        WP- или WP-KSMA45/BL -> поставка WP-
        FU- или FU-TRHS11/BL -> поставка FU-
        SB- или SB-XXXX       -> поставка SB-

    Кнопка «Выбрать» в WB появляется только после наведения на строку,
    поэтому программа сначала наводит мышь на нужную поставку.
    """
    try:
        import asyncio

        query = build_search_var.get().strip().upper()

        if not query:
            log("Поставка: сначала введите текст поиска")
            return

        # Определяем поставку по началу поискового запроса.
        # WP-KSMA45 -> WP-, FU-TRHS11 -> FU-, SB-XXXX -> SB-
        m = re.match(r"^([A-ZА-Я0-9]+)-", query)
        if not m:
            log(f"Поставка: не удалось определить префикс из '{query}' ❌")
            return

        supply_name = m.group(1) + "-"
        log(f"Поставка: поиск '{query}' → переносим в '{supply_name}'")

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)

                page = None
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in pg.url:
                            page = pg
                            break
                    if page:
                        break

                if not page:
                    log("Поставка: страница WB не найдена")
                    return

                # Открываем окно выбора уже существующей поставки.
                move_btn = page.get_by_text("Перенести в другую поставку", exact=True)
                if await move_btn.count() == 0:
                    log("Поставка: кнопка 'Перенести в другую поставку' не найдена ❌")
                    return

                await move_btn.first.click()
                await page.wait_for_timeout(900)

                # Ищем точное название поставки, например WP-.
                target = page.get_by_text(supply_name, exact=True)
                if await target.count() == 0:
                    # Если поставки нет — создаём её через штатный интерфейс WB.
                    # В разных версиях интерфейса кнопка может быть span внутри кнопки,
                    # поэтому сначала пробуем точный текст, затем ближайшую кнопку.
                    create_link = page.get_by_text("Создать поставку", exact=True)
                    if await create_link.count() > 0:
                        log(f"Поставка: '{supply_name}' не найдена — создаём автоматически...")
                        try:
                            await create_link.first.click()
                            await page.wait_for_timeout(900)

                            # Если открылось окно с полем названия, указываем нужный префикс.
                            visible_inputs = page.locator("input:visible, textarea:visible")
                            input_count = await visible_inputs.count()
                            name_filled = False
                            for i in range(input_count):
                                field = visible_inputs.nth(i)
                                placeholder = (await field.get_attribute("placeholder") or "").lower()
                                aria_label = (await field.get_attribute("aria-label") or "").lower()
                                field_value = (await field.input_value()) if await field.is_enabled() else ""
                                label_text = placeholder + " " + aria_label
                                if any(word in label_text for word in ("назван", "наименован", "поставк", "name")) or input_count == 1:
                                    await field.fill(supply_name)
                                    name_filled = True
                                    break

                            if name_filled:
                                await page.wait_for_timeout(250)
                                # Нажимаем подтверждение только в интерфейсе создания поставки.
                                submit = page.get_by_role("button", name=re.compile(r"^(создать|сохранить|подтвердить)$", re.I))
                                if await submit.count() > 0:
                                    await submit.last.click()
                                else:
                                    submit_text = page.get_by_text(re.compile(r"^(создать|сохранить|подтвердить)$", re.I), exact=True)
                                    if await submit_text.count() > 0:
                                        await submit_text.last.click()
                                await page.wait_for_timeout(1300)
                            else:
                                # В некоторых версиях WB клик по «Создать поставку»
                                # сразу создаёт её без отдельного поля ввода.
                                await page.wait_for_timeout(800)
                        except Exception as create_error:
                            log(f"Поставка: не удалось создать '{supply_name}' автоматически: {create_error} ❌")

                        target = page.get_by_text(supply_name, exact=True)
                    if await target.count() == 0:
                        log(f"Поставка: '{supply_name}' не найдена и создать её не удалось ❌")
                        return

                target = target.last

                # В новом интерфейсе WB кнопка «Выбрать» содержит span
                # data-testid="text". Старый Table-cell--selectButton больше
                # не является надёжным ориентиром, поэтому находим общую строку
                # по двум признакам: название поставки и текст кнопки.
                row = target.locator(
                    "xpath=ancestor::*[.//span[@data-testid='text' and normalize-space()='Выбрать']][1]"
                )
                if await row.count() == 0:
                    row = target.locator(
                        "xpath=ancestor::*[.//*[normalize-space()='Выбрать']][1]"
                    )

                if await row.count() == 0:
                    log(f"Поставка: строка '{supply_name}' не найдена в новом окне выбора ❌")
                    return

                row = row.first
                await row.scroll_into_view_if_needed()
                await row.hover()

                # Берём именно span из строки нужной поставки, а затем
                # поднимаемся к настоящему button. Клик по span оставляем
                # только как резервный вариант.
                choose_text = row.locator(
                    "span[data-testid='text']"
                ).filter(has_text=re.compile(r"^\s*Выбрать\s*$", re.I)).first
                if await choose_text.count() == 0:
                    choose_text = row.get_by_text("Выбрать", exact=True).first

                if await choose_text.count() == 0:
                    log(f"Поставка: текст кнопки 'Выбрать' для '{supply_name}' не найден ❌")
                    return

                button = choose_text.locator("xpath=ancestor::button[1]")
                if await button.count() == 0:
                    button = choose_text.locator("xpath=ancestor::*[@role='button'][1]")

                # Если нашли реальную кнопку — кликаем по ней, а не по span.
                clicked = False
                if await button.count() > 0:
                    button = button.first
                    try:
                        await button.wait_for(state="visible", timeout=5000)
                        if not await button.is_enabled():
                            log(f"Поставка: кнопка 'Выбрать' для '{supply_name}' неактивна ❌")
                            return
                        await button.click(timeout=8000)
                        clicked = True
                    except Exception as click_error:
                        log(f"Поставка: обычный клик по кнопке не прошёл, пробую резервный: {click_error}")
                        try:
                            await button.click(force=True, timeout=5000)
                            clicked = True
                        except Exception as force_error:
                            log(f"Поставка: резервный клик тоже не прошёл: {force_error} ❌")
                else:
                    # Резерв: клик по span. Событие должно всплыть к обработчику кнопки.
                    try:
                        await choose_text.click(timeout=8000)
                        clicked = True
                    except Exception as click_error:
                        log(f"Поставка: не удалось нажать 'Выбрать': {click_error} ❌")

                if not clicked:
                    log(f"Поставка: клик по '{supply_name}' не выполнен ❌")
                    return

                # Не объявляем успех только по факту отправки клика:
                # проверяем, что окно выбора действительно закрылось.
                modal_title = page.get_by_text(
                    "Выберите поставку, в которую хотите перенести заказы", exact=True
                )
                try:
                    await modal_title.wait_for(state="hidden", timeout=7000)
                    log(f"Поставка: перенос в '{supply_name}' подтверждён закрытием окна ✅")
                except Exception:
                    log(
                        f"Поставка: кнопка '{supply_name}' нажата, но окно выбора осталось открытым. "
                        "Перенос не подтверждён — проверьте WB вручную ⚠️"
                    )

        asyncio.run(run())

    except Exception as e:
        log("Поставка ошибка: " + str(e))


def _set_detected_ip_label(value):
    """Обновляет карточку активного ИП в главном окне."""
    try:
        root.after(0, lambda: kpi_ip_value.config(text=value))
    except Exception:
        try:
            kpi_ip_value.config(text=value)
        except Exception:
            pass


def detect_wb_ip():
    """Надёжно определяет активный кабинет ИП в шапке Wildberries.

    Сначала ищет название в контроле выбора профиля. Если WB изменил CSS-классы,
    использует видимые кнопки/элементы шапки. Не делает вывод по всему body,
    если на странице одновременно присутствуют оба ИП.
    """
    try:
        import asyncio

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)
                pages = []
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in (pg.url or ""):
                            pages.append(pg)

                if not pages:
                    log("ИП: не найдена открытая страница seller.wildberries.ru ❌")
                    return None, None

                # Проверяем каждую вкладку WB и выбираем наиболее явный элемент
                # переключателя профиля, а не случайное упоминание ИП в содержимом.
                for page in pages:
                    try:
                        result = await page.evaluate("""() => {
                            const names = [
                                {short: 'Митрофанова', full: 'ИП Митрофанова М. С.'},
                                {short: 'Мальгин', full: 'ИП Мальгин Д. В.'}
                            ];
                            const norm = s => (s || '').replace(/\\s+/g, ' ').trim();
                            const visible = el => {
                                const r = el.getBoundingClientRect();
                                const st = getComputedStyle(el);
                                return r.width > 0 && r.height > 0 &&
                                    st.display !== 'none' && st.visibility !== 'hidden';
                            };
                            const selectors = [
                                '[data-testid="desktop-profile-select-button-chips-component"]',
                                '[data-testid*="profile"]',
                                '[data-testid*="chips"]',
                                '[class*="chips_Chips__text"]',
                                '[aria-label*="ИП"]',
                                'header button', 'header [role="button"]',
                                'button', '[role="button"]'
                            ];
                            const seen = new Set();
                            const candidates = [];
                            for (const sel of selectors) {
                                for (const el of document.querySelectorAll(sel)) {
                                    if (seen.has(el) || !visible(el)) continue;
                                    seen.add(el);
                                    const txt = norm(
                                        (el.innerText || el.textContent || '') + ' ' +
                                        (el.getAttribute('aria-label') || '') + ' ' +
                                        (el.getAttribute('title') || '')
                                    );
                                    const found = names.filter(n => txt.includes(n.full));
                                    if (found.length !== 1) continue;
                                    const r = el.getBoundingClientRect();
                                    const testid = el.getAttribute('data-testid') || '';
                                    const cls = String(el.className || '');
                                    let score = 0;
                                    if (testid === 'desktop-profile-select-button-chips-component') score += 1000;
                                    if (/profile|chips/i.test(testid + ' ' + cls)) score += 300;
                                    if (el.tagName === 'BUTTON' || el.getAttribute('role') === 'button') score += 100;
                                    if (r.top < window.innerHeight * 0.35) score += 100;
                                    score -= Math.min(txt.length, 500) / 10;
                                    candidates.push({short: found[0].short, full: found[0].full,
                                        text: txt, score, top: r.top});
                                }
                            }
                            candidates.sort((a,b) => b.score - a.score);
                            if (candidates.length) return {match: candidates[0], candidates: candidates.slice(0,5)};
                            const body = norm(document.body ? document.body.innerText : '');
                            const present = names.filter(n => body.includes(n.full));
                            if (present.length === 1) {
                                return {fallback: {short: present[0].short, full: present[0].full}};
                            }
                            return {ambiguous: present.map(n => n.full)};
                        }""")
                        if result and result.get("match"):
                            match = result["match"]
                            log(f"ИП: определён активный профиль по элементу шапки → {match['full']} ✅")
                            _set_detected_ip_label(match["short"])
                            return match["short"], match["full"]
                        if result and result.get("fallback"):
                            match = result["fallback"]
                            log(f"ИП: определён профиль по единственному названию на странице → {match['full']} ✅")
                            _set_detected_ip_label(match["short"])
                            return match["short"], match["full"]
                    except Exception as page_error:
                        log("ИП: ошибка чтения вкладки WB: " + str(page_error))

                _set_detected_ip_label("Не определён")
                log("ИП: профиль не распознан однозначно. Excel не будет изменён ❌")
                return None, None

        return asyncio.run(run())

    except Exception as e:
        log("Определение ИП ошибка: " + str(e))
        return None, None


def switch_wb_ip():
    """Переключает активный кабинет WB между двумя известными ИП."""
    def worker():
        global build_found_ids
        try:
            import asyncio

            async def run():
                async with async_playwright() as p:
                    browser = await p.chromium.connect_over_cdp(CHROME_URL)
                    page = None
                    for ctx in browser.contexts:
                        for pg in ctx.pages:
                            if "seller.wildberries.ru" in pg.url:
                                page = pg
                                break
                        if page:
                            break

                    if not page:
                        log("ИП: страница WB не найдена ❌")
                        return False

                    profile_btn = page.locator(
                        '[data-testid="desktop-profile-select-button-chips-component"]'
                    ).first
                    if await profile_btn.count() == 0:
                        log("ИП: кнопка выбора профиля WB не найдена ❌")
                        return False

                    current_text = " ".join((await profile_btn.inner_text()).split())
                    if "ИП Митрофанова М. С." in current_text:
                        target_text = "ИП Мальгин Д. В."
                        current_short = "Митрофанова"
                        target_short = "Мальгин"
                    elif "ИП Мальгин Д. В." in current_text:
                        target_text = "ИП Митрофанова М. С."
                        current_short = "Мальгин"
                        target_short = "Митрофанова"
                    else:
                        log(f"ИП: текущий профиль не распознан → {current_text!r} ❌")
                        return False

                    log(f"ИП: переключаю {current_short} → {target_short}...")
                    await profile_btn.click()
                    await page.wait_for_timeout(500)

                    candidates = page.get_by_text(target_text, exact=True)
                    count = await candidates.count()
                    target = None
                    for i in range(count):
                        item = candidates.nth(i)
                        try:
                            if await item.is_visible():
                                target = item
                                break
                        except Exception:
                            pass

                    if target is not None:
                        try:
                            await target.click()
                        except Exception:
                            await target.evaluate("""el => {
                                let node = el;
                                for (let d = 0; d < 8 && node; d++, node = node.parentElement) {
                                    if (node.tagName === 'BUTTON' || node.getAttribute('role') === 'button' ||
                                        node.getAttribute('role') === 'option' || node.tabIndex >= 0) {
                                        node.click(); return true;
                                    }
                                }
                                el.click(); return true;
                            }""")
                    else:
                        clicked = await page.evaluate("""(wanted) => {
                            const norm = s => (s || '').replace(/\\s+/g, ' ').trim();
                            const nodes = Array.from(document.querySelectorAll('*')).filter(el =>
                                el.children.length === 0 && norm(el.innerText || el.textContent) === wanted
                            );
                            for (const el of nodes) {
                                let node = el;
                                for (let d = 0; d < 8 && node; d++, node = node.parentElement) {
                                    if (node.tagName === 'BUTTON' || node.getAttribute('role') === 'button' ||
                                        node.getAttribute('role') === 'option' || node.tabIndex >= 0) {
                                        node.scrollIntoView({block:'center'});
                                        node.click(); return true;
                                    }
                                }
                            }
                            return false;
                        }""", target_text)
                        if not clicked:
                            log(f"ИП: в меню не найден '{target_text}' ❌")
                            return False

                    await page.wait_for_timeout(1500)
                    success = False
                    for _ in range(12):
                        try:
                            btn = page.locator(
                                '[data-testid="desktop-profile-select-button-chips-component"]'
                            ).first
                            if await btn.count():
                                txt = " ".join((await btn.inner_text()).split())
                                if target_text in txt:
                                    success = True
                                    break
                        except Exception:
                            pass
                        await page.wait_for_timeout(500)

                    if success:
                        log(f"ИП: переключено на {target_text} ✅")
                        return True
                    log(f"ИП: клик выполнен, но новый профиль не подтверждён ({target_text}) ⚠")
                    return False

            ok = asyncio.run(run())
            if ok:
                build_found_ids = []
                try:
                    root.after(0, lambda: build_status.config(text="Статус: ИП переключён"))
                except Exception:
                    pass
        except Exception as e:
            log("ИП: ошибка переключения — " + str(e))

    threading.Thread(target=worker, daemon=True).start()


def build_export_variants():
    async def _collect(ids):
        async with async_playwright() as p:
            browser = await p.chromium.connect_over_cdp(CHROME_URL)
            page = None
            for ctx in browser.contexts:
                for pg in ctx.pages:
                    if "seller.wildberries.ru" in pg.url:
                        page = pg
                        break
                if page:
                    break

            if not page:
                return {"page_found": False, "rows": []}

            return await page.evaluate("""
            (ids) => {
                const selector = 'input[data-testid="Checkbox-table-cell-checkbox-simple-input"]';
                const result = [];

                for (const id of ids) {
                    let cb = null;
                    const boxes = document.querySelectorAll(selector);

                    for (const el of boxes) {
                        if (el.getAttribute('name') === String(id) || el.id === String(id)) {
                            cb = el;
                            break;
                        }
                    }

                    if (!cb) continue;

                    let node = cb;
                    let best = null;

                    for (let depth = 0; depth < 15 && node; depth++) {
                        const txt = node.innerText || '';
                        const count = node.querySelectorAll ? node.querySelectorAll(selector).length : 0;

                        if (count === 1 && txt.includes('Арт.') && (txt.includes('P-р') || txt.includes('Р-р') || txt.includes('SHO-'))) {
                            best = node;
                            break;
                        }

                        node = node.parentElement;
                    }

                    if (!best) {
                        node = cb;

                        for (let depth = 0; depth < 15 && node; depth++) {
                            const txt = node.innerText || '';

                            if (txt.includes('Арт.') && (txt.includes('P-р') || txt.includes('Р-р') || txt.includes('SHO-'))) {
                                best = node;
                                break;
                            }

                            node = node.parentElement;
                        }
                    }

                    if (best) {
                        result.push(best.innerText || '');
                    }
                }

                return {page_found: true, rows: result};
            }
            """, ids)

    def _norm(value):
        if value is None:
            return ""
        return str(value).strip().lower().replace("ё", "е")

    def _norm_size(value):
        if value is None:
            return ""

        s = (
            str(value).strip().upper()
            .replace(" ", "")
            .replace("–", "-")
            .replace("—", "-")
            .replace("‑", "-")
            .replace("−", "-")
            .replace("/", "-")
        )

        # Нормализация размеров WP:
        # S–M, S/M, S M -> S-M
        # M–L, M/L, M L -> M-L
        # L–XL, L/XL, L XL -> L-XL
        s = re.sub(r"[^A-Z0-9-]", "", s)

        if s in ("SM", "S-M"):
            return "S-M"

        if s in ("ML", "M-L"):
            return "M-L"

        if s in ("LXL", "L-XL", "LXl"):
            return "L-XL"

        return s

    def _color_code(value):
        value = _norm(value)

        if value in ("bl", "black", "черные", "черный", "чёрные", "чёрный"):
            return "BL"

        if value in ("wh", "white", "белые", "белый"):
            return "WH"

        return value.upper()

    try:
        if not build_found_ids:
            log("Сборка: сначала выполните поиск")
            return

        query = build_search_var.get().strip()

        # ИП определяется непосредственно на странице WB.
        target, ip_name = detect_wb_ip()

        if not target:
            log("Сборка: не удалось определить ИП WB")
            try:
                build_status.config(text="ИП WB не определён")
            except:
                pass
            return

        log(f"Сборка: обнаружен {ip_name} → Excel: {target}")

        import asyncio
        result = asyncio.run(_collect(build_found_ids))

        if not result.get("page_found"):
            log("Сборка: WB не найден")
            return

        rows = result.get("rows", [])
        parsed = []

        # Сначала определяем группу товара
        q = query.strip().upper()
        group_key = None

        for candidate in ("FU-", "WP-", "SHO-", "SB-"):
            if q.startswith(candidate):
                group_key = candidate
                break

        if not group_key:
            log(f"Сборка: для поиска '{query}' нет карты Excel")
            return

        # SHO и SB товары идут без размера
        if group_key in ("SHO-", "SB-"):
            pattern = re.compile(
                r"Арт\.?\s*([A-Za-zА-Яа-я0-9_-]+)\s*/\s*([A-Za-zА-Яа-я0-9_-]+)",
                re.IGNORECASE | re.DOTALL
            )
        else:
            pattern = re.compile(
                r"Арт\.?\s*([A-Za-zА-Яа-я0-9_-]+)\s*/\s*([A-Za-zА-Яа-я0-9_-]+).*?[PР]\s*[-‑–—]?\s*р\s*([A-Za-zА-Яа-я0-9_-]+)",
                re.IGNORECASE | re.DOTALL
            )

        # SHO не содержит размера: Арт. SHO-XXXXX/BL
        pattern_sho = re.compile(
            r"Арт\.?\s*([A-Za-zА-Яа-я0-9_-]+)\s*/\s*([A-Za-zА-Яа-я0-9_-]+)",
            re.IGNORECASE
        )

        def _extract_exact_wp_size(row_text, old_size):
            """
            Точный разбор размеров WP.
            """
            text = str(row_text).upper().replace("–", "-").replace("—", "-")

            if group_key == "WP-":
                if re.search(r"\\bL\s*[-/]?\s*XL\\b", text):
                    return "L-XL"

                if re.search(r"\\bM\s*[-/]?\s*L\\b", text):
                    return "M-L"

                if re.search(r"\\bS\s*[-/]?\s*M\\b", text):
                    return "S-M"

            return _norm_size(old_size)

        for row_text in rows:
            if group_key in ("SHO-", "SB-"):
                m_sho = pattern_sho.search(row_text)
                if not m_sho:
                    continue

                article = m_sho.group(1).strip()
                color = _color_code(m_sho.group(2))
                size = "NO_SIZE"

                if group_key == "SHO-":
                    log(f"Сборка: SHO цвет определён → {color}")
                else:
                    log(f"Сборка: SB найден → {color}/NOSIZE")
                    color = "NO_COLOR"

                parsed.append((article, color, size))
                continue

            m = pattern.search(row_text)
            if not m:
                continue

            article = m.group(1).strip()
            color = _color_code(m.group(2))
            if group_key == "SHO-":
                size = "NO_SIZE"
                log(f"Сборка: SHO цвет определён → {color}")
            else:
                size = _extract_exact_wp_size(row_text, m.group(3))
                log(f"Сборка: WB размер определён → {size}")

            parsed.append((article, color, size))

        if not parsed:
            log("Сборка: не удалось распознать цвет и размер")
            return

        counts = {}
        for article, color, size in parsed:
            key = (color, size)
            counts[key] = counts.get(key, 0) + 1

        excel_path = os.path.join(BASE_DIR, "List_podbora.xlsx")
        if not os.path.exists(excel_path):
            # поддержка нового имени таблицы, которое мы создавали
            alt = os.path.join(BASE_DIR, "List_podbora_READY_FULL_SIZES.xlsx")
            if os.path.exists(alt):
                excel_path = alt
            else:
                log("Сборка: List_podbora.xlsx не найден рядом с программой")
                return

        if not OPENPYXL_AVAILABLE:
            log("Сборка: openpyxl не установлен")
            return

        from openpyxl import load_workbook
        from openpyxl.cell.cell import MergedCell

        wb = load_workbook(excel_path)
        ws = wb.active

        # ============================================================
        # ЖЁСТКАЯ КАРТА ТАБЛИЦЫ.
        # Больше не ищем блок владельца по всему листу.
        #
        # Левая таблица = Митрофанова
        # Правая таблица = Мальгин
        #
        # Для каждого блока задаём точные границы:
        #   group_row  - строка заголовка FU-/SHO-/WP-
        #   size_row   - строка размеров
        #   color_rows - строки BL/WH
        #   col_from/col_to - только свои колонки владельца
        # ============================================================

        TABLE_MAP = {
            "Митрофанова": {
                "FU-": {
                    "sizes": {
                        "4XS": "B4", "3XS": "C4", "2XS": "D4",
                        "XS": "E4", "S": "F4", "M": "G4",
                        "L": "H4", "XL": "I4", "2XL": "J4"
                    },
                    "colors": {"BL": 5, "WH": 6}
                },
                "SHO-": {
                    "sizes": {"NO_SIZE": "C9"},
                    "colors": {"BL": 10, "WH": 10}
                },
                "SB-": {
                    "sizes": {"NO_SIZE": "F10"},
                    "colors": {"NO_COLOR": 10}
                },
                "WP-": {
                    "sizes": {
                        "S-M": "D13",
                        "M-L": "F13",
                        "L-XL": "H13"
                    },
                    "colors": {"BL": 14, "WH": 15}
                }
            },

            "Мальгин": {
                "FU-": {
                    "sizes": {
                        "4XS": "M4", "3XS": "N4", "2XS": "O4",
                        "XS": "P4", "S": "Q4", "M": "R4",
                        "L": "S4", "XL": "T4", "2XL": "U4"
                    },
                    "colors": {"BL": 5, "WH": 6}
                },
                "SHO-": {
                    "sizes": {"NO_SIZE": "M9"},
                    "colors": {"BL": 10, "WH": 10}
                },
                "SB-": {
                    "sizes": {"NO_SIZE": "Q10"},
                    "colors": {"NO_COLOR": 10}
                },
                "WP-": {
                    "sizes": {
                        "S-M": "O13",
                        "M-L": "Q13",
                        "L-XL": "S13"
                    },
                    "colors": {"BL": 14, "WH": 15}
                }
            }
        }

        block = TABLE_MAP[target][group_key]

        # Точная карта ячеек Excel. Никаких поисков по объединенным ячейкам.
        size_cells = block["sizes"]
        color_rows = block["colors"]

        # Очищаем ТОЛЬКО точные ячейки этого владельца и этого блока.
        from openpyxl.utils.cell import coordinate_from_string, column_index_from_string

        # Очищаем именно ячейки данных: берём столбец из адреса размера
        # и подставляем строку цвета. Саму строку заголовков размеров не трогаем.
        for row_no in color_rows.values():
            for cell_addr in size_cells.values():
                col_letter, _ = coordinate_from_string(cell_addr)
                col_no = column_index_from_string(col_letter)
                cell = ws.cell(row=row_no, column=col_no)

                if isinstance(cell, MergedCell):
                    continue

                cell.value = None

        written = 0
        skipped = []

        for (color, size), qty in counts.items():
            if group_key in ("SHO-", "SB-"):
                if target == "Митрофанова":
                    if group_key == "SHO-":
                        cell_addr = {"BL": "B10", "WH": "D10"}.get(color)
                    else:
                        cell_addr = "F10"
                else:
                    if group_key == "SHO-":
                        cell_addr = {"BL": "M10", "WH": "O10"}.get(color)
                    else:
                        cell_addr = "Q10"
                row_no = None
            else:
                row_no = color_rows.get(color)
                cell_addr = size_cells.get(_norm_size(size))

            if cell_addr is None:
                skipped.append(f"{color}/{size}")
                continue

            if group_key in ("SHO-", "SB-"):
                col_letter, row_from_addr = coordinate_from_string(cell_addr)
                cell = ws[cell_addr]
            else:
                col_letter, _ = coordinate_from_string(cell_addr)
                col_no = column_index_from_string(col_letter)
                cell = ws.cell(row=row_no, column=col_no)

            if isinstance(cell, MergedCell):
                skipped.append(f"{color}/{size} (объединенная ячейка)")
                continue

            cell.value = qty
            written += 1
            log(f"Сборка: {target} → {group_key} → {color}/{_norm_size(size)} = {qty} → ячейка {cell.coordinate}")

        try:
            wb.save(excel_path)
        except PermissionError:
            log("Сборка: закройте Excel-файл и повторите")
            return

        log(f"Сборка: записано сочетаний: {written} ✅")
        log(f"Сборка: таблица → {target} → {group_key}")

        if skipped:
            log("Сборка: некуда записать: " + ", ".join(skipped))

        try:
            build_status.config(
                text=f"{target}: {group_key} — записано {written}"
            )
        except:
            pass

    except Exception as e:
        log("Сборка размеры/цвета ошибка: " + str(e))



########################################################################################
# BEGIN SOURCE: 04_ui_shell.py
########################################################################################

# Современный каркас интерфейса WB Loader v22.
# В этом модуле только UI: рабочая логика из остальных модулей не меняется.

root = tk.Tk()
root.title("WB LOADER — v159 Dashboard")
# Keep the application within the requested 1400px width and use a responsive layout.
root.geometry("1380x900")
root.minsize(1050, 700)
root.maxsize(1920, 1200)

# ===== PALETTE =====
BG = "#080A12"
SIDEBAR = "#0D101B"
PANEL = "#111522"
PANEL_2 = "#171B2A"
PANEL_3 = "#1C2031"
PURPLE = "#8B2CFF"
PURPLE_HOVER = "#A54DFF"
PURPLE_SOFT = "#2A1748"
WHITE = "#F5F6FB"
GRAY = "#9298AA"
GRAY_2 = "#62697C"
GREEN = "#31D17C"
RED = "#FF4D67"
BLUE = "#4E8CFF"
BORDER = "#292E42"
LOG_BG = "#090C15"

root.configure(bg=BG)
root.option_add("*Font", ("Segoe UI", 10))


# ===== APPLICATION-WIDE CLIPBOARD SHORTCUTS =====
# Install handlers on Tk widget CLASS bindings (before the default class
# handlers), not only bind_all. This makes Ctrl+C/X/V reliable in every
# Entry/Text/Combobox, including modal Toplevel dialogs and dynamically
# created API token fields.
def _wb_clipboard_widget(event=None):
    return getattr(event, "widget", None) if event is not None else root.focus_get()


def _wb_clipboard_copy(event=None):
    w = _wb_clipboard_widget(event)
    if w is None:
        return None
    try:
        cls = w.winfo_class()
        if cls in ("Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox"):
            try:
                a, b = w.index("sel.first"), w.index("sel.last")
                value = w.get()[a:b]
            except Exception:
                return "break"  # no selection: do not copy the whole secret/token
        elif cls == "Text":
            try:
                value = w.get("sel.first", "sel.last")
            except Exception:
                return "break"
        elif cls == "Treeview":
            selected = w.selection()
            if not selected:
                return "break"
            value = "\n".join("\t".join(str(v) for v in w.item(item, "values")) for item in selected)
        elif cls == "Listbox":
            selected = w.curselection()
            if not selected:
                return "break"
            value = "\n".join(str(w.get(i)) for i in selected)
        else:
            return None
        w.clipboard_clear()
        w.clipboard_append(str(value))
        w.update_idletasks()
        return "break"
    except Exception:
        return "break"


def _wb_clipboard_cut(event=None):
    w = _wb_clipboard_widget(event)
    if w is None:
        return None
    result = _wb_clipboard_copy(event)
    if result != "break":
        return result
    try:
        cls = w.winfo_class()
        if cls in ("Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox"):
            if cls == "TCombobox" and str(w.cget("state")) == "readonly":
                return "break"
            w.delete("sel.first", "sel.last")
        elif cls == "Text":
            w.delete("sel.first", "sel.last")
        return "break"
    except Exception:
        return "break"


def _wb_clipboard_paste(event=None):
    w = _wb_clipboard_widget(event)
    if w is None:
        return None
    try:
        value = w.clipboard_get()
    except Exception:
        return "break"
    try:
        cls = w.winfo_class()
        if cls in ("Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox"):
            if str(w.cget("state")) in ("disabled", "readonly"):
                return "break"
            try:
                w.delete("sel.first", "sel.last")
            except Exception:
                pass
            w.insert("insert", value)
            return "break"
        if cls == "Text":
            try:
                w.delete("sel.first", "sel.last")
            except Exception:
                pass
            w.insert("insert", value)
            return "break"
        return None
    except Exception:
        return "break"


def _wb_select_all(event=None):
    w = _wb_clipboard_widget(event)
    if w is None:
        return None
    try:
        cls = w.winfo_class()
        if cls in ("Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox"):
            w.selection_range(0, "end")
            w.icursor("end")
            return "break"
        if cls == "Text":
            w.tag_add("sel", "1.0", "end-1c")
            return "break"
        if cls == "Treeview":
            w.selection_set(w.get_children(""))
            return "break"
        if cls == "Listbox":
            w.selection_set(0, "end")
            return "break"
    except Exception:
        pass
    return None


# Class bindings run before Tk's stock class bindings, preventing duplicate
# pastes and ensuring consistent behavior in the main window and all dialogs.
for _wb_class in ("Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox", "Text", "Treeview", "Listbox"):
    root.bind_class(_wb_class, "<Control-c>", _wb_clipboard_copy)
    root.bind_class(_wb_class, "<Control-C>", _wb_clipboard_copy)
    root.bind_class(_wb_class, "<Control-x>", _wb_clipboard_cut)
    root.bind_class(_wb_class, "<Control-X>", _wb_clipboard_cut)
    root.bind_class(_wb_class, "<Control-v>", _wb_clipboard_paste)
    root.bind_class(_wb_class, "<Control-V>", _wb_clipboard_paste)
    root.bind_class(_wb_class, "<Shift-Insert>", _wb_clipboard_paste)
    root.bind_class(_wb_class, "<Control-a>", _wb_select_all)
    root.bind_class(_wb_class, "<Control-A>", _wb_select_all)

# Fallback for custom widgets that forward key events through bind_all.
root.bind_all("<Control-v>", _wb_clipboard_paste, add="+")
root.bind_all("<Control-V>", _wb_clipboard_paste, add="+")


def style_card(frame):
    try:
        frame.configure(bg=PANEL, highlightbackground=BORDER, highlightthickness=1, bd=0)
    except Exception:
        pass


def _nav_button(parent, text, command):
    return tk.Button(
        parent,
        text=text,
        command=command,
        anchor="w",
        padx=16,
        pady=11,
        bd=0,
        relief="flat",
        bg=SIDEBAR,
        fg="#C8CDDB",
        activebackground=PURPLE_SOFT,
        activeforeground=WHITE,
        cursor="hand2",
        font=("Segoe UI", 10),
    )


def _small_badge(parent, text, fg=PURPLE):
    return tk.Label(
        parent,
        text=text,
        bg=PANEL_3,
        fg=fg,
        padx=7,
        pady=2,
        font=("Segoe UI", 8, "bold"),
    )


# ===== MAIN LAYOUT =====
app = tk.Frame(root, bg=BG)
app.pack(fill="both", expand=True)

sidebar = tk.Frame(app, bg=SIDEBAR, width=236)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

brand = tk.Frame(sidebar, bg=SIDEBAR)
brand.pack(fill="x", padx=18, pady=(22, 22))

tk.Label(
    brand,
    text="WB",
    bg=SIDEBAR,
    fg=PURPLE,
    font=("Segoe UI", 25, "bold"),
).pack(side="left")

tk.Label(
    brand,
    text=" LOADER",
    bg=SIDEBAR,
    fg=WHITE,
    font=("Segoe UI", 21, "bold"),
).pack(side="left")

version_badge = tk.Label(
    brand,
    text="v184",
    bg=PURPLE_SOFT,
    fg="#D9B8FF",
    padx=6,
    pady=2,
    font=("Segoe UI", 8, "bold"),
)
version_badge.pack(side="left", padx=(8, 0), pady=(6, 0))

tk.Label(
    sidebar,
    text="РАЗДЕЛЫ",
    bg=SIDEBAR,
    fg=GRAY_2,
    font=("Segoe UI", 8, "bold"),
    anchor="w",
).pack(fill="x", padx=18, pady=(0, 6))

top_menu = tk.Frame(sidebar, bg=SIDEBAR)
top_menu.pack(fill="x", padx=8)

sidebar_spacer = tk.Frame(sidebar, bg=SIDEBAR)
sidebar_spacer.pack(fill="both", expand=True)

sidebar_footer = tk.Frame(sidebar, bg=SIDEBAR, highlightbackground=BORDER, highlightthickness=1)
sidebar_footer.pack(fill="x", padx=14, pady=14)

tk.Label(
    sidebar_footer,
    text="⚙  Настройки\nⓘ  О программе",
    justify="left",
    anchor="w",
    bg=SIDEBAR,
    fg="#BFC5D4",
    font=("Segoe UI", 9),
).pack(fill="x", padx=12, pady=(10, 5))

tk.Label(
    sidebar_footer,
    text="WB Loader 2.2.0",
    justify="left",
    anchor="w",
    bg=SIDEBAR,
    fg=GRAY_2,
    font=("Segoe UI", 8),
).pack(fill="x", padx=12, pady=(0, 10))

# Правая рабочая область прокручивается целиком по вертикали и горизонтали.
# Левая навигация остаётся неподвижной. Нижняя полоса прокручивает всю рабочую
# область, если её реальная ширина больше доступной ширины окна.
content_shell = tk.Frame(app, bg=BG)
content_shell.pack(side="left", fill="both", expand=True)

# Правая панель статуса находится СНАРУЖИ прокручиваемого Canvas.
# Поэтому она остаётся закреплённой у правого края окна во всех разделах,
# даже когда пользователь прокручивает длинную рабочую страницу.
right_drawer = tk.Frame(content_shell, width=326, bg=BG)
right_drawer.pack(side="right", fill="y")
right_drawer.pack_propagate(False)

content_canvas = tk.Canvas(
    content_shell, bg=BG, highlightthickness=0, bd=0,
    yscrollincrement=40, xscrollincrement=40
)
content_scrollbar = ttk.Scrollbar(
    content_shell, orient="vertical", command=content_canvas.yview
)
content_hscrollbar = ttk.Scrollbar(
    content_shell, orient="horizontal", command=content_canvas.xview
)
content_canvas.configure(
    yscrollcommand=content_scrollbar.set,
    xscrollcommand=content_hscrollbar.set
)
content_scrollbar.pack(side="right", fill="y")
# Horizontal scrolling is intentionally disabled: dashboard columns now adapt to the window width.
content_canvas.pack(side="left", fill="both", expand=True)

content = tk.Frame(content_canvas, bg=BG)
_content_window = content_canvas.create_window(
    (0, 0), window=content, anchor="nw"
)

def _wb_update_content_scrollregion(event=None):
    try:
        content.update_idletasks()
        content_canvas.configure(scrollregion=content_canvas.bbox("all"))
    except Exception:
        pass

def _wb_fit_content_width(event=None):
    # Пересчитываем размеры после раскладки вложенных виджетов: длинные формы
    # в разделах API и «Создание тем» должны увеличивать область прокрутки.
    try:
        viewport_width = max(1, content_canvas.winfo_width())
        viewport_height = max(1, content_canvas.winfo_height())
        content.update_idletasks()
        natural_height = max(content.winfo_reqheight(), content.winfo_height())
        content_height = max(viewport_height, natural_height)
        content_canvas.itemconfigure(_content_window, width=viewport_width, height=content_height)
        content_canvas.after_idle(_wb_update_content_scrollregion)
    except Exception:
        pass

def _wb_content_mousewheel(event):
    try:
        if getattr(event, "state", 0) & 0x0001:  # Shift + колесо: горизонтально
            if getattr(event, "delta", 0):
                step = -1 if event.delta > 0 else 1
                content_canvas.xview_scroll(step * 3, "units")
            return "break"
        if getattr(event, "delta", 0):
            step = -1 if event.delta > 0 else 1
            content_canvas.yview_scroll(step * 3, "units")
        elif getattr(event, "num", None) == 4:
            content_canvas.yview_scroll(-3, "units")
        elif getattr(event, "num", None) == 5:
            content_canvas.yview_scroll(3, "units")
    except Exception:
        pass
    return "break"

content.bind("<Configure>", _wb_fit_content_width, add="+")
content_canvas.bind("<Configure>", _wb_fit_content_width, add="+")
# Изменения содержимого отслеживаются через Configure у content и content_canvas.
content_canvas.bind("<Enter>", lambda e: content_canvas.bind_all("<MouseWheel>", _wb_content_mousewheel), add="+")
content_canvas.bind("<Leave>", lambda e: content_canvas.unbind_all("<MouseWheel>"), add="+")
content_canvas.bind("<Enter>", lambda e: content_canvas.bind_all("<Button-4>", _wb_content_mousewheel), add="+")
content_canvas.bind("<Enter>", lambda e: content_canvas.bind_all("<Button-5>", _wb_content_mousewheel), add="+")

# ===== TOP BAR =====
header_panel = tk.Frame(content, bg=BG, height=88)
header_panel.pack(fill="x", padx=14, pady=(12, 7))
header_panel.pack_propagate(False)

header_left = tk.Frame(header_panel, bg=BG)
header_left.pack(side="left", fill="y")

tk.Label(
    header_left,
    text="Рабочая панель",
    bg=BG,
    fg=WHITE,
    font=("Segoe UI", 19, "bold"),
    anchor="w",
).pack(anchor="w", pady=(8, 0))

tk.Label(
    header_left,
    text="Wildberries · фото · поставки · принты · Excel",
    bg=BG,
    fg=GRAY,
    font=("Segoe UI", 9),
    anchor="w",
).pack(anchor="w", pady=(2, 0))

header_right = tk.Frame(header_panel, bg=BG)
header_right.pack(side="right", fill="y")

chrome_top_panel = tk.Frame(header_right, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
chrome_top_panel.pack(side="right", padx=(10, 0), pady=7)

chrome_indicator = tk.Label(chrome_top_panel, text="●", bg=PANEL, fg=GREEN, font=("Segoe UI", 13, "bold"))
chrome_indicator.pack(side="left", padx=(12, 4), pady=10)

chrome_top_status = tk.Label(chrome_top_panel, text="Chrome: проверка...", bg=PANEL, fg=WHITE, width=21, anchor="w")
chrome_top_status.pack(side="left", padx=(0, 6))

chrome_main_button = tk.Button(
    chrome_top_panel,
    text="ЗАПУСТИТЬ CHROME",
    width=14,
    command=lambda: threading.Thread(target=start_chrome, daemon=True).start(),
    relief="flat",
    bd=0,
    bg=PURPLE,
    fg=WHITE,
    activebackground=PURPLE_HOVER,
    activeforeground=WHITE,
    cursor="hand2",
)
chrome_main_button.pack(side="left", padx=(4, 10), pady=8)

# ===== BODY =====
main_body = tk.Frame(content, bg=BG)
main_body.pack(fill="both", expand=True, padx=14, pady=(0, 10))

center_column = tk.Frame(main_body, bg=BG)
center_column.pack(side="left", fill="both", expand=True, padx=(0, 10))

# ===== KPI STRIP =====
kpi_strip = tk.Frame(center_column, bg=BG)
kpi_strip.pack(fill="x", pady=(0, 12))


def _make_kpi(parent, icon, title, value, accent, width=190):
    card = tk.Frame(parent, bg=PANEL, width=width, height=92, highlightbackground=BORDER, highlightthickness=1)
    card.pack(side="left", fill="x", expand=True, padx=(0, 10))
    card.pack_propagate(False)

    icon_box = tk.Label(card, text=icon, bg=PANEL_3, fg=accent, font=("Segoe UI Symbol", 18, "bold"), width=3)
    icon_box.pack(side="left", padx=(12, 8), pady=15, fill="y")

    text_box = tk.Frame(card, bg=PANEL)
    text_box.pack(side="left", fill="both", expand=True, pady=12)
    tk.Label(text_box, text=title, bg=PANEL, fg=GRAY, anchor="w", font=("Segoe UI", 8)).pack(fill="x")
    value_label = tk.Label(text_box, text=value, bg=PANEL, fg=WHITE, anchor="w", font=("Segoe UI", 18, "bold"))
    value_label.pack(fill="x", pady=(2, 0))
    return card, value_label


_, kpi_total_value = _make_kpi(kpi_strip, "▣", "Всего задач", "0", PURPLE)
_, kpi_done_value = _make_kpi(kpi_strip, "✓", "Обработано", "0", GREEN)
_, kpi_error_value = _make_kpi(kpi_strip, "×", "Ошибки", "0", RED)

ip_card = tk.Frame(kpi_strip, bg=PANEL, width=215, height=92, highlightbackground=BORDER, highlightthickness=1)
ip_card.pack(side="left", fill="x", expand=True)
ip_card.pack_propagate(False)

ip_icon = tk.Label(ip_card, text="♟", bg=PANEL_3, fg=BLUE, font=("Segoe UI Symbol", 18, "bold"), width=3)
ip_icon.pack(side="left", padx=(12, 8), pady=15, fill="y")
ip_text_box = tk.Frame(ip_card, bg=PANEL)
ip_text_box.pack(side="left", fill="both", expand=True, pady=12)
tk.Label(ip_text_box, text="Активный ИП", bg=PANEL, fg=GRAY, anchor="w", font=("Segoe UI", 8)).pack(fill="x")
kpi_ip_value = tk.Label(ip_text_box, text="Определяется...", bg=PANEL, fg=WHITE, anchor="w", font=("Segoe UI", 11, "bold"), wraplength=150)
kpi_ip_value.pack(fill="x", pady=(4, 0))

# Основной рабочий блок. Все существующие section_frame создаются именно внутри него.
work_area = tk.Frame(center_column, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
work_area.pack(fill="both", expand=True)
# Размеры рабочей области отслеживаются после её создания.
work_area.bind("<Configure>", _wb_fit_content_width, add="+")

# ===== RIGHT SLIDE-OUT STATUS DRAWER =====
# The status/log rail can be collapsed from every section. The slim arrow tab
# remains visible at the far-right edge even while the drawer is hidden.
# Контейнер right_drawer уже закреплён непосредственно в content_shell.
# Не помещаем его в main_body/content_canvas: иначе панель уезжала бы
# вместе со страницей при вертикальной прокрутке.
right_rail = tk.Frame(right_drawer, width=298, bg=BG)
right_rail.pack(side="left", fill="both", expand=True)
right_rail.pack_propagate(False)
right_drawer_open = True
_right_drawer_manual_override = False
_RIGHT_DRAWER_COLLAPSE_BELOW = 1450
_RIGHT_DRAWER_EXPAND_ABOVE = 1550


def _wb_set_right_drawer(opened):
    global right_drawer_open
    opened = bool(opened)
    if opened == right_drawer_open:
        return
    right_drawer_open = opened
    if right_drawer_open:
        right_rail.pack(side="left", fill="both", expand=True)
        right_drawer.configure(width=326)
        right_drawer_toggle.configure(text="›", width=2)
        right_drawer_toggle.configure(relief="flat", bg=PANEL_3, fg=WHITE)
    else:
        right_rail.pack_forget()
        right_drawer.configure(width=30)
        right_drawer_toggle.configure(text="‹", width=2)
        right_drawer_toggle.configure(relief="flat", bg=PURPLE, fg=WHITE)
    right_drawer.update_idletasks()
    content_shell.update_idletasks()
    try:
        root.after_idle(_wb_fit_content_width)
        root.after(100, _wb_fit_content_width)
        root.after(180, _wb_reflow_active_section)
    except Exception:
        pass


def toggle_right_drawer():
    global _right_drawer_manual_override
    _right_drawer_manual_override = True
    _wb_set_right_drawer(not right_drawer_open)


def _wb_auto_fit_right_drawer(event=None):
    """Keep the fixed status rail from squeezing the working page on narrow windows."""
    if _right_drawer_manual_override:
        return
    try:
        width = root.winfo_width()
        if width <= 1:
            return
        if width < _RIGHT_DRAWER_COLLAPSE_BELOW and right_drawer_open:
            _wb_set_right_drawer(False)
        elif width >= _RIGHT_DRAWER_EXPAND_ABOVE and not right_drawer_open:
            _wb_set_right_drawer(True)
    except Exception:
        pass

right_drawer_toggle = tk.Button(
    right_drawer, text="›", command=toggle_right_drawer,
    width=2, bd=0, relief="flat", bg=PANEL_3, fg=WHITE,
    activebackground=PURPLE, activeforeground=WHITE,
    cursor="hand2", font=("Segoe UI", 15, "bold")
)
right_drawer_toggle.pack(side="right", fill="y", padx=(2, 0))
root.bind("<Configure>", _wb_auto_fit_right_drawer, add="+")
try:
    root.after(350, _wb_auto_fit_right_drawer)
except Exception:
    pass

# ===== PROGRESS CARD =====
status_frame = tk.Frame(right_rail, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
status_frame.pack(fill="x", pady=(0, 6))

progress_head = tk.Frame(status_frame, bg=PANEL)
progress_head.pack(fill="x", padx=10, pady=(7, 2))
tk.Label(progress_head, text="▌ Прогресс", bg=PANEL, fg=WHITE, font=("Segoe UI", 11, "bold")).pack(side="left")
progress_percent_label = tk.Label(progress_head, text="0%", bg=PANEL, fg="#C997FF", font=("Segoe UI", 10, "bold"))
progress_percent_label.pack(side="right")

progress_content = tk.Frame(status_frame, bg=PANEL)
progress_content.pack(fill="x", padx=8, pady=(0, 4))

progress_ring = tk.Canvas(progress_content, width=82, height=82, bg=PANEL, highlightthickness=0, bd=0)
progress_ring.pack(side="left", padx=(0, 8))

progress_metrics = tk.Frame(progress_content, bg=PANEL)
progress_metrics.pack(side="left", fill="both", expand=True)

progress_label = tk.Label(progress_metrics, text="Обработано: 0 / 0", bg=PANEL, fg=WHITE, anchor="w", font=("Segoe UI", 10, "bold"))
progress_label.pack(fill="x", pady=(4, 2))

progress_bar = tk.Canvas(progress_metrics, height=12, bg=PANEL_3, highlightthickness=0, bd=0)
progress_bar.pack(fill="x", pady=(4, 7))
progress_bar.configure(width=180)

remaining_label = tk.Label(progress_metrics, text="Осталось: 0", bg=PANEL, fg=GRAY, anchor="w", font=("Segoe UI", 9))
remaining_label.pack(fill="x", pady=(1, 2))

time_label = tk.Label(progress_metrics, text="⏱ Время: 00:00   ⏳ Осталось: --:--", bg=PANEL, fg=GRAY, anchor="w", font=("Segoe UI", 8))
time_label.pack(fill="x", pady=(0, 3))

# ===== PREFIX PROGRESS =====
prefix_frame = tk.Frame(right_rail, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
prefix_frame.pack(fill="x", pady=(0, 6))

tk.Label(prefix_frame, text="▌ Прогресс по префиксам", bg=PANEL, fg=WHITE, font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", padx=10, pady=(6, 4))
prefix_cards = tk.Frame(prefix_frame, bg=PANEL)
prefix_cards.pack(fill="x", padx=6, pady=(0, 5))

prefix_widgets = {}
for i, prefix in enumerate(("FU-", "SHO-", "SB-", "WP-")):
    card = tk.Frame(prefix_cards, bg=PANEL_2, highlightbackground=BORDER, highlightthickness=1)
    card.grid(row=0, column=i, padx=3, sticky="nsew")
    prefix_cards.grid_columnconfigure(i, weight=1)
    tk.Label(card, text=prefix, bg=PANEL_2, fg=WHITE, font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=5, pady=(4, 1))
    state = tk.Label(card, text="Ожидание", bg=PANEL_2, fg=GRAY, font=("Segoe UI", 8))
    state.pack(anchor="w", padx=5, pady=(0, 2))
    bar = tk.Canvas(card, height=7, bg=PANEL_3, highlightthickness=0, bd=0)
    bar.pack(fill="x", padx=5, pady=(0, 4))
    prefix_widgets[prefix] = (state, bar)

# ===== CURRENT PROCESS =====
process_frame = tk.Frame(right_rail, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
process_frame.pack(fill="x", pady=(0, 6))

process_title_row = tk.Frame(process_frame, bg=PANEL)
process_title_row.pack(fill="x", padx=10, pady=(6, 2))
tk.Label(process_title_row, text="▌ Текущий процесс", bg=PANEL, fg=WHITE, font=("Segoe UI", 10, "bold")).pack(side="left")
current_mode_badge = _small_badge(process_title_row, "ОЖИДАНИЕ", GRAY)
current_mode_badge.pack(side="right")

process_grid = tk.Frame(process_frame, bg=PANEL)
process_grid.pack(fill="x", padx=10, pady=(0, 5))

current_stage_value = tk.Label(process_grid, text="Ожидание", bg=PANEL, fg=WHITE, anchor="w")
current_prefix_value = tk.Label(process_grid, text="—", bg=PANEL, fg="#C997FF", anchor="w", font=("Segoe UI", 9, "bold"))
current_item_value = tk.Label(
    process_grid, text="—", bg=PANEL, fg=WHITE,
    anchor="w", justify="left", wraplength=150,
)
for r, (name, widget) in enumerate((("Этап:", current_stage_value), ("Префикс:", current_prefix_value), ("Текущий объект:", current_item_value))):
    tk.Label(process_grid, text=name, bg=PANEL, fg=GRAY, anchor="w", width=15).grid(row=r, column=0, sticky="w", pady=2)
    widget.grid(row=r, column=1, sticky="ew", pady=1)
process_grid.grid_columnconfigure(1, weight=1)


def _wb_fit_current_item_label(_event=None):
    try:
        process_grid.update_idletasks()
        available = max(105, process_grid.winfo_width() - 112)
        current_item_value.configure(wraplength=available)
    except Exception:
        pass


process_frame.bind("<Configure>", _wb_fit_current_item_label, add="+")
try:
    root.after(250, _wb_fit_current_item_label)
except Exception:
    pass

# ===== SERVICE STATUS =====
services_frame = tk.Frame(right_rail, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
services_frame.pack(fill="x", pady=(0, 6))

tk.Label(services_frame, text="▌ Статус сервисов", bg=PANEL, fg=WHITE, font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", padx=10, pady=(5, 3))
services_row = tk.Frame(services_frame, bg=PANEL)
services_row.pack(fill="x", padx=5, pady=(0, 4))

service_labels = {}
for i, (key, icon, name) in enumerate((("chrome", "◉", "Chrome"), ("wb", "WB", "Wildberries"), ("ps", "Ps", "Photoshop"), ("excel", "X", "Excel"))):
    card = tk.Frame(services_row, bg=PANEL_2, highlightbackground=BORDER, highlightthickness=1)
    card.grid(row=0, column=i, padx=3, sticky="nsew")
    services_row.grid_columnconfigure(i, weight=1)
    tk.Label(card, text=icon, bg=PANEL_2, fg=PURPLE if key != "excel" else GREEN, font=("Segoe UI", 9, "bold")).pack(pady=(3, 0))
    tk.Label(card, text=name, bg=PANEL_2, fg=WHITE, font=("Segoe UI", 7, "bold")).pack()
    status = tk.Label(card, text="● ожидание", bg=PANEL_2, fg=GRAY, font=("Segoe UI", 7))
    status.pack(pady=(0, 3))
    service_labels[key] = status

# ===== LOG CARD =====
log_area = tk.Frame(right_rail, bg=PANEL, highlightbackground=BORDER, highlightthickness=1)
log_area.pack(fill="both", expand=True, pady=(0, 2))
log_area.configure(height=260)
log_area.pack_propagate(False)

log_header = tk.Frame(log_area, bg=PANEL)
log_header.pack(fill="x", padx=10, pady=(6, 3))
tk.Label(log_header, text="▌ Лог работы", bg=PANEL, fg=WHITE, font=("Segoe UI", 10, "bold")).pack(side="left")

status_bar = tk.Frame(log_area, bg=PANEL_2, height=30)
status_bar.pack(side="bottom", fill="x")


def _draw_progress_ring(percent=0):
    try:
        progress_ring.delete("all")
        p = max(0, min(100, float(percent)))
        progress_ring.create_oval(7, 7, 75, 75, outline=PANEL_3, width=8)
        if p > 0:
            progress_ring.create_arc(7, 7, 75, 75, start=90, extent=-(p * 3.6), style="arc", outline=PURPLE, width=8)
        progress_ring.create_text(41, 35, text=f"{int(p)}%", fill=WHITE, font=("Segoe UI", 13, "bold"))
        progress_ring.create_text(41, 51, text="общий", fill=GRAY, font=("Segoe UI", 6))
    except Exception:
        pass


def clear_work():
    for widget in work_area.winfo_children():
        widget.pack_forget()


_wb_active_section_frame = None


def open_section(frame):
    global _wb_active_section_frame
    _wb_active_section_frame = frame
    clear_work()
    frame.pack(fill="both", expand=True, padx=18, pady=18)
    # Measure the actual center workspace after the sidebar and slide-out rail
    # have settled; the right rail may be open, collapsed or manually toggled.
    try:
        content_canvas.yview_moveto(0)
        root.after_idle(_wb_fit_content_width)
        root.after(120, _wb_fit_content_width)

        def _reflow_section_toolbars():
            try:
                _wb_apply_responsive_button_grids(frame)
            except Exception:
                pass

        root.after(120, _reflow_section_toolbars)
        root.after(360, _reflow_section_toolbars)
        root.after(720, _reflow_section_toolbars)
    except Exception:
        pass


_draw_progress_ring(0)



########################################################################################
# BEGIN SOURCE: 05_prints_photoshop.py
########################################################################################

# Сбор принтов из PDF и обработка Photoshop
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

# ===== СБОР ПРИНТОВ / PDF =====
print_pdf_path = ""

def choose_print_pdf():
    """Позволяет выбрать сразу несколько PDF листов подбора от разных ИП."""
    global print_pdf_path, print_pdf_paths

    initial_dir = dialog_history.get("print_pdf_dir", "")
    if not os.path.isdir(initial_dir):
        initial_dir = os.path.expanduser("~")

    paths = filedialog.askopenfilenames(
        title="Выберите PDF листы подбора (можно несколько от разных ИП)",
        initialdir=initial_dir,
        filetypes=[("PDF файлы", "*.pdf"), ("Все файлы", "*.*")]
    )
    if not paths:
        return

    print_pdf_paths = list(paths)
    print_pdf_path = print_pdf_paths[0] if print_pdf_paths else ""
    dialog_history["print_pdf_dir"] = os.path.dirname(print_pdf_paths[0])
    save_dialog_history()
    names = [os.path.basename(x) for x in print_pdf_paths]
    preview = "\\n".join(names[:5])
    if len(names) > 5:
        preview += f"\\n… и ещё {len(names) - 5}"
    print_pdf_status.config(
        text=f"Выбрано PDF: {len(print_pdf_paths)}\\n{preview}"
    )
    log(f"Принты: выбрано PDF от разных ИП → {len(print_pdf_paths)} файл(ов)")
    for path in print_pdf_paths:
        log(f"Принты: PDF в очереди → {path}")


def choose_print_source_dir():
    global PRINT_SOURCE_DIR
    path = filedialog.askdirectory(
        title="Выберите папку, откуда брать принты",
        initialdir=PRINT_SOURCE_DIR if os.path.isdir(PRINT_SOURCE_DIR) else None
    )
    if not path:
        return
    PRINT_SOURCE_DIR = path
    save_print_paths()
    try:
        print_source_label.config(text=f"Откуда брать принты:\n{PRINT_SOURCE_DIR}")
    except Exception:
        pass
    log(f"Принты: папка источника → {PRINT_SOURCE_DIR}")


def choose_print_dest_dir():
    global PRINT_DEST_DIR
    path = filedialog.askdirectory(
        title="Выберите папку, куда складывать принты",
        initialdir=PRINT_DEST_DIR if os.path.isdir(PRINT_DEST_DIR) else None
    )
    if not path:
        return
    PRINT_DEST_DIR = path
    save_print_paths()
    try:
        print_dest_label.config(text=f"Куда складывать:\n{PRINT_DEST_DIR}")
    except Exception:
        pass
    log(f"Принты: папка назначения → {PRINT_DEST_DIR}")


def _extract_print_articles(pdf_path):
    """Извлекает каждое появление артикула отдельно, включая повторные строки."""
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            raise RuntimeError("Не установлен PyMuPDF")

    article_re = re.compile(
        r"\b((?:FU|WP|SHO|SB|NA|KLEY)-[A-Za-zА-Яа-я0-9_-]+)(?:/(BL|WH))?\b",
        re.IGNORECASE
    )

    found = []
    doc = fitz.open(pdf_path)
    try:
        for page in doc:
            page_text = page.get_text("text")
            for match in article_re.finditer(page_text):
                raw = match.group(1).upper()
                color = match.group(2)
                color = color.upper() if color else ""
                clean = re.sub(r"^(FU|WP|SHO|SB|NA|KLEY)-", "", raw, flags=re.I)

                # Не объединяем совпадающие артикулы: каждая строка PDF
                # должна породить отдельный файл в папке результата.
                found.append({
                    "article": clean,
                    "color": color,
                    "colors": [color] if color else [],
                    "full": raw + ("/" + color if color else ""),
                    "page": page.number,
                    "pages": [page.number],
                    "quantity": 1,
                    "occurrence": len(found) + 1
                })
    finally:
        doc.close()

    return found


def _image_signature(path_or_bytes):
    """Возвращает устойчивый perceptual hash изображения для сравнения с PDF."""
    try:
        from PIL import Image
        import io
        if isinstance(path_or_bytes, (bytes, bytearray)):
            im = Image.open(io.BytesIO(path_or_bytes))
        else:
            im = Image.open(path_or_bytes)
        original_ratio = im.height / max(1, im.width)
        im = im.convert("RGB")
        # Убираем лишние поля и приводим к небольшому grayscale-хэшу.
        im.thumbnail((256, 256))
        gray = im.resize((32, 32)).convert("L")
        px = list(gray.get_flattened_data())
        avg = sum(px) / len(px)
        # Добавляем цветовую сигнатуру: она различает, например,
        # синий рисунок и разноцветный лист даже при разном масштабе.
        color = im.resize((32, 32)).convert("HSV")
        hist = [0] * 32
        for h, sat, val in color.get_flattened_data():
            if sat > 35 and val > 25:
                hist[min(31, int(h / 8))] += 1
        total = max(1, sum(hist))
        hist = tuple(round(v / total, 5) for v in hist)
        return (tuple(1 if x >= avg else 0 for x in px), hist, original_ratio)
    except Exception:
        return None

def _signature_distance(a, b):
    if not a or not b:
        return 10**9
    # a/b: (perceptual bits, colour histogram)
    try:
        bits_a, hist_a, ratio_a = a; bits_b, hist_b, ratio_b = b
        bit_score = sum(x != y for x, y in zip(bits_a, bits_b))
        colour_score = sum(abs(x-y) for x, y in zip(hist_a, hist_b)) * 400
        ratio_score = abs(ratio_a - ratio_b) * 250
        return bit_score + colour_score + ratio_score
    except Exception:
        return 10**9

def _extract_pdf_image_signatures(pdf_path):
    """Извлекает все встроенные изображения из PDF и их сигнатуры."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    result = []
    doc = fitz.open(pdf_path)
    try:
        seen = set()
        for page in doc:
            for item in page.get_images(full=True):
                xref = item[0]
                if xref in seen:
                    continue
                seen.add(xref)
                try:
                    data = doc.extract_image(xref).get("image")
                    sig = _image_signature(data)
                    if sig:
                        result.append(sig)
                except Exception:
                    pass
    finally:
        doc.close()
    return result


def _extract_pdf_page_signatures(pdf_path):
    """Сигнатуры изображений отдельно по каждой странице PDF."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    result = {}
    doc = fitz.open(pdf_path)
    try:
        for page in doc:
            refs = []
            for item in page.get_images(full=True):
                try:
                    data = doc.extract_image(item[0]).get("image")
                    sig = _image_signature(data)
                    if sig: refs.append(sig)
                except Exception:
                    pass
            result[page.number] = refs
    finally:
        doc.close()
    return result

def _find_print_files(article, pdf_signatures=None):
    """
    Ищет принты через структуру каталога.
    Пример:
    FU-SPYA5 -> папка SPYA -> SPYA5 BL.png / SPYA5 WH.png
    Возвращает список найденных файлов.
    """
    if not os.path.isdir(PRINT_SOURCE_DIR):
        return []

    article_u = article.upper()
    result = []

    # код папки: первые 4 символа (MUZP, SPYA, PRDR и т.д.)
    folder_key = article_u[:4]

    search_dirs = []
    for root_dir, dirs, files in os.walk(PRINT_SOURCE_DIR):
        for d in dirs:
            if d.upper() == folder_key:
                search_dirs.append(os.path.join(root_dir, d))

    # если папки нет - запасной поиск по всему каталогу
    if not search_dirs:
        search_dirs = [PRINT_SOURCE_DIR]

    for folder in search_dirs:
        for root_dir, dirs, files in os.walk(folder):
            for name in files:
                stem = os.path.splitext(name)[0].upper()
                if (
                    stem == article_u
                    or stem.startswith(article_u + " ")
                    or stem.startswith(article_u + "_")
                ):
                    result.append(os.path.join(root_dir, name))

    # Убираем дубли и оставляем только один принт на один артикул
    unique = []
    seen = set()
    for f in result:
        # Одинаковые имена в разных папках — это разные варианты принта.
        # Дедуплицируем только один и тот же полный путь.
        key = os.path.normcase(os.path.abspath(f))
        if key not in seen:
            seen.add(key)
            unique.append(f)

    # Выбираем файл по содержимому фотографии из PDF. Имя артикула
    # используется только для ограничения списка кандидатов.
    if unique and pdf_signatures:
        scored = []
        for path in unique:
            sig = _image_signature(path)
            score = min((_signature_distance(sig, ref) for ref in pdf_signatures), default=10**9)
            scored.append((score, path))
        
        if scored:
            scored.sort(key=lambda x: x[0])
            best_score, best_path = scored[0]
            
            # Если лучший результат явно лучше остальных (например, хэш совпал точнее),
            # возвращаем ТОЛЬКО его.
            return [best_path]
            
    if unique:
        return [unique[0]]

    return []

    # Сначала точное имя папки.
    for root_dir, dirs, files in os.walk(PRINT_SOURCE_DIR):
        for d in dirs:
            if d.upper().strip() == article_u:
                return os.path.join(root_dir, d)

    # Затем допускаем название папки с дополнительным текстом.
    for root_dir, dirs, files in os.walk(PRINT_SOURCE_DIR):
        for d in dirs:
            d_u = d.upper().strip()
            if d_u.startswith(article_u + " ") or d_u.startswith(article_u + "_"):
                return os.path.join(root_dir, d)

    return None


def _find_product_files(article):
    """Если отдельной папки нет, ищет файлы, начинающиеся с артикула."""
    article_u = article.upper()
    result = []

    if not os.path.isdir(PRINT_SOURCE_DIR):
        return result

    for root_dir, dirs, files in os.walk(PRINT_SOURCE_DIR):
        for name in files:
            stem = os.path.splitext(name)[0].upper()
            if stem == article_u or stem.startswith(article_u + "_") or stem.startswith(article_u + " "):
                result.append(os.path.join(root_dir, name))

    return result


def _copy_print_with_count(src_file, dest_folder, count=1):
    """Сохраняет один файл на артикул; число повторов указывает суффикс -N."""
    os.makedirs(dest_folder, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(src_file))

    # Удаляем только ранее созданные варианты ЭТОГО артикула в папке результата,
    # чтобы после повторного запуска не оставались одновременно BASE и BASE-2.
    try:
        for name in os.listdir(dest_folder):
            old_stem, old_ext = os.path.splitext(name)
            if old_ext.lower() == ext.lower() and (
                old_stem == stem or re.fullmatch(re.escape(stem) + r"-\d+", old_stem)
            ):
                old_path = os.path.join(dest_folder, name)
                if os.path.isfile(old_path):
                    os.remove(old_path)
    except OSError:
        pass

    suffix = f"-{count}" if count > 1 else ""
    output_name = f"{stem}{suffix}{ext}"
    destination = os.path.join(dest_folder, output_name)
    shutil.copy2(src_file, destination)
    return output_name


def collect_prints():
    """Собирает заказы из нескольких PDF и сохраняет один файл с суффиксом количества повторов."""
    try:
        paths = list(print_pdf_paths) if print_pdf_paths else ([print_pdf_path] if print_pdf_path else [])
        if not paths:
            messagebox.showwarning("Сбор принтов", "Сначала выберите один или несколько PDF.")
            return

        missing_files = [x for x in paths if not os.path.isfile(x)]
        if missing_files:
            raise RuntimeError("Не найдены PDF-файлы:\\n" + "\\n".join(missing_files))
        if not os.path.isdir(PRINT_SOURCE_DIR):
            raise RuntimeError(f"Не найдена папка каталога:\\n{PRINT_SOURCE_DIR}")

        os.makedirs(PRINT_DEST_DIR, exist_ok=True)
        total_articles = 0
        found_count = 0
        missing = []
        summary = []
        grouped = {}

        # Сначала обходим все PDF и суммируем принты по базовому артикулу без учёта цвета.
        for pdf_index, pdf_path in enumerate(paths, 1):
            log(f"Принты: [{pdf_index}/{len(paths)}] читаю PDF → {os.path.basename(pdf_path)}")
            articles = _extract_print_articles(pdf_path)
            pdf_signatures = _extract_pdf_image_signatures(pdf_path)
            pdf_page_signatures = _extract_pdf_page_signatures(pdf_path)
            total_articles += len(articles)
            log(f"Принты: PDF {pdf_index}: найдено строк артикулов → {len(articles)}; изображений → {len(pdf_signatures)}")

            if not articles:
                summary.append(f"{os.path.basename(pdf_path)}: артикулы не найдены")
                continue

            pdf_found = 0
            for item in articles:
                article = item["article"]
                item_signatures = []
                for page_no in item.get("pages", [item.get("page", -1)]):
                    item_signatures.extend(pdf_page_signatures.get(page_no, []))
                if not item_signatures:
                    item_signatures = pdf_signatures

                src_files = _find_print_files(article, item_signatures)
                if not src_files:
                    missing.append(f"{os.path.basename(pdf_path)}: {article}")
                    log(f"Принты: {article} → НЕ НАЙДЕН в каталоге")
                    continue

                prefix_match = re.match(r"^(FU|WP|SHO|SB|NA|KLEY)-", item["full"], re.I)
                prefix = prefix_match.group(1).upper() + "-" if prefix_match else "OTHER-"
                color = (item.get("color") or "").upper()
                dest_folder = os.path.join(PRINT_DEST_DIR, prefix)

                for src_file in src_files:
                    # Количество суммируем по базовому артикулу, НЕ учитывая цвет футболки.
                    # Например, FU-MURM1/WH (2 шт.) + FU-MURM1/BL (1 шт.) = MURM1-3.
                    # Для одного артикула создаём одну запись и один итоговый файл.
                    key = (prefix, article.upper())
                    if key not in grouped:
                        grouped[key] = {
                            "src_file": src_file,
                            "dest_folder": dest_folder,
                            "count": 0,
                            "full": item["full"],
                        }
                    grouped[key]["count"] += 1
                pdf_found += 1

            summary.append(f"{os.path.basename(pdf_path)}: найдено {pdf_found}/{len(articles)} строк артикулов")
            log(f"Принты: [{pdf_index}/{len(paths)}] завершён")

        # Записываем один файл на базовый артикул: -N означает общее количество из всех PDF и цветов.
        for entry in grouped.values():
            count = entry["count"]
            output_name = _copy_print_with_count(entry["src_file"], entry["dest_folder"], count)
            found_count += count
            if count > 1:
                log(f"Принты: {entry['full']} → {output_name} (всего {count} шт.)")
            else:
                log(f"Принты: {entry['full']} → {output_name}")

        msg = (
            f"Готово. Обработано PDF: {len(paths)}. "
            f"Собрано отдельных принтов: {found_count} из {total_articles}. "
            f"Уникальных файлов: {len(grouped)}."
        )
        if missing:
            msg += f" Не найдено: {len(missing)}."
        msg += "\\n" + "\\n".join(summary)
        print_pdf_info.config(text=msg)
        log(f"Принты: последовательная сборка завершена → {msg}")
        if missing:
            log("Принты: отсутствуют → " + ", ".join(missing))

    except Exception as e:
        log("Сбор принтов ошибка: " + str(e))
        try:
            print_pdf_info.config(text=f"Ошибка: {e}")
        except Exception:
            pass

def _get_collected_print_files():
    """Возвращает собранные принты по папкам назначения, без служебных файлов."""
    grouped = []
    if not os.path.isdir(PRINT_DEST_DIR):
        return grouped

    for root_dir, dirs, files in os.walk(PRINT_DEST_DIR):
        dirs.sort(key=str.upper)
        image_files = []
        for name in sorted(files, key=str.upper):
            ext = os.path.splitext(name)[1].lower()
            if ext in PHOTOSHOP_PRINT_EXTENSIONS:
                image_files.append(os.path.join(root_dir, name))
        if image_files:
            grouped.append((root_dir, image_files))
    return grouped


def _set_print_info_safe(text):
    """Безопасно обновляет подпись раздела из фонового потока."""
    try:
        root.after(0, lambda t=text: print_pdf_info.config(text=t))
    except Exception:
        pass


def _snapshot_matching_outputs(input_path):
    """Запоминает файлы с тем же именем принта во всех папках назначения.

    Action Photoshop может помнить последнюю папку Save As (например FU-) и
    сохранять туда PDF от принта, открытого из NA-/SB-/SHO-/WP-. Снимок нужен,
    чтобы после Action понять, какой файл был создан или обновлён именно сейчас.
    """
    input_path = os.path.abspath(input_path)
    stem = os.path.splitext(os.path.basename(input_path))[0].casefold()
    result = {}
    if not os.path.isdir(PRINT_DEST_DIR):
        return result
    for root_dir, _, files in os.walk(PRINT_DEST_DIR):
        for name in files:
            if os.path.splitext(name)[0].casefold() != stem:
                continue
            path = os.path.abspath(os.path.join(root_dir, name))
            if os.path.normcase(path) == os.path.normcase(input_path):
                continue
            try:
                result[os.path.normcase(path)] = os.stat(path).st_mtime_ns
            except OSError:
                pass
    return result


def _move_action_outputs_next_to_source(input_path, before_snapshot):
    """Переносит результат Action в папку исходного принта.

    Например: открыт `товары/NA-/1AUMA46.jpg`, а записанный Action по старой
    памяти Photoshop сделал `товары/FU-/1AUMA46.pdf`. После выполнения файл
    автоматически переносится в `товары/NA-/1AUMA46.pdf`.
    """
    input_path = os.path.abspath(input_path)
    target_dir = os.path.dirname(input_path)
    stem = os.path.splitext(os.path.basename(input_path))[0].casefold()
    moved = []

    if not os.path.isdir(PRINT_DEST_DIR):
        return moved

    for root_dir, _, files in os.walk(PRINT_DEST_DIR):
        for name in files:
            if os.path.splitext(name)[0].casefold() != stem:
                continue
            src = os.path.abspath(os.path.join(root_dir, name))
            src_norm = os.path.normcase(src)
            if src_norm == os.path.normcase(input_path):
                continue
            try:
                now_mtime = os.stat(src).st_mtime_ns
            except OSError:
                continue

            old_mtime = before_snapshot.get(src_norm)
            changed = old_mtime is None or old_mtime != now_mtime
            if not changed:
                continue

            # Уже сохранилось рядом с исходником — ничего делать не надо.
            if os.path.normcase(os.path.dirname(src)) == os.path.normcase(target_dir):
                continue

            dst = os.path.join(target_dir, os.path.basename(src))
            try:
                if os.path.exists(dst):
                    os.remove(dst)
                shutil.move(src, dst)
                moved.append((src, dst))
            except Exception as e:
                log(f"Photoshop: не удалось перенести результат {name}: {e}")

    return moved


def _delete_non_pdf_files_from_processed_folders(grouped_files):
    """После успешной Photoshop-обработки оставляет в папках только PDF.

    Удаляются только обычные файлы непосредственно из папок, которые входили
    в текущую очередь обработки. Подпапки не трогаются.
    """
    deleted = 0
    errors = []
    for folder, _files in grouped_files:
        if not os.path.isdir(folder):
            continue
        for name in os.listdir(folder):
            path = os.path.join(folder, name)
            if not os.path.isfile(path):
                continue
            if os.path.splitext(name)[1].lower() == ".pdf":
                continue
            try:
                os.remove(path)
                deleted += 1
                log(
                    "Photoshop: удалён исходник после обработки 🗑 → "
                    + os.path.relpath(path, PRINT_DEST_DIR)
                )
            except Exception as e:
                errors.append((path, str(e)))
                log(f"Photoshop: не удалось удалить {name}: {e}")
    return deleted, errors

# Управление паузой Photoshop-очереди. Пауза срабатывает между файлами:
# текущий уже запущенный Action безопасно завершается, следующий файл не открывается.
photoshop_paused = False
photoshop_running = False


def _set_photoshop_pause_button_safe():
    def _update():
        try:
            if photoshop_paused:
                photoshop_pause_btn.config(text="▶ ПРОДОЛЖИТЬ PHOTOSHOP")
            else:
                photoshop_pause_btn.config(text="⏸ ПАУЗА PHOTOSHOP")
        except Exception:
            pass
    try:
        root.after(0, _update)
    except Exception:
        pass


def toggle_photoshop_pause():
    global photoshop_paused
    if not photoshop_running:
        log("Photoshop: очередь сейчас не запущена")
        return
    photoshop_paused = not photoshop_paused
    _set_photoshop_pause_button_safe()
    if photoshop_paused:
        log("Photoshop: пауза включена ⏸ — текущий файл завершится, следующий не откроется")
        _set_print_info_safe("Photoshop: пауза — текущий файл завершается")
    else:
        log("Photoshop: продолжение ▶")


def _wait_photoshop_pause():
    while photoshop_paused:
        time.sleep(0.2)


def _photoshop_print_worker(grouped_files):
    """Открывает каждый собранный принт и запускает Photoshop Action «Споты»."""
    global photoshop_running, photoshop_paused
    photoshop_running = True
    photoshop_paused = False
    _set_photoshop_pause_button_safe()
    photoshop = None
    processed = 0
    failed = []
    total = sum(len(files) for _, files in grouped_files)

    try:
        import pythoncom
        import win32com.client

        # В отдельном Python-потоке COM нужно инициализировать отдельно.
        pythoncom.CoInitialize()
        try:
            log("Photoshop: подключаемся / запускаем Photoshop...")
            photoshop = win32com.client.Dispatch("Photoshop.Application")
            photoshop.Visible = True
            log(
                f"Photoshop: действие → {PHOTOSHOP_ACTION_SET} / {PHOTOSHOP_ACTION_NAME}; "
                f"файлов → {total}"
            )

            for folder_index, (folder, files) in enumerate(grouped_files, start=1):
                rel_folder = os.path.relpath(folder, PRINT_DEST_DIR)
                log(f"Photoshop: папка {folder_index}/{len(grouped_files)} → {rel_folder}")

                for file_index, file_path in enumerate(files, start=1):
                    _wait_photoshop_pause()
                    name = os.path.basename(file_path)
                    doc = None
                    try:
                        log(f"Photoshop: [{processed + 1}/{total}] открываю → {name}")
                        doc = photoshop.Open(os.path.abspath(file_path))

                        # Photoshop иногда ещё не готов выполнить Action сразу после Open().
                        # Явно делаем документ активным и даём интерфейсу закончить открытие.
                        try:
                            photoshop.ActiveDocument = doc
                        except Exception:
                            pass
                        time.sleep(1.5)

                        # До запуска запоминаем одноимённые результаты во всех папках.
                        # Это позволяет исправить "память" Save As у Photoshop: если Action
                        # сохранит NA-/SB-/SHO-/WP- принт в последнюю папку FU-, файл будет
                        # автоматически возвращён в папку того принта, который сейчас открыт.
                        output_snapshot = _snapshot_matching_outputs(file_path)

                        # Запускаем Photoshop Action штатным COM-методом.
                        # Важно: точное имя набора — «Определить 1».
                        photoshop.DoAction(PHOTOSHOP_ACTION_NAME, PHOTOSHOP_ACTION_SET)

                        # ВАЖНО: операция «Споты» сама содержит шаг сохранения.
                        # Раньше загрузчик ждал всего 0.8 сек., затем сразу делал Save/Close.
                        # Photoshop иногда ещё продолжал выполнять последние шаги Action,
                        # и закрытие документа ломало следующий шаг с ошибкой
                        # «Команда Выделение в данный момент недоступна».
                        # Поэтому даём операции короткое время полностью завершиться и НЕ вызываем Save повторно.
                        # 1.5 сек. — ускоренный режим, как запрошено.
                        time.sleep(1.5)

                        # Переносим только тот одноимённый файл, который Action создал/изменил
                        # на этом шаге, в папку исходного принта.
                        moved_outputs = _move_action_outputs_next_to_source(file_path, output_snapshot)
                        for src_path, dst_path in moved_outputs:
                            log(
                                "Photoshop: результат перенесён рядом ✅ → "
                                f"{os.path.relpath(dst_path, PRINT_DEST_DIR)}"
                            )

                        # Закрываем только если документ всё ещё открыт.
                        # 2 = закрыть без дополнительного сохранения: сохранение уже выполнено Action «Споты».
                        try:
                            if photoshop.Documents.Count > 0:
                                try:
                                    photoshop.ActiveDocument = doc
                                except Exception:
                                    pass
                                time.sleep(0.3)
                                doc.Close(2)
                                time.sleep(0.5)
                        except Exception:
                            # Если Action сам закрыл документ — это нормальная ситуация.
                            pass

                        processed += 1
                        log(f"Photoshop: готово ✅ → {name}")
                        _set_print_info_safe(f"Photoshop: обработано {processed} из {total}")

                    except Exception as e:
                        failed.append(name)
                        log(f"Photoshop: ошибка ❌ → {name}: {e}")

                        # При ошибке Action НЕ закрываем текущий документ.
                        # Так можно сразу посмотреть в Photoshop, на каком шаге операция остановилась,
                        # и вручную нажать Play для проверки. Очередь тоже останавливаем,
                        # чтобы не открыть подряд десятки файлов с одной и той же ошибкой.
                        raise RuntimeError(
                            f"Операция «{PHOTOSHOP_ACTION_NAME}» остановилась на файле {name}. "
                            f"Файл оставлен открытым в Photoshop для проверки. Ошибка: {e}"
                        ) from e

            # Очередь завершилась без остановки на ошибке — очищаем рабочие папки:
            # оставляем только готовые PDF, исходные JPG/PNG и прочие файлы удаляем.
            deleted_non_pdf, cleanup_errors = _delete_non_pdf_files_from_processed_folders(grouped_files)

            result = (
                f"Photoshop: готово. Обработано {processed} из {total}. "
                f"Удалено не-PDF файлов: {deleted_non_pdf}."
            )
            if failed:
                result += f" Ошибок обработки: {len(failed)}."
            if cleanup_errors:
                result += f" Ошибок удаления: {len(cleanup_errors)}."
            log(result)
            _set_print_info_safe(result)

        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    except Exception as e:
        log("Photoshop: обработка остановлена ❌ " + str(e))
        _set_print_info_safe(f"Photoshop: ошибка — {e}")
    finally:
        photoshop_running = False
        photoshop_paused = False
        _set_photoshop_pause_button_safe()


def start_photoshop_print_processing():
    """Ручной запуск: после проверки собранных файлов пользователь нажимает отдельную кнопку."""
    global photoshop_paused
    if photoshop_running:
        messagebox.showinfo("Photoshop", "Обработка Photoshop уже запущена.")
        return
    photoshop_paused = False
    _set_photoshop_pause_button_safe()
    grouped_files = _get_collected_print_files()
    total = sum(len(files) for _, files in grouped_files)

    if total == 0:
        messagebox.showwarning(
            "Photoshop",
            f"В папке назначения нет принтов для обработки:\n{PRINT_DEST_DIR}"
        )
        return

    folders = len(grouped_files)
    ok = messagebox.askyesno(
        "Обработать в Photoshop?",
        f"Найдено папок: {folders}\n"
        f"Найдено принтов: {total}\n\n"
        f"Будет запущена операция:\n"
        f"{PHOTOSHOP_ACTION_SET} → {PHOTOSHOP_ACTION_NAME}\n\n"
        f"Программа зайдёт в каждую папку и обработает каждый принт.\n"
        f"Запустить?"
    )
    if not ok:
        log("Photoshop: запуск отменён пользователем")
        return

    threading.Thread(
        target=_photoshop_print_worker,
        args=(grouped_files,),
        daemon=True
    ).start()



########################################################################################
# BEGIN SOURCE: 06_prints_ui.py
########################################################################################

# Контейнеры разделов и интерфейс принтов.
# Рабочие функции берутся из предыдущих модулей без изменений.


def section_frame(title):
    frame = tk.LabelFrame(
        work_area,
        text=title,
        padx=18,
        pady=16,
        bg=PANEL,
        fg=WHITE,
        bd=0,
        relief="flat",
        highlightbackground=BORDER,
        highlightthickness=1,
        font=("Segoe UI", 12, "bold"),
    )
    return frame


settings_frame = section_frame("  ⚙  Общие настройки")
upload_frame = section_frame("  📷  Ручная поставка фото")
main_frame = section_frame("  ⭐  Главное фото")
control_frame = section_frame("  ⚙  Управление")
history_frame = section_frame("  💰  Цены и скидки · Excel")
stock_frame = section_frame("  📦  Ручные остатки")
chrome_frame = tk.Frame(work_area, bg=PANEL)
telegram_frame = section_frame("  🤖  Бот Telegram — заказы")
orders_frame = tk.Frame(telegram_frame, bg=PANEL)
build_frame = section_frame("  🧩  Сборка товаров")
print_frame = section_frame("  🖼  Сбор картинок из PDF")

api_frame = section_frame("  🔌  API — Честный ЗНАК")
theme_frame = section_frame("  🎨  Создание тем")

# ===== Локальная история появления КИЗ в WB Loader (не является статусом ГИС МТ) =====
def _wb_history_db_path():
    folder = os.path.join(os.path.expanduser("~"), "WB_Loader_data")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "sales_history.sqlite3")

def _wb_history_connect():
    import sqlite3
    conn = sqlite3.connect(_wb_history_db_path())
    conn.execute("""
        CREATE TABLE IF NOT EXISTS seen_kiz (
            code_hash TEXT PRIMARY KEY,
            code_preview TEXT NOT NULL DEFAULT '',
            task_id TEXT NOT NULL DEFAULT '',
            sticker TEXT NOT NULL DEFAULT '',
            first_seen TEXT NOT NULL,
            last_seen TEXT NOT NULL,
            source_file TEXT NOT NULL DEFAULT '',
            occurrences INTEGER NOT NULL DEFAULT 1
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS operation_status (
            code_hash TEXT PRIMARY KEY,
            status TEXT NOT NULL DEFAULT 'Новый',
            updated_at TEXT NOT NULL,
            note TEXT NOT NULL DEFAULT ''
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS api_operation_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            task_id TEXT NOT NULL DEFAULT '',
            sticker TEXT NOT NULL DEFAULT '',
            code_hash TEXT NOT NULL DEFAULT '',
            operation TEXT NOT NULL DEFAULT 'Вывод из оборота',
            outcome TEXT NOT NULL DEFAULT 'Не отправлено',
            api_response TEXT NOT NULL DEFAULT '',
            document_id TEXT NOT NULL DEFAULT '',
            note TEXT NOT NULL DEFAULT ''
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS markznak_cis_conflicts (
            cis_hash TEXT PRIMARY KEY,
            cis_preview TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL
        )
    """)
    conn.commit()
    return conn

def open_wb_processing_dashboard():
    """Единый экран локальной обработки выгрузки WB. Не отправляет документы."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import hashlib
    from collections import Counter, defaultdict

    path = filedialog.askopenfilename(
        title="Выберите Excel Wildberries",
        filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
    )
    if not path:
        return
    try:
        import openpyxl
    except Exception:
        messagebox.showerror("Рабочий экран", f"Нужен пакет openpyxl:\n{sys.executable} -m pip install openpyxl")
        return

    def norm(v):
        return re.sub(r"\s+", " ", str(v or "")).strip().casefold()
    def fmt(v):
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v)
    def hm_for(row):
        return {norm(v): i for i, v in enumerate(row) if v is not None}
    def val(row, hm, key):
        ix = hm.get(norm(key))
        return row[ix] if ix is not None and ix < len(row) else ""

    wb = None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "КИЗ" not in wb.sheetnames or "Сборочные задания" not in wb.sheetnames:
            raise ValueError("В книге должны быть листы «КИЗ» и «Сборочные задания».")
        ti = wb["Сборочные задания"].iter_rows(values_only=True)
        th = hm_for(next(ti, ()))
        if norm("№ задания") not in th or norm("Статус задания") not in th:
            raise ValueError("В листе «Сборочные задания» нет столбцов «№ задания» и/или «Статус задания».")
        task_pair, task_id_map = defaultdict(list), defaultdict(list)
        for row in ti:
            tid, sticker = fmt(val(row, th, "№ задания")).strip(), fmt(val(row, th, "Стикер")).strip()
            status = fmt(val(row, th, "Статус задания")).strip()
            if not tid and not sticker:
                continue
            rec = {"id":tid, "sticker":sticker, "status":status}
            task_pair[(norm(tid), norm(sticker))].append(rec)
            if tid:
                task_id_map[norm(tid)].append(rec)

        ki = wb["КИЗ"].iter_rows(values_only=True)
        kh = hm_for(next(ki, ()))
        for required in ("№ задания", "Стикер", "КИЗ", "Тип операции"):
            if norm(required) not in kh:
                raise ValueError(f"На листе «КИЗ» нет столбца «{required}».")
        rows = []
        # Initialize before row parsing: the replacement-marker check below uses this
        # flag, while the confirmation dialog is shown after the rows have been read.
        normalize_replacement_as_gs = False
        for excel_row, row in enumerate(ki, start=2):
            tid = fmt(val(row, kh, "№ задания")).strip()
            sticker = fmt(val(row, kh, "Стикер")).strip()
            code = fmt(val(row, kh, "КИЗ"))
            op = fmt(val(row, kh, "Тип операции")).strip()
            if not (tid or sticker or code):
                continue
            pair = task_pair.get((norm(tid), norm(sticker)), [])
            matches = pair or task_id_map.get(norm(tid), [])
            statuses = sorted({m["status"] for m in matches if m["status"]})
            status = " / ".join(statuses)
            code_hash = hashlib.sha256(code.encode("utf-8")).hexdigest() if code else ""
            flags = []
            if not code: flags.append("Нет КИЗ")
            if chr(65533) in code and not (
                normalize_replacement_as_gs
                and code.count(chr(65533)) == 2
                and code.count(chr(65533) + "91EE12" + chr(65533) + "92") == 1
            ):
                flags.append("КИЗ содержит неподтверждённый U+FFFD")
            if not pair and matches: flags.append("Сверка только по № задания")
            if not matches: flags.append("Задание не найдено")
            if len(statuses) > 1: flags.append("Конфликт статусов")
            if statuses and any(norm(st) != norm("Продано") for st in statuses) and norm(op) == norm("Продажа"):
                flags.append("Продажа / статус задания требует проверки")
            if not flags: flags.append("Без локальных предупреждений")
            receipt = fmt(val(row, kh, "Номер чека")).strip()
            fn = fmt(val(row, kh, "Номер фискального накопителя")).strip()
            sale_date = fmt(val(row, kh, "Дата")).strip()
            if norm(op) == norm("Продажа"):
                if not receipt: flags.append("Нет номера чека")
                if not fn: flags.append("Нет номера фискального накопителя")
                if not sale_date: flags.append("Нет даты операции")
            rows.append({
                "Строка": excel_row, "№ задания":tid, "Стикер":sticker,
                "Статус задания":status, "Тип операции":op, "КИЗ":code,
                "Номер чека":receipt, "Номер фискального накопителя":fn, "Дата операции":sale_date,
                "Проверка":"; ".join(flags), "Статус ГИС МТ":"Не проверен", "_hash":code_hash,
                "_pair":bool(pair), "_statuses":statuses
            })
        wb.close()
        wb = None

        # A replacement glyph is not technically proof of GS. Allow a user-confirmed
        # derived representation only; preserve the original KIZ byte-for-byte/text-for-text.
        has_replacement_glyphs = any(chr(65533) in r["КИЗ"] for r in rows)
        normalize_replacement_as_gs = False
        if has_replacement_glyphs:
            normalize_replacement_as_gs = messagebox.askyesno(
                "GS-разделители в КИЗ",
                "В исходном Excel найден символ �. Ты подтвердил, что в твоём процессе "
                "это отображение GS-разделителя сканера.\n\n"
                "Заменять � на настоящий управляющий символ GS (ASCII 29) только в отдельном "
                "производном поле «КИЗ с GS»? Исходный КИЗ останется без изменений.\n\n"
                "Это не проверка ГИС МТ и не разрешение на отправку документов.",
            )
        for r in rows:
            r["_gs_confirmed"] = normalize_replacement_as_gs
            r["КИЗ с GS"] = r["КИЗ"].replace(chr(65533), chr(29)) if normalize_replacement_as_gs else r["КИЗ"]
            # Compact table display like MarkZnak: GTIN + serial only.
            # The full original/GS-normalized CIS remains untouched for all logic and payloads.
            r["КИЗ (GTIN + серийный номер)"] = _chz_display_cis(r["КИЗ с GS"])
            # The preliminary display flags were built before user confirmation.
            # Replace only the exact, confirmed GS-pattern warning; preserve all other warnings.
            if normalize_replacement_as_gs:
                exact_gs_pattern = (
                    r["КИЗ"].count(chr(65533)) == 2
                    and r["КИЗ"].count(chr(65533) + "91EE12" + chr(65533) + "92") == 1
                )
                if exact_gs_pattern:
                    check_text = str(r.get("Проверка", "") or "")
                    check_text = check_text.replace(
                        "КИЗ содержит неподтверждённый U+FFFD; ", ""
                    ).replace(
                        "КИЗ содержит неподтверждённый U+FFFD", ""
                    ).strip("; ")
                    r["Проверка"] = check_text or "GS-разделители подтверждены; остальные проверки выполнены отдельно"

        conn = _wb_history_connect()
        old_hashes = {r[0] for r in conn.execute("SELECT code_hash FROM seen_kiz")}
        conn.close()
        # Сначала помечаем записи по снимку истории ДО текущего импорта.
        for r in rows:
            r["История"] = "Ранее встречался" if r["_hash"] and r["_hash"] in old_hashes else "Новый в истории"

        # Затем фиксируем точные исходные значения КИЗ в локальной истории.
        # Это означает только «видели в выгрузке WB Loader», а не вывод из оборота.
        from datetime import datetime
        now = datetime.now().astimezone().isoformat(timespec="seconds")
        source_basename = os.path.basename(path)
        history_conn = _wb_history_connect()
        try:
            for r in rows:
                code = r["КИЗ"]
                if not code:
                    continue
                code_hash = hashlib.sha256(code.encode("utf-8")).hexdigest()
                existing = history_conn.execute(
                    "SELECT occurrences FROM seen_kiz WHERE code_hash = ?", (code_hash,)
                ).fetchone()
                preview = code[:48]
                if existing:
                    history_conn.execute(
                        """UPDATE seen_kiz SET last_seen=?, source_file=?, occurrences=occurrences+1,
                           task_id=?, sticker=?, code_preview=? WHERE code_hash=?""",
                        (now, source_basename, r["№ задания"], r["Стикер"], preview, code_hash)
                    )
                else:
                    history_conn.execute(
                        """INSERT INTO seen_kiz
                           (code_hash, code_preview, task_id, sticker, first_seen, last_seen, source_file, occurrences)
                           VALUES (?, ?, ?, ?, ?, ?, ?, 1)""",
                        (code_hash, preview, r["№ задания"], r["Стикер"], now, now, source_basename)
                    )
            history_conn.commit()
        finally:
            history_conn.close()
    except Exception as exc:
        try:
            if wb: wb.close()
        except Exception: pass
        messagebox.showerror("Рабочий экран", f"Не удалось прочитать Excel:\n{exc}")
        return

    # Подтягиваем локальный статус процесса для каждого точного исходного КИЗ.
    status_conn = _wb_history_connect()
    try:
        status_map = {h: (st, note) for h, st, note in status_conn.execute(
            "SELECT code_hash, status, note FROM operation_status"
        )}
    finally:
        status_conn.close()
    for r in rows:
        if r["_hash"] and r["_hash"] in status_map:
            r["Статус операции"] = status_map[r["_hash"]][0]
            r["_status_note"] = status_map[r["_hash"]][1]
        else:
            r["Статус операции"] = "Новый"
            r["_status_note"] = ""

    sales = [r for r in rows if norm(r["Тип операции"]) == norm("Продажа")]
    returns = [r for r in rows if norm(r["Тип операции"]) == norm("Возврат")]
    code_counts = Counter(r["КИЗ"] for r in sales if r["КИЗ"])
    duplicates = {code for code, count in code_counts.items() if count > 1}

    for r in rows:
        blockers = []
        if norm(r["Тип операции"]) != norm("Продажа"):
            blockers.append("Не продажа")
        if not r["КИЗ"]:
            blockers.append("Нет КИЗ")
        if chr(65533) in r["КИЗ"] and not (
            r.get("_gs_confirmed")
            and r["КИЗ"].count(chr(65533)) == 2
            and r["КИЗ"].count(chr(65533) + "91EE12" + chr(65533) + "92") == 1
        ):
            blockers.append("КИЗ содержит U+FFFD — GS-разделитель не подтверждён")
        if r["КИЗ"] and r["КИЗ"] in duplicates:
            blockers.append("Дубликат КИЗ в этой выгрузке")
        if not r["_pair"]:
            blockers.append("Нет точного совпадения задания + стикера")
        if not r["_statuses"]:
            blockers.append("Не найден статус задания")
        elif any(norm(st) != norm("Продано") for st in r["_statuses"]):
            blockers.append("Статус задания не «Продано»")
        if norm(r["Тип операции"]) == norm("Продажа"):
            if not r["Номер чека"]: blockers.append("Нет номера чека")
            if not r["Номер фискального накопителя"]: blockers.append("Нет номера фискального накопителя")
            if not r["Дата операции"]: blockers.append("Нет даты операции")
        r["Причины блокировки"] = "; ".join(blockers)
        r["Готовность к очереди"] = "Требует проверки" if blockers else "Локально готов к рассмотрению"
        # A local ready label is not proof of eligibility or current status in the marking system.
    damaged = [r for r in rows if chr(65533) in r["КИЗ"]]
    history_hits = [r for r in rows if r["История"] == "Ранее встречался"]

    win = tk.Toplevel(root)
    win.title("WB Loader — обработка продаж")
    win.geometry("1420x780")
    win.minsize(1000, 560)
    tk.Label(win, text=f"Источник: {os.path.basename(path)}   |   GS-представление только по подтверждению; отправки в Честный ЗНАК нет",
             anchor="w", padx=12, pady=8).pack(fill="x")

    cards = tk.Frame(win, padx=8, pady=4)
    cards.pack(fill="x")
    metrics = [
        ("Строки КИЗ", len(rows)), ("Продажи", len(sales)), ("Возвраты", len(returns)),
        ("Дубликаты в продажах", sum(code_counts[c] for c in duplicates)),
        ("КИЗ с �", len(damaged)), ("Ранее встречались", len(history_hits))
    ]
    for title, number in metrics:
        card = tk.Frame(cards, relief="groove", bd=1, padx=10, pady=7)
        card.pack(side="left", fill="x", expand=True, padx=3)
        tk.Label(card, text=title, anchor="w").pack(fill="x")
        tk.Label(card, text=str(number), font=("Segoe UI", 15, "bold")).pack(anchor="w")

    filterbar = tk.Frame(win, padx=10, pady=6)
    filterbar.pack(fill="x")
    tk.Label(filterbar, text="Показать:").pack(side="left")
    filter_var = tk.StringVar(value="Все записи")
    filter_box = ttk.Combobox(filterbar, textvariable=filter_var, state="readonly", width=30,
        values=["Все записи", "Зелёные — готовы к выводу", "Красные — ошибка / конфликт", "Оранжевые — проверить", "Конфликт КИЗ — ручная проверка"])
    filter_box.pack(side="left", padx=(6, 14))
    tk.Label(filterbar, text="Поиск:").pack(side="left")
    search_var = tk.StringVar()
    tk.Entry(filterbar, textvariable=search_var, width=34).pack(side="left", padx=6)

    cols = ("№ задания", "Стикер", "Статус задания", "Тип операции", "КИЗ (GTIN + серийный номер)", "История", "Статус ГИС МТ", "Статус операции", "МаркЗнак 137", "Статус МаркЗнака", "Тип операции МаркЗнака", "Дата чека МаркЗнака", "Сверка даты", "Сверка МаркЗнак", "Конфликт КИЗ", "Готовность к очереди", "Причины блокировки", "Проверка")
    body = tk.Frame(win, padx=10, pady=2)
    body.pack(fill="both", expand=True)
    tree = ttk.Treeview(body, columns=cols, show="headings", selectmode="extended")
    tree.tag_configure("ready", background="#DDF4E4", foreground="#14532D")
    tree.tag_configure("blocked", background="#FCE1E1", foreground="#991B1B")
    tree.tag_configure("review", background="#FFF1CC", foreground="#854D0E")
    widths = {"№ задания":115,"Стикер":120,"Статус задания":150,"Тип операции":100,"КИЗ":360,"КИЗ (GTIN + серийный номер)":300,"История":150,"Статус ГИС МТ":150,"Статус операции":170,"МаркЗнак 137":130,"Статус МаркЗнака":145,"Тип операции МаркЗнака":180,"Дата чека МаркЗнака":155,"Сверка даты":240,"Сверка МаркЗнак":330,"Конфликт КИЗ":170,"Готовность к очереди":190,"Причины блокировки":360,"Проверка":300}
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=widths[c], minwidth=85, stretch=True)
    ybar = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
    xbar = ttk.Scrollbar(body, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
    tree.grid(row=0,column=0,sticky="nsew")
    ybar.grid(row=0,column=1,sticky="ns")
    xbar.grid(row=1,column=0,sticky="ew")
    body.rowconfigure(0,weight=1); body.columnconfigure(0,weight=1)
    shown = {}
    count_label = tk.Label(win, text="", anchor="w", padx=12)
    count_label.pack(fill="x")

    def row_color_category(r):
        # Row color shows the verified GIS MT status, not local document readiness.
        # Local readiness remains a separate gate in prepare_green_for_withdrawal().
        if norm(r.get("Тип операции", "")) != norm("Продажа"):
            return "orange"
        if r.get("_markznak_conflict"):
            return "red"
        if markznak_export_loaded and not r.get("_markznak_verified_exact"):
            return "red"
        gis_status = str(r.get("Статус ГИС МТ", "Не проверен")).strip().upper()
        if gis_status in {
            "НЕ ПРОВЕРЕН", "НЕТ ОДНОЗНАЧНОГО ОТВЕТА",
            "НЕТ ОТВЕТА", "НЕТ СТАТУСА В ОТВЕТЕ", ""
        }:
            return "orange"
        if gis_status in {"INTRODUCED", "В ОБОРОТЕ"}:
            return "green"
        return "red"

    def match(r):
        f = filter_var.get()
        if f == "Зелёные — готовы к выводу" and row_color_category(r) != "green": return False
        if f == "Красные — ошибка / конфликт" and row_color_category(r) != "red": return False
        if f == "Оранжевые — проверить" and row_color_category(r) != "orange": return False
        if f == "Конфликт КИЗ — ручная проверка" and not r.get("_markznak_conflict"): return False
        q = search_var.get().strip().casefold()
        return not q or any(q in str(v).casefold() for k,v in r.items() if not k.startswith("_"))

    def refresh(*_):
        tree.delete(*tree.get_children()); shown.clear()
        for i,r in enumerate(rows):
            if match(r):
                iid = str(i); shown[iid] = r
                category = row_color_category(r)
                # Green is strict withdrawal-candidate readiness; red/orange are excluded or need review.
                tag = {"green": "ready", "red": "blocked", "orange": "review"}[category]
                # MarkZnak comparison columns are optional and do not exist until
                # an export is loaded. Use safe lookups so the original archive rows
                # render normally on first open.
                tree.insert("", "end", iid=iid, values=[r.get(c, "") for c in cols], tags=(tag,))
        sales_rows = [r for r in rows if norm(r["Тип операции"]) == norm("Продажа")]
        gis_green = sum(1 for r in sales_rows if str(r.get("Статус ГИС МТ", "")).upper() in {"INTRODUCED", "В ОБОРОТЕ"})
        gis_red = sum(1 for r in sales_rows if str(r.get("Статус ГИС МТ", "")).upper() not in {
            "", "НЕ ПРОВЕРЕН", "НЕТ ОТВЕТА", "НЕТ ОДНОЗНАЧНОГО ОТВЕТА",
            "НЕТ СТАТУСА В ОТВЕТЕ", "INTRODUCED", "В ОБОРОТЕ"
        })
        gis_unknown = sum(1 for r in sales_rows if str(r.get("Статус ГИС МТ", "")).upper() in {
            "", "НЕ ПРОВЕРЕН", "НЕТ ОТВЕТА", "НЕТ ОДНОЗНАЧНОГО ОТВЕТА", "НЕТ СТАТУСА В ОТВЕТЕ"
        })
        queue_ready = sum(1 for r in sales_rows if r["Готовность к очереди"] == "Локально готов к рассмотрению")
        excluded_count = len(rows) - len(sales_rows)
        final_green = sum(1 for r in sales_rows if row_color_category(r) == "green")
        final_red = sum(1 for r in sales_rows if row_color_category(r) == "red")
        final_orange = sum(1 for r in rows if row_color_category(r) == "orange")
        count_label.config(
            text=f"Показано {len(shown)} из {len(rows)} строк   |   "
                 f"ГИС МТ INTRODUCED: {gis_green}; другие статусы: {gis_red}; не проверены: {gis_unknown}   |   "
                 f"Итоговые цвета: зелёные {final_green}, красные {final_red}, оранжевые {final_orange}   |   "
                 f"готовы к очереди: {queue_ready}; возвраты/прочее: {excluded_count}   |   "
                 + (f"МаркЗнак: точное подтверждение {sum(1 for r in sales_rows if r.get('_markznak_verified_exact'))}, "
                    f"исключено/конфликт {sum(1 for r in sales_rows if not r.get('_markznak_verified_exact'))}"
                    if markznak_export_loaded else "МаркЗнак: контрольная выборка ещё не загружена")
        )

    filter_box.bind("<<ComboboxSelected>>", refresh)
    search_var.trace_add("write", refresh)

    # Two-row action bar prevents controls from being clipped at the right edge.
    actions = tk.Frame(win, padx=10, pady=6)
    actions.pack(fill="x")
    actions_row1 = tk.Frame(actions)
    actions_row1.pack(fill="x", pady=(0, 5))
    actions_row2 = tk.Frame(actions)
    actions_row2.pack(fill="x")

    markznak_index = {}
    markznak_export_loaded = False

    def compare_markznak_export():
        nonlocal markznak_export_loaded
        """Strictly compare canonical CIS, then task/sticker/receipt; never guess by prefix."""
        mark_path = filedialog.askopenfilename(
            title="Выберите контрольную выгрузку зелёных КИЗ МаркЗнака",
            filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
        )
        if not mark_path:
            return
        try:
            import openpyxl
            mwb = openpyxl.load_workbook(mark_path, read_only=True, data_only=True)
            mws = mwb[mwb.sheetnames[0]]
            mit = mws.iter_rows(values_only=True)
            header = next(mit, ())
            mh = {norm(v): i for i, v in enumerate(header) if v is not None}

            def mval(row, name):
                ix = mh.get(norm(name))
                return row[ix] if ix is not None and ix < len(row) else ""

            if norm("КИ (код идентификации)") not in mh:
                mwb.close()
                raise ValueError("В экспорте нет столбца «КИ (код идентификации)».")

            def canonical_cis(value):
                # MarkZnak export has the 01+GTIN+21+serial part. In our archive,
                # the same CIS may be followed by GS (sometimes displayed as U+FFFD)
                # and the 91/92 cryptographic tail. Strip only that suffix in a
                # derived comparison key; preserve all source values unchanged.
                raw = fmt(value).strip()
                return re.split(r"[\x1d\ufffd]", raw, maxsplit=1)[0].strip()

            mark_rows = []
            for mr in mit:
                mk = canonical_cis(mval(mr, "КИ (код идентификации)"))
                if not mk:
                    continue
                mark_rows.append({
                    "code": mk,
                    "task": fmt(mval(mr, "№ задания")).strip(),
                    "sticker": fmt(mval(mr, "Стикер")).strip(),
                    "receipt": fmt(mval(mr, "Номер чека")).strip(),
                    "receipt_date_raw": fmt(mval(mr, "Дата чека")).strip(),
                    "receipt_date": _chz_parse_sale_date(mval(mr, "Дата чека")),
                    "status": fmt(mval(mr, "Статус")).strip(),
                    "extended": fmt(mval(mr, "Расширенный статус")).strip(),
                    "operation": fmt(mval(mr, "Тип операции")).strip(),
                })
            mwb.close()
            if not mark_rows:
                raise ValueError("В экспорте не найдено ни одной строки с КИЗ.")
            markznak_export_loaded = True

            # Exact key only. This file is the MarkZnak-approved green allow-list;
            # rows absent from it must not remain green merely because GIS MT says INTRODUCED. Prefix/substring matching is deliberately forbidden.
            mark_by_code = defaultdict(list)
            for mr in mark_rows:
                mark_by_code[mr["code"]].append(mr)

            archive_by_code = defaultdict(list)
            for idx, r in enumerate(rows):
                key = canonical_cis(r.get("КИЗ", ""))
                if key:
                    archive_by_code[key].append((idx, r))

            # Reset comparison columns so a second import cannot leave stale data.
            for r in rows:
                r["_markznak_conflict"] = False
                r["_markznak_in_export"] = False
                r["_markznak_verified_exact"] = False
                r["_markznak_missing"] = False
                r["Конфликт КИЗ"] = ""
                r["МаркЗнак 137"] = "Нет"
                r["Статус МаркЗнака"] = ""
                r["Тип операции МаркЗнака"] = ""
                r["Дата чека МаркЗнака"] = ""
                r["Сверка даты"] = ""
                r["Сверка МаркЗнак"] = "Нет в экспорте"

            counts = Counter()
            mark_total_unique = len(mark_by_code)
            archive_rows_matched = 0
            for code, mark_items in mark_by_code.items():
                candidates = archive_by_code.get(code, [])
                if not candidates:
                    counts["not_found_in_archive"] += 1
                    continue

                archive_rows_matched += len(candidates)
                for idx, candidate_row in candidates:
                    candidate_row["_markznak_in_export"] = True
                if len(mark_items) > 1:
                    counts["duplicate_in_mark_export"] += 1
                    for idx, r in candidates:
                        r["МаркЗнак 137"] = "Найден"
                        r["Сверка МаркЗнак"] = f"Дубликат КИЗ в экспорте МаркЗнака ({len(mark_items)} строк)"
                        r["Статус МаркЗнака"] = mark_items[0]["status"]
                        r["Тип операции МаркЗнака"] = mark_items[0]["operation"]
                    continue

                mr = mark_items[0]
                # Compare only fields present in MarkZnak; blank source fields do
                # not manufacture a mismatch. For a repeated CIS in the WB archive,
                # use metadata only to identify a unique matching row, never to hide
                # the duplicate itself.
                def differences_for(r):
                    diffs = []
                    pairs = (
                        ("№ задания", mr["task"], fmt(r.get("№ задания", "")).strip()),
                        ("стикер", mr["sticker"], fmt(r.get("Стикер", "")).strip()),
                        ("чек", mr["receipt"], fmt(r.get("Номер чека", "")).strip()),
                    )
                    for label, expected, actual in pairs:
                        if expected and expected != actual:
                            diffs.append(label)
                    if not mr.get("receipt"):
                        diffs.append("в МаркЗнаке отсутствует номер чека")
                    if norm(mr.get("status", "")) != norm("В обороте"):
                        diffs.append("статус МаркЗнака не «В обороте»")
                    if norm(mr.get("operation", "")) != norm("Вывод из оборота"):
                        diffs.append("тип операции МаркЗнака не «Вывод из оборота»")

                    # MarkZnak's "Дата чека" is checked against the WB KИЗ sheet
                    # "Дата" field (stored in this workbench as "Дата операции").
                    # This is a verification only; the document date remains sourced
                    # from the WB KИЗ sheet, never from scan timestamps or system date.
                    mark_date_raw = mr.get("receipt_date_raw", "")
                    archive_date_raw = fmt(r.get("Дата операции", "")).strip()
                    mark_date = mr.get("receipt_date")
                    archive_date = _chz_parse_sale_date(archive_date_raw)
                    r["Дата чека МаркЗнака"] = mark_date_raw
                    if mark_date and archive_date:
                        if mark_date == archive_date:
                            r["Сверка даты"] = "Дата совпадает"
                        else:
                            r["Сверка даты"] = (
                                f"РАСХОЖДЕНИЕ: МаркЗнак {mark_date} / WB КИЗ {archive_date}"
                            )
                            diffs.append("дата чека")
                    elif mark_date_raw or archive_date_raw:
                        r["Сверка даты"] = "Не удалось надёжно распознать обе даты"
                        diffs.append("дата чека (не распознана)")
                    else:
                        r["Сверка даты"] = "Нет даты для сравнения"
                    return diffs

                candidate_diffs = [(idx, r, differences_for(r)) for idx, r in candidates]
                exact_candidates = [(idx, r) for idx, r, diffs in candidate_diffs if not diffs]

                if len(candidates) == 1:
                    idx, r, diffs = candidate_diffs[0]
                    r["МаркЗнак 137"] = "Найден"
                    r["Статус МаркЗнака"] = mr["status"]
                    r["Тип операции МаркЗнака"] = mr["operation"]
                    if diffs:
                        r["Сверка МаркЗнак"] = "Расхождение: " + ", ".join(diffs)
                        counts["metadata_mismatch"] += 1
                        # Any task/sticker/receipt/date discrepancy is a manual-review
                        # conflict. Do not let a CIS-only match authorize a sale row
                        # when the fiscal metadata differs from the MarkZnak export.
                        r["_markznak_conflict"] = True
                        if any("дата чека" in item for item in diffs):
                            r["Конфликт КИЗ"] = "КОНФЛИКТ ДАТЫ ЧЕКА — ручная проверка"
                            counts["receipt_date_mismatch"] += 1
                        else:
                            r["Конфликт КИЗ"] = "РАСХОЖДЕНИЕ РЕКВИЗИТОВ — ручная проверка"
                        counts["metadata_conflict_blocked"] += 1
                    else:
                        r["_markznak_verified_exact"] = True
                        r["Сверка МаркЗнак"] = "Совпадает"
                        counts["exact_one_to_one"] += 1
                        counts["verified_exact_rows"] += 1
                else:
                    counts["duplicate_in_archive"] += 1
                    if len(exact_candidates) == 1:
                        # A single exact task+sticker+receipt match disambiguates the
                        # current MarkZnak record. Keep that exact archive row eligible;
                        # mark only the other archive occurrences as conflicts.
                        exact_idx, exact_row = exact_candidates[0]
                        for idx, r, diffs in candidate_diffs:
                            r["МаркЗнак 137"] = "Найден"
                            r["Статус МаркЗнака"] = mr["status"]
                            r["Тип операции МаркЗнака"] = mr["operation"]
                            if idx == exact_idx:
                                r["_markznak_conflict"] = False
                                r["_markznak_verified_exact"] = True
                                counts["verified_exact_rows"] += 1
                                r["Конфликт КИЗ"] = ""
                                r["Сверка МаркЗнак"] = (
                                    f"Точное совпадение задания/стикера/чека; "
                                    f"дополнительные записи КИЗ в архиве: {len(candidates)-1}"
                                )
                            else:
                                r["_markznak_conflict"] = True
                                r["Конфликт КИЗ"] = "ДУБЛИКАТ В АРХИВЕ — ручная проверка"
                                r["Сверка МаркЗнак"] = (
                                    "Дополнительная запись того же КИЗ; "
                                    + ("расхождения: " + ", ".join(diffs) if diffs else "не является единственным точным совпадением")
                                )
                        counts["duplicate_with_one_exact_row"] += 1
                    else:
                        # No unique exact metadata match: every occurrence remains
                        # blocked. Never guess which archive row represents the sale.
                        for idx, r, diffs in candidate_diffs:
                            r["_markznak_conflict"] = True
                            r["Конфликт КИЗ"] = "КОНФЛИКТ — ручная проверка"
                            r["МаркЗнак 137"] = "Найден"
                            r["Статус МаркЗнака"] = mr["status"]
                            r["Тип операции МаркЗнака"] = mr["operation"]
                            r["Сверка МаркЗнак"] = (
                                f"Дубликат КИЗ в архиве ({len(candidates)} строки); "
                                + ("расхождения: " + ", ".join(diffs) if diffs else "несколько одинаковых кандидатов")
                            )
                        counts["duplicate_ambiguous"] += 1

            # Mark archive rows whose canonical CIS is not present in MarkZnak.
            absent_rows = 0
            for code, candidates in archive_by_code.items():
                if code not in mark_by_code:
                    for idx, r in candidates:
                        r["_markznak_missing"] = True
                        r["МаркЗнак 137"] = "Нет"
                        r["Сверка МаркЗнак"] = "КИЗ отсутствует в зелёной контрольной выборке МаркЗнака"
                        absent_rows += 1
            counts["not_in_markznak_export_rows"] = absent_rows

            # Persist the conflict set so the separate document-preparation screen
            # also blocks these CIS after the workbench is closed or the app restarts.
            # The conflict store is keyed by CIS hash, not by archive-row identity.
            # Therefore, do NOT persist a code-level conflict when the comparison
            # found exactly one row matching task+sticker+receipt: that exact row is
            # resolvable, while only the extra archive occurrence is marked in the UI.
            # Persist only genuinely ambiguous conflicts with no unique exact match.
            unresolved_conflict_codes = [
                r.get("КИЗ", "")
                for r in rows
                if r.get("_markznak_conflict")
                and not str(r.get("Сверка МаркЗнак", "")).startswith(
                    "Дополнительная запись того же КИЗ;"
                )
            ]
            persisted_conflicts = _wb_replace_markznak_conflict_codes(
                unresolved_conflict_codes
            )
            # Apply conflict to queue readiness immediately; no separate recheck click required.
            for r in rows:
                reasons_to_add = []
                if r.get("_markznak_conflict"):
                    reasons_to_add.append("КОНФЛИКТ КИЗ по МаркЗнаку — ручная проверка; исключён из очереди")
                elif not r.get("_markznak_verified_exact"):
                    reasons_to_add.append("КИЗ отсутствует в подтверждённой зелёной выборке МаркЗнака или не прошёл точную сверку")
                if reasons_to_add:
                    existing = str(r.get("Причины блокировки", "") or "")
                    for reason in reasons_to_add:
                        if reason not in existing:
                            existing = (existing + "; " if existing else "") + reason
                    r["Причины блокировки"] = existing
                    r["Готовность к очереди"] = "Требует проверки"
                    existing_check = str(r.get("Проверка", "") or "")
                    for reason in reasons_to_add:
                        if reason not in existing_check:
                            existing_check = (existing_check + "; " if existing_check else "") + reason
                    r["Проверка"] = existing_check
            refresh()
            messagebox.showinfo(
                "Сверка с МаркЗнаком завершена",
                f"Строк в экспорте МаркЗнака: {len(mark_rows)}\\n"
                f"Уникальных КИЗ МаркЗнака: {mark_total_unique}\\n"
                f"Точные совпадения 1:1: {counts['exact_one_to_one']}\\n"
                f"Точные строки, допущенные контрольной выборкой: {counts['verified_exact_rows']}\\n"
                f"Строк архива отсутствуют в зелёной выборке МаркЗнака: {counts['not_in_markznak_export_rows']}\\n"
                f"КИЗ дублируются в нашем архиве: {counts['duplicate_in_archive']} "
                f"(из них с одной строкой, совпавшей по реквизитам: {counts['duplicate_with_one_exact_row']})\\n"
                f"Строк помечено как конфликт и исключено из очереди: {sum(1 for r in rows if r.get('_markznak_conflict'))}\\n"
                f"Конфликтных КИЗ сохранено для защиты подготовки документов: {persisted_conflicts}\\n"
                f"Расхождения по заданию / стикеру / чеку: {counts['metadata_mismatch']}\\n"
                f"Дубликаты в самом экспорте МаркЗнака: {counts['duplicate_in_mark_export']}\\n"
                f"Не найдены в нашем архиве: {counts['not_found_in_archive']}\\n"
                f"Строк архива, попавших в сопоставление: {archive_rows_matched}\\n\\n"
                "Сопоставление КИЗ выполнено строго по нормализованной идентификационной части, "
                "без поиска по произвольному префиксу. Повторяющиеся КИЗ не выбираются автоматически.\\n"
                "Исходные Excel не изменены; запросов в ГИС МТ и отправки документов не было.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Сверка с МаркЗнаком", f"Не удалось прочитать или сопоставить файл:\n{exc}", parent=win)

    def export_visible_rows_to_excel():
        """Export the currently visible (filtered/searched) workbench rows to XLSX."""
        from tkinter import filedialog, messagebox
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter

            visible_rows = [shown[iid] for iid in tree.get_children() if iid in shown]
            if not visible_rows:
                messagebox.showinfo(
                    "Экспорт Excel",
                    "Нет строк для экспорта. Измени фильтр или поисковый запрос.",
                    parent=win,
                )
                return

            default_name = os.path.splitext(os.path.basename(path))[0] + "_WB_Loader_export.xlsx"
            destination = filedialog.asksaveasfilename(
                parent=win,
                title="Экспортировать показанные строки в Excel",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Книга Excel", "*.xlsx")],
            )
            if not destination:
                return

            export_wb = openpyxl.Workbook()
            ws = export_wb.active
            ws.title = "Результат проверки"
            ws.append(list(cols))

            header_fill = PatternFill("solid", fgColor="243247")
            header_font = Font(bold=True, color="FFFFFF")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(vertical="center", wrap_text=True)

            fills = {
                "green": PatternFill("solid", fgColor="DDF4E4"),
                "red": PatternFill("solid", fgColor="FCE1E1"),
                "orange": PatternFill("solid", fgColor="FFF1CC"),
            }
            fonts = {
                "green": Font(color="14532D"),
                "red": Font(color="991B1B"),
                "orange": Font(color="854D0E"),
            }
            for row_data in visible_rows:
                category = row_color_category(row_data)
                ws.append([row_data.get(column, "") for column in cols])
                for cell in ws[ws.max_row]:
                    cell.fill = fills[category]
                    cell.font = fonts[category]
                    cell.alignment = Alignment(vertical="top", wrap_text=False)

            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 32
            for column_index, column_name in enumerate(cols, start=1):
                values = [str(column_name)] + [
                    str(row_data.get(column_name, "") or "") for row_data in visible_rows
                ]
                max_len = min(max((len(value) for value in values), default=12), 55)
                ws.column_dimensions[get_column_letter(column_index)].width = max(12, min(max_len + 2, 55))

            export_wb.save(destination)
            messagebox.showinfo(
                "Экспорт завершён",
                f"В Excel сохранено строк: {len(visible_rows)}\\n"
                f"Файл: {destination}\\n\\n"
                "Экспортированы все красные и оранжевые строки из полного набора, независимо от текущего фильтра. "
                "Цвета зелёный/красный/оранжевый сохранены.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта Excel", str(exc), parent=win)

    tk.Button(
        actions_row1,
        text="Экспортировать в Excel",
        command=export_visible_rows_to_excel,
        relief="flat", padx=12, pady=7
    ).pack(side="left", padx=(0, 6))

    tk.Button(
        actions_row1,
        text="Сверить с МаркЗнаком",
        command=compare_markznak_export
    ).pack(side="left", padx=3)

    def recheck_all():
        """Re-run deterministic local checks in memory; no CSV files are written."""
        code_counts_now = Counter(
            r["КИЗ"] for r in rows
            if norm(r["Тип операции"]) == norm("Продажа") and r["КИЗ"]
        )
        duplicate_codes_now = {
            code for code, count in code_counts_now.items() if count > 1
        }
        for r in rows:
            blockers = []
            if norm(r["Тип операции"]) != norm("Продажа"):
                blockers.append("Не продажа")
            if not r["КИЗ"]:
                blockers.append("Нет КИЗ")
            if chr(65533) in r["КИЗ"] and not (
                r.get("_gs_confirmed")
                and r["КИЗ"].count(chr(65533)) == 2
                and r["КИЗ"].count(chr(65533) + "91EE12" + chr(65533) + "92") == 1
            ):
                blockers.append("КИЗ содержит U+FFFD — GS-разделитель не подтверждён")
            if r["КИЗ"] and r["КИЗ"] in duplicate_codes_now:
                blockers.append("Дубликат КИЗ в этой выгрузке")
            if r.get("_markznak_conflict"):
                blockers.append("КОНФЛИКТ КИЗ по МаркЗнаку — ручная проверка; исключён из очереди")
            elif markznak_export_loaded and not r.get("_markznak_verified_exact"):
                blockers.append("КИЗ отсутствует в подтверждённой зелёной выборке МаркЗнака или не прошёл точную сверку")
            if not r["_pair"]:
                blockers.append("Нет точного совпадения задания + стикера")
            if not r["_statuses"]:
                blockers.append("Не найден статус задания")
            elif any(norm(st) != norm("Продано") for st in r["_statuses"]):
                blockers.append("Статус задания не «Продано»")
            if norm(r["Тип операции"]) == norm("Продажа"):
                if not r["Номер чека"]:
                    blockers.append("Нет номера чека")
                if not r["Номер фискального накопителя"]:
                    blockers.append("Нет номера фискального накопителя")
                if not r["Дата операции"]:
                    blockers.append("Нет даты операции")
            r["Причины блокировки"] = "; ".join(blockers)
            if norm(r["Тип операции"]) == norm("Продажа") and str(r.get("Статус ГИС МТ", "Не проверен")).upper() not in {"INTRODUCED", "В ОБОРОТЕ"}:
                blockers.append("Статус ГИС МТ не подтверждён как «В обороте»")
            r["Причины блокировки"] = "; ".join(blockers)
            r["Готовность к очереди"] = (
                "Требует проверки" if blockers else "Локально готов к рассмотрению"
            )
            r["Проверка"] = "; ".join(blockers) if blockers else "Без локальных предупреждений"
        refresh()
        messagebox.showinfo(
            "Проверка завершена",
            "Все строки перепроверены в памяти.\nCSV-файлы не создавались.\n\n"
            f"Зелёные продажи: {sum(1 for r in rows if norm(r['Тип операции']) == norm('Продажа') and r['Готовность к очереди'] == 'Локально готов к рассмотрению')}\n"
            f"Красные продажи: {sum(1 for r in rows if norm(r['Тип операции']) == norm('Продажа') and r['Готовность к очереди'] == 'Требует проверки')}\n"
            f"Возвраты/прочее исключены: {sum(1 for r in rows if norm(r['Тип операции']) != norm('Продажа'))}\n\n"
            "Зелёный цвет означает подтверждённый статус «В обороте» в ГИС МТ; "
            "готовность к очереди отдельно указана в соответствующей колонке.",
            parent=win,
        )

    tk.Button(
        actions_row1, text="Проверить все КИЗ", command=recheck_all,
        bg="#167A3F", fg="white", activebackground="#126333",
        relief="flat", padx=14, pady=7
    ).pack(side="left", padx=(0, 8))
    api_progress_var = tk.StringVar(value="ГИС МТ: статусы ещё не проверялись")
    tk.Label(actions_row1, textvariable=api_progress_var, anchor="w").pack(side="left", padx=10)

    def _extract_statuses(payload):
        """Parse official True API /cises/info response items."""
        found = {}

        def add_record(item):
            if not isinstance(item, dict):
                return
            info = item.get("cisInfo") if isinstance(item.get("cisInfo"), dict) else item
            requested = info.get("requestedCis") or info.get("cis") or item.get("requestedCis")
            if not requested:
                return
            found[str(requested)] = {
                "status": str(info.get("status") or info.get("cisStatus") or ""),
                "status_ex": str(info.get("statusEx") or ""),
                "error_code": item.get("errorCode", info.get("errorCode")),
                "error_message": item.get("errorMessage", info.get("errorMessage")),
                "gtin": info.get("gtin"),
                "product_group": info.get("productGroup"),
                "mark_withdraw": info.get("markWithdraw"),
            }

        if isinstance(payload, list):
            for item in payload:
                add_record(item)
        elif isinstance(payload, dict):
            # Some API deployments wrap the list in a named property.
            for key in ("cisInfo", "result", "results", "items", "data"):
                value = payload.get(key)
                if isinstance(value, list):
                    for item in value:
                        add_record(item)
                    break
            else:
                add_record(payload)
        return found

    def _cis_for_true_api(raw_value):
        """Extract normalized CIS for True API: keep AI 01/21, remove only GS1 crypto tail after GS."""
        raw = str(raw_value or "").strip()
        # Excel exports sometimes replace GS (ASCII 29) with U+FFFD.
        # Treat the replacement marker only as a separator in a derived request value.
        parts = re.split(r"[\x1d\ufffd]", raw)
        if not parts:
            raise ValueError("Пустой КИЗ")
        head = parts[0]
        if not head.startswith("01") or len(head) < 19 or head[16:18] != "21":
            raise ValueError(
                "Не удалось разобрать структуру КИЗ: ожидались AI 01 + GTIN(14) + AI 21 + серийный номер"
            )
        gtin = head[2:16]
        serial = head[18:]
        if not gtin.isdigit() or not serial:
            raise ValueError("В КИЗ отсутствует корректный GTIN или серийный номер")
        # Keep the standard 01 + GTIN + 21 + serial representation.
        # Strip only the separator and the following 91/92 crypto material.
        cis = head
        if not (18 <= len(cis) <= 74):
            raise ValueError(f"Длина CIS после преобразования {len(cis)} вне диапазона True API (18–74)")
        return cis

    api_check_running = False

    def check_gis_statuses():
        nonlocal api_check_running
        if api_check_running:
            messagebox.showinfo(
                "Проверка ГИС МТ",
                "Проверка уже выполняется. Дождись завершения текущего запроса.",
                parent=win,
            )
            return
        sale_rows = [r for r in rows if norm(r["Тип операции"]) == norm("Продажа") and r["КИЗ"]]
        # True API /cises/info expects the normalized CIS with AI 01 and 21 present,
        # but without the GS1 91/92 cryptographic tail. Keep the source value unchanged.
        row_to_api_code = {}
        for r in sale_rows:
            try:
                row_to_api_code[id(r)] = _cis_for_true_api(r.get("КИЗ с GS", r["КИЗ"]))
            except Exception as exc:
                messagebox.showerror(
                    "Некорректная структура КИЗ",
                    f"Задание {r.get('№ задания', '')}: {exc}\n\n"
                    "Исходный код не изменён; запрос не отправлен.",
                    parent=win,
                )
                return
        codes = list(dict.fromkeys(row_to_api_code.values()))
        if not codes:
            messagebox.showwarning("ГИС МТ", "Нет КИЗ продаж для проверки.", parent=win)
            return
        try:
            token = _chz_get_united_token()
            endpoint = _normalize_chz_api_base(chz_endpoint_var.get()).rstrip("/")
            _validate_chz_endpoint(endpoint)
        except Exception as exc:
            messagebox.showerror("ГИС МТ", str(exc), parent=win)
            return

        api_check_running = True
        api_check_button.config(state="normal", text="Проверка выполняется…")
        api_progress_var.set(f"ГИС МТ: ожидание ответа 0/{len(codes)} КИЗ")
        refresh()

        def worker():
            import urllib.request
            found, error = {}, None
            batch_size = 1000
            batches = (len(codes) + batch_size - 1) // batch_size
            for batch_no, offset in enumerate(range(0, len(codes), batch_size), start=1):
                batch = codes[offset:offset+batch_size]
                try:
                    body = json.dumps(batch, ensure_ascii=False).encode("utf-8")
                    req = urllib.request.Request(
                        endpoint + "/cises/info?pg=lp", data=body,
                        headers={"Authorization": "Bearer " + token,
                                 "Accept": "application/json",
                                 "Content-Type": "application/json"},
                        method="POST",
                    )
                    try:
                        with urllib.request.urlopen(req, timeout=35) as response:
                            raw_response = response.read()
                            payload = json.loads(raw_response.decode("utf-8-sig"))
                    except urllib.error.HTTPError as http_exc:
                        try:
                            error_body = http_exc.read().decode("utf-8", errors="replace")
                            error_payload = json.loads(error_body)
                        except Exception:
                            error_body = "<ответ не является JSON>"
                            error_payload = None
                        # True API can return HTTP 404 while providing per-CIS error objects.
                        # If the body contains cisInfo entries, retain them as code-level results.
                        if ((isinstance(error_payload, dict) and error_payload.get("cisInfo"))
                                or isinstance(error_payload, list)):
                            payload = error_payload
                        else:
                            raise RuntimeError(
                                f"HTTP {http_exc.code} {http_exc.reason}\\n"
                                f"URL: {req.full_url}\\n"
                                f"Ответ сервера: {error_body[:2500]}"
                            ) from http_exc
                    found.update(_extract_statuses(payload))
                except Exception as exc:
                    error = f"Пакет {batch_no}/{batches}: {exc}"
                    break
                done = min(offset + len(batch), len(codes))
                win.after(0, lambda d=done: api_progress_var.set(f"ГИС МТ: {d}/{len(codes)} КИЗ проверено"))

            def finish():
                nonlocal api_check_running
                api_check_running = False
                api_check_button.config(state="normal", text="Проверить статусы ГИС МТ")
                if error:
                    api_progress_var.set("ГИС МТ: проверка прервана")
                    messagebox.showerror("Проверка ГИС МТ", error + "\n\nНеполный результат не применён.", parent=win)
                    return
                for r in sale_rows:
                    api_code = row_to_api_code[id(r)]
                    info = found.get(api_code)
                    if info is None:
                        r["Статус ГИС МТ"] = "Нет ответа"
                    elif info.get("error_code") is not None or info.get("error_message"):
                        r["Статус ГИС МТ"] = f"Ошибка {info.get('error_code')}: {info.get('error_message') or 'ошибка КИЗ'}"
                    else:
                        r["Статус ГИС МТ"] = info.get("status") or "Нет статуса в ответе"
                    status = r["Статус ГИС МТ"].upper()
                    local_blockers = [x for x in r["Причины блокировки"].split("; ") if x]
                    local_blockers = [x for x in local_blockers if x != "Статус ГИС МТ не подтверждён как «В обороте»"]
                    if status not in {"INTRODUCED", "В ОБОРОТЕ"}:
                        local_blockers.append("Статус ГИС МТ: " + r["Статус ГИС МТ"])
                    r["Причины блокировки"] = "; ".join(local_blockers)
                    r["Готовность к очереди"] = "Требует проверки" if local_blockers else "Локально готов к рассмотрению"
                introduced = sum(1 for c in codes if c in found and found[c].get("status", "").upper() in {"INTRODUCED", "В ОБОРОТЕ"})
                other = sum(1 for c in codes if c in found and (found[c].get("error_code") is not None or found[c].get("error_message") or found[c].get("status", "").upper() not in {"INTRODUCED", "В ОБОРОТЕ"}))
                unknown = len(codes) - len(found)
                api_progress_var.set(f"ГИС МТ: в обороте {introduced} | другой статус {other} | неизвестно {unknown}")
                refresh()
                examples = []
                for code in codes:
                    info = found.get(code)
                    if info and (info.get("error_code") is not None or info.get("error_message")):
                        examples.append(f"{code[:24]}… → {info.get('error_code')}: {info.get('error_message')}")
                    if len(examples) >= 3:
                        break
                messagebox.showinfo(
                    "Проверка ГИС МТ завершена",
                    f"Уникальных КИЗ: {len(codes)}\nВ обороте: {introduced}\n"
                    f"Другой статус / ошибка КИЗ: {other}\nНет ответа: {unknown}\n\n"
                    + ("Примеры ответа сервера:\n" + "\n".join(examples) + "\n\n" if examples else "")
                    + "Документы не подписывались и не отправлялись.",
                    parent=win,
                )
            try:
                win.after(0, finish)
            except Exception:
                # If Tk has already closed, there is no UI left to restore.
                pass

        threading.Thread(target=worker, daemon=True).start()

    api_check_button = tk.Button(
        actions_row1, text="Проверить статусы ГИС МТ", command=check_gis_statuses,
        bg="#167A3F", fg="white", activebackground="#126333",
        relief="flat", padx=14, pady=7
    )
    api_check_button.pack(side="left", padx=(0, 8))

    def export_red_orange_rows():
        """Export only excluded red/orange rows, preserving original CIS text and diagnostics."""
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter

            excluded = [r for r in rows if row_color_category(r) in {"red", "orange"}]
            if not excluded:
                messagebox.showinfo(
                    "Экспорт исключённых КИЗ",
                    "Красных и оранжевых строк нет.",
                    parent=win,
                )
                return

            default_name = os.path.splitext(os.path.basename(path))[0] + "_ИСКЛЮЧЕННЫЕ_v52.xlsx"
            destination = filedialog.asksaveasfilename(
                parent=win,
                title="Сохранить красные и оранжевые строки",
                defaultextension=".xlsx",
                initialfile=default_name,
                filetypes=[("Книга Excel", "*.xlsx")],
            )
            if not destination:
                return

            export_columns = list(cols) + ["КИЗ исходный"]
            export_wb = openpyxl.Workbook()
            ws = export_wb.active
            ws.title = "Красные и оранжевые"
            ws.append(export_columns)

            fills = {
                "red": PatternFill("solid", fgColor="FCE1E1"),
                "orange": PatternFill("solid", fgColor="FFF1CC"),
            }
            fonts = {
                "red": Font(color="991B1B"),
                "orange": Font(color="854D0E"),
            }
            header_fill = PatternFill("solid", fgColor="243247")
            header_font = Font(bold=True, color="FFFFFF")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(wrap_text=True, vertical="center")

            for item in excluded:
                category = row_color_category(item)
                values = [item.get(c, "") for c in cols] + [item.get("КИЗ", "")]
                ws.append(values)
                for cell in ws[ws.max_row]:
                    cell.fill = fills[category]
                    cell.font = fonts[category]
                    cell.alignment = Alignment(vertical="top")

            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 32
            for col_idx, col_name in enumerate(export_columns, start=1):
                sample = [str(col_name)] + [
                    str(item.get(col_name, item.get("КИЗ", "") if col_name == "КИЗ исходный" else "") or "")
                    for item in excluded
                ]
                width = min(max((len(v) for v in sample), default=12), 55)
                ws.column_dimensions[get_column_letter(col_idx)].width = max(12, width + 2)

            export_wb.save(destination)
            red_count = sum(1 for item in excluded if row_color_category(item) == "red")
            orange_count = len(excluded) - red_count
            messagebox.showinfo(
                "Экспорт исключённых завершён",
                f"Сохранено строк: {len(excluded)}\n"
                f"Красные: {red_count}\nОранжевые: {orange_count}\n\n"
                f"{destination}\n\n"
                "В файл включён исходный КИЗ и причины проверки. "
                "Эти строки не передаются на вывод из оборота.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Экспорт исключённых КИЗ", str(exc), parent=win)

    def prepare_green_for_withdrawal():
        """Pass only locally clean, introduced sales into the existing LK_RECEIPT preview."""
        global _chz_sale_records, _chz_codes

        def is_confirmed_gs_source(item):
            raw = str(item.get("КИЗ", "") or "")
            return bool(
                item.get("_gs_confirmed")
                and raw.count("\ufffd") == 2
                and raw.count("\ufffd91EE12\ufffd92") == 1
            )

        def has_unconfirmed_replacement(item):
            raw = str(item.get("КИЗ", "") or "")
            return "\ufffd" in raw and not is_confirmed_gs_source(item)

        if not markznak_export_loaded:
            messagebox.showwarning(
                "Сначала сверка с МаркЗнаком",
                "Подготовка зелёных КИЗ заблокирована: сначала загрузи контрольную выгрузку зелёных КИЗ из МаркЗнака. "
                "Статус INTRODUCED сам по себе не подтверждает прохождение всех проверок МаркЗнака.",
                parent=win,
            )
            return

        eligible = []
        for item in rows:
            if not item.get("_markznak_verified_exact"):
                continue
            if row_color_category(item) != "green":
                continue
            if norm(item.get("Тип операции")) != norm("Продажа"):
                continue
            if item.get("Готовность к очереди") != "Локально готов к рассмотрению":
                continue
            if item.get("_markznak_conflict"):
                continue
            if not item.get("КИЗ") or has_unconfirmed_replacement(item):
                continue
            eligible.append(item)

        if not eligible:
            # Explain exactly why GIS-green sales are still blocked locally.
            from collections import Counter
            green_sales = [
                item for item in rows
                if row_color_category(item) == "green"
                and norm(item.get("Тип операции", "")) == norm("Продажа")
            ]
            ready_count = sum(
                1 for item in green_sales
                if item.get("Готовность к очереди") == "Локально готов к рассмотрению"
                and not item.get("_markznak_conflict")
                and item.get("КИЗ") and not has_unconfirmed_replacement(item)
            )
            reason_counts = Counter()
            examples = {}
            for item in green_sales:
                if (
                    item.get("Готовность к очереди") == "Локально готов к рассмотрению"
                    and not item.get("_markznak_conflict")
                    and item.get("КИЗ") and not has_unconfirmed_replacement(item)
                ):
                    continue
                reasons = [
                    part.strip()
                    for part in str(item.get("Причины блокировки", "")).split(";")
                    if part.strip()
                ]
                if item.get("_markznak_conflict") and not any("КОНФЛИКТ КИЗ" in x for x in reasons):
                    reasons.append("КОНФЛИКТ КИЗ по МаркЗнаку")
                if not item.get("КИЗ"):
                    reasons.append("Нет КИЗ")
                elif has_unconfirmed_replacement(item):
                    reasons.append("КИЗ содержит неподтверждённый символ U+FFFD")
                if not reasons:
                    reasons.append("Не установлена локальная готовность — нажми «Проверить все КИЗ»")
                for reason in set(reasons):
                    reason_counts[reason] += 1
                    examples.setdefault(reason, [])
                    if len(examples[reason]) < 3:
                        examples[reason].append(
                            f"задание {item.get('№ задания', '—')} / стикер {item.get('Стикер', '—')}"
                        )

            lines = [
                f"Зелёных продаж со статусом INTRODUCED: {len(green_sales)}",
                f"Прошли локальные проверки: {ready_count}",
                f"Заблокированы локальными проверками: {len(green_sales) - ready_count}",
                "",
                "Причины блокировки (количество строк):",
            ]
            for reason, count in reason_counts.most_common(10):
                lines.append(f"• {count} — {reason}")
                if examples.get(reason):
                    lines.append("  Примеры: " + "; ".join(examples[reason]))
            lines.extend([
                "",
                "Документы не создавались и не отправлялись.",
                "Исправлять нужно причины из этого списка; проверки не отключены.",
            ])
            messagebox.showwarning(
                "Нет зелёных КИЗ для подготовки — причины",
                "\\n".join(lines),
                parent=win,
            )
            return

        # Conflict protection is applied per archive row above using the fresh
        # comparison flag (_markznak_conflict). A persisted CIS-only hash is too
        # coarse: if one duplicate archive occurrence was ambiguous, it incorrectly
        # blocks a different row with the same CIS that has an exact task/sticker/receipt
        # match. Do not re-block the already-filtered green rows by that stale hash.
        # Ambiguous rows remain excluded above; only non-conflicting exact rows proceed.
        if not eligible:
            messagebox.showwarning(
                "Нет зелёных КИЗ для подготовки",
                "Все строки исключены текущими локальными проверками или актуальной "
                "сверкой МаркЗнака. Открой фильтр конфликтов и проверь причины. "
                "Сохранённые старые хеши КИЗ не используются как глобальная блокировка.",
                parent=win,
            )
            return

        try:
            gs_confirmed = bool(eligible[0].get("_gs_confirmed"))
            imported = _chz_import_wb_sales_workbook(path, normalize_gs=gs_confirmed)
            if imported is None:
                raise ValueError("Не найден лист «КИЗ» или формат исходной книги WB.")
            eligible_codes = [item["КИЗ"] for item in eligible]
            if len(eligible_codes) != len(set(eligible_codes)):
                raise ValueError("Среди зелёных строк обнаружены повторяющиеся исходные КИЗ.")
            imported_by_code = {}
            duplicates_in_source = set()
            for record in imported:
                source_code = record.get("cis_source", record.get("cis", ""))
                if source_code in imported_by_code:
                    duplicates_in_source.add(source_code)
                imported_by_code[source_code] = record
            missing = [code for code in eligible_codes if code not in imported_by_code]
            repeated = [code for code in eligible_codes if code in duplicates_in_source]
            if missing or repeated:
                raise ValueError(
                    f"Точное сопоставление с исходным Excel не прошло. "
                    f"Не найдены: {len(missing)}; дубли в источнике: {len(repeated)}. "
                    "Ни один документ не подготовлен."
                )
            selected_records = [imported_by_code[code] for code in eligible_codes]
            if len(selected_records) != len(eligible):
                raise ValueError("Количество КИЗ после сопоставления не совпало с числом зелёных строк.")

            if not messagebox.askyesno(
                "Подготовить зелёные КИЗ",
                f"К выводу будут подготовлены только зелёные строки:\n"
                f"КИЗ: {len(selected_records)}\n"
                f"Статус ГИС МТ: INTRODUCED\n"
                f"Локальные ошибки/конфликты: исключены\n"
                f"Текущие конфликты МаркЗнака: {sum(1 for row in rows if row.get('_markznak_conflict'))}\n\n"
                "Это действие только сформирует предварительные документы. "
                "Подписание и отправка будут отдельными действиями. Продолжить?",
                parent=win,
            ):
                return

            # Only after confirmation replace the CHZ workset with the selected green subset.
            _chz_sale_records = selected_records
            _chz_codes = [record["cis"] for record in selected_records]
            try:
                chz_codes_text.delete("1.0", "end")
                chz_codes_text.insert("1.0", "\\n".join(_chz_codes))
                chz_codes_count_var.set(f"Кодов продаж: {len(_chz_codes)}")
            except Exception:
                pass

            preview_chz_withdrawal()
        except Exception as exc:
            messagebox.showerror(
                "Подготовка зелёных КИЗ",
                "Не удалось безопасно сопоставить зелёные строки с исходным Excel. "
                "Документы не подготовлены и не отправлены.\n\n" + str(exc),
                parent=win,
            )

    tk.Button(
        actions_row2,
        text="Экспорт красных и оранжевых",
        command=export_red_orange_rows,
        bg="#9A3412", fg="white", activebackground="#7C2D12",
        relief="flat", padx=12, pady=7
    ).pack(side="left", padx=(0, 8))

    tk.Button(
        actions_row2,
        text="Подготовить зелёные к выводу",
        command=prepare_green_for_withdrawal,
        bg="#167A3F", fg="white", activebackground="#126333",
        relief="flat", padx=12, pady=7
    ).pack(side="left", padx=(0, 8))

    tk.Button(
        actions_row2,
        text="Отправить зелёные в Честный ЗНАК — пока отключено",
        command=lambda: messagebox.showwarning(
            "Реальная отправка пока отключена",
            "Сейчас доступны только проверка, подготовка и локальное подписание. "
            "Реальный запрос на вывод из оборота не выполняется до устранения "
            "проблем с исходными КИЗ и датами.",
            parent=win,
        ),
        state="disabled",
        bg="#555555", fg="#DDDDDD",
        relief="flat", padx=12, pady=7
    ).pack(side="left", padx=(0, 8))

    tk.Button(
        actions_row2, text="Журнал API", command=open_api_operation_journal,
        relief="flat", padx=12, pady=7
    ).pack(side="left")

    def set_selected_status(new_status):
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("Журнал операций", "Выдели одну или несколько строк.", parent=win)
            return
        if new_status == "Подтверждён системой":
            messagebox.showwarning(
                "Подтверждение системы",
                "Этот статус нельзя выставить вручную. Он должен устанавливаться только после реального ответа True API.",
                parent=win
            )
            return
        if new_status == "Подготовлен к отправке":
            blocked = []
            for iid in selected:
                r = shown.get(iid)
                if not r:
                    continue
                if not r["КИЗ"] or chr(65533) in r["КИЗ"] or r["Проверка"] != "Без локальных предупреждений":
                    blocked.append(r["№ задания"])
            if blocked:
                messagebox.showwarning(
                    "Нельзя подготовить выбранные строки",
                    "У части строк есть предупреждения или повреждённый КИЗ. Сначала исправь источник и проверь данные.\n"
                    "Примеры № задания: " + ", ".join(blocked[:10]),
                    parent=win
                )
                return

        from datetime import datetime
        conn = _wb_history_connect()
        now = datetime.now().astimezone().isoformat(timespec="seconds")
        try:
            for iid in selected:
                r = shown.get(iid)
                if not r or not r["_hash"]:
                    continue
                note = "Локальная отметка пользователя; не является статусом ГИС МТ."
                conn.execute(
                    """INSERT INTO operation_status (code_hash, status, updated_at, note)
                       VALUES (?, ?, ?, ?)
                       ON CONFLICT(code_hash) DO UPDATE SET
                       status=excluded.status, updated_at=excluded.updated_at, note=excluded.note""",
                    (r["_hash"], new_status, now, note)
                )
                r["Статус операции"] = new_status
                r["_status_note"] = note
            conn.commit()
        except Exception as exc:
            conn.rollback()
            messagebox.showerror("Журнал операций", str(exc), parent=win)
            return
        finally:
            conn.close()
        refresh()

    refresh()


def open_api_operation_journal():
    """Локальный журнал попыток/ответов API. Не отправляет запросы и не создаёт документы."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import csv
    from datetime import datetime

    conn = _wb_history_connect()
    try:
        records = conn.execute("""
            SELECT id, created_at, task_id, sticker, operation, outcome,
                   api_response, document_id, note
            FROM api_operation_log ORDER BY id DESC
        """).fetchall()
    finally:
        conn.close()

    win = tk.Toplevel(root)
    win.title("WB Loader — журнал API")
    win.geometry("1200x620")
    win.minsize(850, 450)
    tk.Label(
        win,
        text="Журнал локальный. Записи не доказывают вывод из оборота; автоматическая отправка пока не подключена.",
        anchor="w", padx=10, pady=8, fg="#9A6700"
    ).pack(fill="x")

    cols = ("id", "created", "task", "sticker", "operation", "outcome", "response", "doc", "note")
    tree = ttk.Treeview(win, columns=cols, show="headings")
    heads = {
        "id":"ID", "created":"Дата/время", "task":"№ задания", "sticker":"Стикер",
        "operation":"Операция", "outcome":"Результат", "response":"Ответ API / описание",
        "doc":"ID документа", "note":"Примечание"
    }
    widths = {"id":55, "created":155, "task":105, "sticker":110, "operation":150, "outcome":150, "response":280, "doc":160, "note":200}
    for c in cols:
        tree.heading(c, text=heads[c])
        tree.column(c, width=widths[c], minwidth=70, stretch=True)
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=10, pady=6)
    tree.pack(in_=frame, side="left", fill="both", expand=True)
    ybar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    ybar.pack(side="right", fill="y")
    tree.configure(yscrollcommand=ybar.set)

    def refresh():
        tree.delete(*tree.get_children())
        c = _wb_history_connect()
        try:
            recs = c.execute("""SELECT id, created_at, task_id, sticker, operation, outcome,
                                api_response, document_id, note FROM api_operation_log ORDER BY id DESC""").fetchall()
        finally:
            c.close()
        for rec in recs:
            tree.insert("", "end", values=rec)

    def add_entry():
        dlg = tk.Toplevel(win)
        dlg.title("Добавить запись журнала")
        dlg.geometry("620x470")
        dlg.transient(win)
        fields = [
            ("№ задания", "task"), ("Стикер", "sticker"), ("Операция", "operation"),
            ("Результат", "outcome"), ("Ответ API / описание", "response"),
            ("ID документа", "doc"), ("Примечание", "note")
        ]
        vars_ = {}
        for label, key in fields:
            row = tk.Frame(dlg, padx=10, pady=4)
            row.pack(fill="x")
            tk.Label(row, text=label, width=24, anchor="w").pack(side="left")
            if key == "operation":
                var = tk.StringVar(value="Вывод из оборота")
                widget = ttk.Combobox(row, textvariable=var, values=["Вывод из оборота", "Проверка статуса", "Другая операция"], state="readonly")
            elif key == "outcome":
                var = tk.StringVar(value="Не отправлено")
                widget = ttk.Combobox(row, textvariable=var, values=["Не отправлено", "Подготовлено", "Отправлено", "Ошибка", "Подтверждено API", "Отклонено API"], state="readonly")
            elif key in ("response", "note"):
                var = tk.StringVar()
                widget = tk.Entry(row, textvariable=var, width=48)
            else:
                var = tk.StringVar()
                widget = tk.Entry(row, textvariable=var, width=48)
            widget.pack(side="left", fill="x", expand=True)
            vars_[key] = var

        def save():
            outcome = vars_["outcome"].get()
            # API confirmations must be grounded in a real response, not an unsupported manual label.
            if outcome in ("Отправлено", "Подтверждено API", "Отклонено API") and not vars_["response"].get().strip():
                messagebox.showwarning("Журнал API", "Для этого результата укажи реальный ответ API или описание ошибки.", parent=dlg)
                return
            now = datetime.now().astimezone().isoformat(timespec="seconds")
            c = _wb_history_connect()
            try:
                c.execute("""INSERT INTO api_operation_log
                    (created_at, task_id, sticker, operation, outcome, api_response, document_id, note)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (now, vars_["task"].get().strip(), vars_["sticker"].get().strip(),
                     vars_["operation"].get(), outcome, vars_["response"].get().strip(),
                     vars_["doc"].get().strip(), vars_["note"].get().strip()))
                c.commit()
            finally:
                c.close()
            dlg.destroy()
            refresh()

        tk.Button(dlg, text="Сохранить запись", command=save).pack(pady=12)

    def export_log():
        dest = filedialog.asksaveasfilename(parent=win, title="Экспорт журнала API",
            initialfile="wb_api_operation_log.csv", defaultextension=".csv",
            filetypes=[("CSV UTF-8", "*.csv")])
        if not dest:
            return
        c = _wb_history_connect()
        try:
            recs = c.execute("""SELECT id, created_at, task_id, sticker, operation, outcome,
                                api_response, document_id, note FROM api_operation_log ORDER BY id DESC""").fetchall()
        finally:
            c.close()
        with open(dest, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["ID", "Дата/время", "№ задания", "Стикер", "Операция", "Результат", "Ответ API / описание", "ID документа", "Примечание"])
            w.writerows(recs)
        messagebox.showinfo("Журнал API", f"Экспортировано записей: {len(recs)}\n{dest}", parent=win)

    buttons = tk.Frame(win, padx=10, pady=8)
    buttons.pack(fill="x")
    tk.Button(buttons, text="Добавить запись", command=add_entry).pack(side="left", padx=4)
    tk.Button(buttons, text="Обновить", command=refresh).pack(side="left", padx=4)
    tk.Button(buttons, text="Экспорт CSV", command=export_log).pack(side="left", padx=4)



def open_sales_history():
    """Показывает историю появления кодов в локальных выгрузках, не статус вывода."""
    import tkinter as tk
    from tkinter import ttk, messagebox
    try:
        conn = _wb_history_connect()
        records = conn.execute("""
            SELECT code_preview, task_id, sticker, first_seen, last_seen,
                   source_file, occurrences
            FROM seen_kiz ORDER BY last_seen DESC
        """).fetchall()
        conn.close()
    except Exception as exc:
        messagebox.showerror("История WB Loader", str(exc))
        return

    win = tk.Toplevel(root)
    win.title("WB Loader — история встречавшихся КИЗ")
    win.geometry("1120x600")
    win.minsize(800, 400)
    tk.Label(
        win,
        text="Это локальная история импортов. Она НЕ подтверждает, что код выведен из оборота в ГИС МТ.",
        anchor="w", justify="left", padx=10, pady=8, fg="#9A6700"
    ).pack(fill="x")

    cols = ("code", "task", "sticker", "first", "last", "source", "count")
    tree = ttk.Treeview(win, columns=cols, show="headings")
    headings = {
        "code": "КИЗ (начало)", "task": "№ задания", "sticker": "Стикер",
        "first": "Первое появление", "last": "Последнее появление",
        "source": "Последний Excel", "count": "Встречался раз",
    }
    widths = {"code": 220, "task": 110, "sticker": 120, "first": 150, "last": 150, "source": 240, "count": 100}
    for c in cols:
        tree.heading(c, text=headings[c])
        tree.column(c, width=widths[c], minwidth=80, stretch=True)
    ybar = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
    xbar = ttk.Scrollbar(win, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))
    tree.pack(in_=frame, side="top", fill="both", expand=True)
    ybar.pack(in_=frame, side="right", fill="y")
    xbar.pack(in_=frame, side="bottom", fill="x")
    for rec in records:
        tree.insert("", "end", values=rec)
    tk.Label(win, text=f"Уникальных точных значений КИЗ в истории: {len(records)}", anchor="w", padx=10).pack(fill="x", pady=(0, 8))



# ===== API / ЧЕСТНЫЙ ЗНАК =====
# Безопасная локальная подготовка. Реальная отправка документов включается только
# после сверки точной схемы True API для товарной группы в личном кабинете участника.
API_SETTINGS_FILE = os.path.join(BASE_DIR, "chz_api_settings.json")
CHZ_CREDENTIAL_SERVICE = "WB_Loader_TrueAPI"
CHZ_CREDENTIAL_USER = "true_api_x_api_key"

# Используем только известные домены True API. Не отправляем секреты на произвольные адреса.
CHZ_ALLOWED_API_HOSTS = {
    "markirovka.crpt.ru",
    "markirovka.sandbox.crptech.ru",
}

def _load_chz_api_settings():
    try:
        with open(API_SETTINGS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return {}

_chz_settings = _load_chz_api_settings()
# Поддерживаем только одежду/лёгкую промышленность, как попросил пользователь.
chz_group_var = tk.StringVar(value="Одежда и товары лёгкой промышленности")
CHZ_TRUE_API_V3_BASE = "https://markirovka.crpt.ru/api/v3/true-api"

def _normalize_chz_api_base(value):
    """Ensure the UI and requests use the True API v3 base path, not the cabinet root."""
    from urllib.parse import urlparse
    value = (value or "").strip().rstrip("/")
    if not value:
        return CHZ_TRUE_API_V3_BASE
    parsed = urlparse(value)
    if parsed.scheme == "https" and parsed.hostname in CHZ_ALLOWED_API_HOSTS:
        if parsed.path in ("", "/"):
            return value + "/api/v3/true-api"
    return value

chz_endpoint_var = tk.StringVar(
    value=_normalize_chz_api_base(
        _chz_settings.get("endpoint", CHZ_TRUE_API_V3_BASE)
    )
)
chz_cert_var = tk.StringVar(value=_chz_settings.get("certificate_path", ""))
chz_cert_thumbprint_var = tk.StringVar(value=_chz_settings.get("certificate_thumbprint", ""))
chz_inn_var = tk.StringVar(value=_chz_settings.get("inn", ""))
CHZ_DEFAULT_FIAS_ID = "5c025e52-1f5c-41ce-8221-41269a82c8ba"
# Если в старом файле настроек ФИАС отсутствует или сохранён пустым,
# используем подтверждённый пользователем идентификатор активного МОД.
chz_fias_id_var = tk.StringVar(
    value=str(_chz_settings.get("fias_id") or CHZ_DEFAULT_FIAS_ID).strip()
)

def _chz_get_fias_id():
    """Return the configured active МОД FIAS ID, falling back to the confirmed default."""
    value = str(chz_fias_id_var.get() or "").strip()
    if not value:
        value = CHZ_DEFAULT_FIAS_ID
        chz_fias_id_var.set(value)
    return value

chz_token_var = tk.StringVar(value="")
chz_codes_count_var = tk.StringVar(value="Кодов: 0")
chz_reason_var = tk.StringVar(value="Дистанционная продажа физическому лицу")
chz_api_status_var = tk.StringVar(value="Токен не проверен")
_chz_codes = []
_chz_sale_records = []  # rows imported from the WB workbook: CIS, sale date, price
_chz_remote_status_results = {}

def _chz_keyring():
    """Возвращает keyring для системного хранилища Windows; без небезопасного fallback."""
    try:
        import keyring
        return keyring
    except Exception as exc:
        raise RuntimeError(
            "Не удалось загрузить keyring. Установите пакет командой: "
            f"{sys.executable} -m pip install keyring"
        ) from exc

def save_chz_api_settings(show_message=True):
    # Normalize and visibly persist the complete API v3 base URL.
    normalized_endpoint = _normalize_chz_api_base(chz_endpoint_var.get())
    chz_endpoint_var.set(normalized_endpoint)
    # Never save an empty FIAS value: the active МОД ID was confirmed by the user.
    fias_id = _chz_get_fias_id()
    data = {
        "product_group": "Одежда и товары лёгкой промышленности",
        "endpoint": normalized_endpoint,
        "certificate_path": chz_cert_var.get().strip(),
"certificate_thumbprint": chz_cert_thumbprint_var.get().strip(),
"inn": chz_inn_var.get().strip(),
        "fias_id": fias_id,
    }
    try:
        with open(API_SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        if show_message:
            messagebox.showinfo(
                "API",
                "Настройки сохранены. API-токен и пароль УКЭП в JSON не записываются."
            )
        return True
    except Exception as e:
        messagebox.showerror("API", f"Не удалось сохранить настройки: {e}")
        return False

def save_chz_token():
    token = chz_token_var.get().strip()
    if not token:
        messagebox.showwarning("API-токен", "Введите X-API-KEY, полученный в личном кабинете Честного ЗНАКа.")
        return
    try:
        endpoint = chz_endpoint_var.get().strip()
        _validate_chz_endpoint(endpoint)
        _chz_keyring().set_password(CHZ_CREDENTIAL_SERVICE, CHZ_CREDENTIAL_USER, token)
        chz_token_var.set("")
        chz_api_status_var.set("Токен сохранён в системном хранилище Windows")
        log("Честный ЗНАК: API-токен сохранён в системном хранилище Windows (значение скрыто)")
        messagebox.showinfo(
            "API-токен",
            "Токен сохранён в системном хранилище учётных данных. "
            "В файлы настроек он не записан."
        )
    except Exception as exc:
        messagebox.showerror(
            "Не удалось сохранить токен",
            f"{exc}\n\nТокен не сохранён в открытом виде."
        )

def delete_chz_token():
    try:
        kr = _chz_keyring()
        try:
            kr.delete_password(CHZ_CREDENTIAL_SERVICE, CHZ_CREDENTIAL_USER)
        except Exception:
            pass
        chz_token_var.set("")
        chz_api_status_var.set("Токен удалён или ранее не был сохранён")
        messagebox.showinfo("API-токен", "Сохранённый токен удалён из системного хранилища, если он там был.")
    except Exception as exc:
        messagebox.showerror("API-токен", str(exc))

def choose_chz_certificate():
    path = filedialog.askopenfilename(
        title="Выберите открытый сертификат УКЭП (закрытый ключ не выбирайте)",
        filetypes=[("Открытые сертификаты", "*.cer *.crt *.pem"), ("Все файлы", "*.*")],
    )
    if path:
        chz_cert_var.set(path)
        save_chz_api_settings(show_message=False)


# --- True API unified authentication using CryptoPro CAdESCOM / Rutoken ---
# The private key remains inside the token. This module only asks CryptoPro to sign.
_chz_selected_certificates = []

def _chz_com_initialize():
    if os.name != "nt":
        raise RuntimeError("Подписание через CryptoPro доступно только в Windows.")
    try:
        import pythoncom
        pythoncom.CoInitialize()
    except Exception as exc:
        raise RuntimeError(
            "Не удалось инициализировать COM. Установите pywin32:\n"
            f"{sys.executable} -m pip install pywin32"
        ) from exc

def _chz_get_certificates():
    """Return public certificate metadata from the current user's Personal store."""
    _chz_com_initialize()
    try:
        import win32com.client
        store = win32com.client.Dispatch("CAdESCOM.Store")
        # CAPICOM_CURRENT_USER_STORE=2; CAPICOM_MY_STORE='My';
        # CAPICOM_STORE_OPEN_READ_ONLY=0
        store.Open(2, "My", 0)
        certs = store.Certificates
        result = []
        for i in range(1, certs.Count + 1):
            cert = certs.Item(i)
            try:
                thumb = str(cert.Thumbprint).replace(" ", "").upper()
                subject = str(cert.SubjectName)
                issuer = str(cert.IssuerName)
                valid_from = str(cert.ValidFromDate)
                valid_to = str(cert.ValidToDate)
                result.append({
                    "thumbprint": thumb,
                    "subject": subject,
                    "issuer": issuer,
                    "valid_from": valid_from,
                    "valid_to": valid_to,
                })
            except Exception:
                continue
        store.Close()
        return result
    except Exception as exc:
        raise RuntimeError(
            "Не удалось прочитать хранилище сертификатов Windows через CAdESCOM. "
            "Проверьте установку CryptoPro CSP и CAdESCOM."
        ) from exc

def choose_chz_certificate_from_store():
    try:
        certs = _chz_get_certificates()
        if not certs:
            messagebox.showwarning(
                "Сертификаты УКЭП",
                "В хранилище Windows «Личное» не найдено сертификатов.\n"
                "Проверьте, что Рутокен подключён и сертификат установлен."
            )
            return
        win = tk.Toplevel(root)
        win.title("Выбор сертификата УКЭП")
        win.geometry("850x360")
        win.transient(root)
        win.grab_set()
        tk.Label(
            win,
            text="Выберите сертификат ИП. Закрытый ключ останется на Рутокене.",
            anchor="w", padx=10, pady=8
        ).pack(fill="x")
        lb = tk.Listbox(win, height=12, font=("Segoe UI", 9))
        lb.pack(fill="both", expand=True, padx=10, pady=6)
        for item in certs:
            lb.insert(
                "end",
                f'{item["subject"]} | до {item["valid_to"]} | SHA1 {item["thumbprint"]}'
            )
        preferred = chz_cert_thumbprint_var.get().strip().upper()
        for i, item in enumerate(certs):
            if item["thumbprint"] == preferred:
                lb.selection_set(i)
                lb.see(i)
                break

        def accept():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("Сертификат", "Выберите сертификат из списка.", parent=win)
                return
            item = certs[sel[0]]
            chz_cert_thumbprint_var.set(item["thumbprint"])
            chz_cert_var.set(item["subject"])
            save_chz_api_settings(show_message=False)
            chz_api_status_var.set("Выбран сертификат: " + item["subject"])
            win.destroy()

        buttons = tk.Frame(win)
        buttons.pack(fill="x", padx=10, pady=8)
        tk.Button(buttons, text="Выбрать", command=accept).pack(side="right", padx=4)
        tk.Button(buttons, text="Отмена", command=win.destroy).pack(side="right", padx=4)
        lb.bind("<Double-Button-1>", lambda _e: accept())
    except Exception as exc:
        messagebox.showerror("Сертификаты УКЭП", str(exc))

def _chz_sign_attached_cades(data_to_sign, thumbprint):
    """Create attached CAdES-BES signature in Base64 via CryptoPro; no key export."""
    _chz_com_initialize()
    try:
        import win32com.client
        store = win32com.client.Dispatch("CAdESCOM.Store")
        store.Open(2, "My", 0)
        certs = store.Certificates
        wanted = (thumbprint or "").replace(" ", "").upper()
        cert = None
        for i in range(1, certs.Count + 1):
            candidate = certs.Item(i)
            if str(candidate.Thumbprint).replace(" ", "").upper() == wanted:
                cert = candidate
                break
        if cert is None:
            raise RuntimeError(
                "Выбранный сертификат не найден в хранилище Windows. "
                "Подключите Рутокен и повторно выберите сертификат."
            )

        signer = win32com.client.Dispatch("CAdESCOM.CPSigner")
        signer.Certificate = cert
        signer.CheckCertificate = True

        # The official True API v749.0 appendix requires the challenge text
        # to be UTF-8 -> Base64 before signing. For /auth/simpleSignIn the
        # signature must be attached (bDetached=False).
        import base64
        import datetime
        # The True API appendix says the challenge text is passed to the
        # signer as UTF-8 bytes encoded in Base64; trim only surrounding
        # whitespace, as in the official 1C example (never alter inner data).
        challenge_text = str(data_to_sign).strip()
        challenge_b64 = base64.b64encode(challenge_text.encode("utf-8")).decode("ascii")

        # CAdESCOM expects a COM date/time value (VT_DATE) for signingTime,
        # not a formatted text string. The official appendix uses ТекущаяДата().
        signing_time = win32com.client.Dispatch("CAdESCOM.CPAttribute")
        signing_time.Name = 0  # CAPICOM_AUTHENTICATED_ATTRIBUTE_SIGNING_TIME
        signing_time.Value = datetime.datetime.now()
        signer.AuthenticatedAttributes2.Add(signing_time)

        signed_data = win32com.client.Dispatch("CAdESCOM.CadesSignedData")
        signed_data.ContentEncoding = 1  # CADESCOM_BASE64_TO_BINARY
        signed_data.Content = challenge_b64
        # CADESCOM_CADES_TYPE = 1; detached=False -> attached signature;
        # EncodingType=0 as in the official True API appendix example.
        signature_b64 = signed_data.SignCades(signer, 1, False, 0)
        store.Close()
        if not signature_b64:
            raise RuntimeError("CryptoPro вернул пустую подпись.")
        return str(signature_b64)
    except Exception as exc:
        raise RuntimeError(
            "Не удалось подписать строку через CryptoPro/Рутокен.\n"
            "Убедитесь, что установлен CAdESCOM, сертификат доступен, "
            "а PIN Рутокена введён при запросе.\n"
            f"Подробности: {exc}"
        ) from exc

def _chz_http_json(method, url, payload=None, timeout=120):
    import urllib.request
    import urllib.error
    body = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    headers = {"Accept": "application/json"}
    if body is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read()
            status = getattr(response, "status", "неизвестен")
            content_type = response.headers.get("Content-Type", "не указан")
            if not raw:
                raise RuntimeError(
                    f"True API вернул пустой ответ (HTTP {status}, Content-Type: {content_type}). "
                    "Проверьте базовый URL и путь метода."
                )
            text_body = raw.decode("utf-8-sig", errors="replace")
            try:
                parsed = json.loads(text_body)
            except json.JSONDecodeError as parse_exc:
                preview = text_body[:1200].replace("\\r", " ").replace("\\n", " ")
                raise RuntimeError(
                    f"Ответ True API не является JSON (HTTP {status}, "
                    f"Content-Type: {content_type}). Начало ответа: {preview!r}. "
                    "Возможные причины: неверный адрес API/путь метода, HTML-страница "
                    "вместо API-ответа или промежуточный шлюз."
                ) from parse_exc
            if not isinstance(parsed, (dict, list)):
                raise RuntimeError(
                    f"True API вернул JSON неожиданного типа: {type(parsed).__name__}."
                )
            return parsed
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:1800]
        content_type = exc.headers.get("Content-Type", "не указан") if exc.headers else "не указан"
        if exc.code == 403 and "Проверка подписи не пройдена" in detail:
            raise RuntimeError(
                "True API отклонил УКЭП (HTTP 403: «Проверка подписи не пройдена»). "
                "Проверьте, что выбран действующий сертификат именно ИП/уполномоченного "
                "лица участника ГИС МТ, что сертификат не отозван и зарегистрирован в "
                "личном кабинете. Если это верно, потребуется проверить цепочку сертификатов "
                "и алгоритм подписи CryptoPro. Ответ сервера: " + detail
            ) from exc
        raise RuntimeError(
            f"True API вернул HTTP {exc.code} (Content-Type: {content_type}): {detail}"
        ) from exc
    except urllib.error.URLError as exc:
        reason = str(getattr(exc, "reason", exc))
        if "timed out" in reason.lower() or "timeout" in reason.lower():
            raise RuntimeError(
                f"Истекло ожидание ответа True API после {timeout} секунд. "
                f"Метод: {method}; адрес: {url}. Это сетевая задержка/недоступность API, "
                "а не доказательство ошибки сертификата или подписи. "
                "Проверьте соединение и повторите позже."
            ) from exc
        raise RuntimeError(f"Сетевая ошибка при обращении к True API: {reason}") from exc
    except TimeoutError as exc:
        raise RuntimeError(
            f"Истекло ожидание ответа True API после {timeout} секунд. "
            f"Метод: {method}; адрес: {url}. Проверьте соединение и повторите позже."
        ) from exc
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError(f"Не удалось обратиться к True API: {exc}") from exc

def _chz_authenticate_with_ukep():
    # Always normalize even if the user has an older settings JSON.
    endpoint = _normalize_chz_api_base(chz_endpoint_var.get())
    chz_endpoint_var.set(endpoint)
    save_chz_api_settings(show_message=False)
    _validate_chz_endpoint(endpoint)
    thumb = chz_cert_thumbprint_var.get().strip()
    if not thumb:
        raise RuntimeError("Сначала выберите сертификат ИП из хранилища Windows.")
    inn = chz_inn_var.get().strip()
    if inn and (not inn.isdigit() or len(inn) not in (10, 12)):
        raise RuntimeError("ИНН должен содержать 10 или 12 цифр.")

    # Step 1: get UUID and exact challenge string from True API.
    challenge = _chz_http_json("GET", endpoint + "/auth/key", timeout=120)
    auth_uuid = str(challenge.get("uuid", "")).strip()
    challenge_data = str(challenge.get("data", ""))
    if not auth_uuid or len(auth_uuid) != 36 or not challenge_data:
        raise RuntimeError("Ответ /auth/key не содержит корректные uuid и data.")

    # Step 2: attached CAdES-BES signature, Base64-encoded by CryptoPro.
    signature_b64 = _chz_sign_attached_cades(challenge_data, thumb)
    request_body = {
        "uuid": auth_uuid,
        "data": signature_b64,
        "unitedToken": True,
    }
    if inn:
        request_body["inn"] = inn

    # Step 3: exchange signed challenge for a unified UUID token.
    answer = _chz_http_json("POST", endpoint + "/auth/simpleSignIn", request_body, timeout=120)
    token = str(answer.get("token") or answer.get("uuidToken") or "").strip()
    if not token:
        raise RuntimeError(
            "Ответ авторизации не содержит token/uuidToken: "
            + json.dumps(answer, ensure_ascii=False)[:1800]
        )
    return token, answer

def test_chz_cryptopro_signing():
    thumb = chz_cert_thumbprint_var.get().strip()
    if not thumb:
        messagebox.showwarning("Проверка подписи", "Сначала выберите сертификат из хранилища.")
        return
    def worker():
        try:
            test_data = "WB Loader CryptoPro test " + time.strftime("%Y-%m-%d %H:%M:%S")
            signature = _chz_sign_attached_cades(test_data, thumb)
            if not signature:
                raise RuntimeError("Подпись не сформирована.")
            api_frame.after(0, lambda: (
                chz_api_status_var.set("Локальная тестовая подпись CryptoPro сформирована успешно"),
                messagebox.showinfo(
                    "Проверка подписи",
                    "CryptoPro сформировал тестовую присоединённую CAdES-BES подпись.\n"
                    "Тестовая строка никуда не отправлялась."
                )
            ))
        except Exception as exc:
            api_frame.after(0, lambda e=str(exc): messagebox.showerror("Проверка подписи", e))
    chz_api_status_var.set("Проверка подписи через CryptoPro…")
    threading.Thread(target=worker, daemon=True).start()

def authenticate_chz_true_api():
    if not chz_cert_thumbprint_var.get().strip():
        messagebox.showwarning("Авторизация True API", "Сначала выберите сертификат ИП из хранилища.")
        return
    if not messagebox.askyesno(
        "Авторизация True API",
        "WB Loader получит одноразовую строку /auth/key, подпишет её УКЭП через Рутокен "
        "и отправит подпись в /auth/simpleSignIn.\n\n"
        "Документы вывода из оборота отправляться не будут. Продолжить?"
    ):
        return

    def worker():
        try:
            token, response = _chz_authenticate_with_ukep()
            _chz_keyring().set_password(CHZ_CREDENTIAL_SERVICE, "true_api_united_token", token)
            expiry = str(response.get("expireDate", "")).strip()
            api_frame.after(0, lambda: (
                chz_api_status_var.set("Авторизация True API успешна" + (f"; действует до {expiry}" if expiry else "")),
                messagebox.showinfo(
                    "True API",
                    "Авторизация прошла успешно. Токен сохранён в защищённом хранилище Windows.\n"
                    "КИЗ и документы вывода из оборота не отправлялись."
                    + (f"\nСрок действия: {expiry}" if expiry else "")
                )
            ))
            log("Честный ЗНАК: авторизация True API через УКЭП выполнена; токен сохранён защищённо.")
        except Exception as exc:
            api_frame.after(0, lambda e=str(exc): (
                chz_api_status_var.set("Ошибка авторизации True API"),
                messagebox.showerror("Авторизация True API", e)
            ))
            log("Честный ЗНАК: ошибка авторизации True API: " + str(exc)[:500])

    # Start the background request. Without this call the button only defines
    # worker() and returns, so the user sees no activity.
    chz_api_status_var.set("Подготовка авторизации True API…")
    try:
        api_frame.update_idletasks()
        threading.Thread(target=worker, name="CHZ-TrueAPI-Auth", daemon=True).start()
    except Exception as exc:
        chz_api_status_var.set("Не удалось запустить авторизацию")
        messagebox.showerror("Авторизация True API", f"Не удалось запустить фоновую задачу:\n{exc}")

def _chz_parse_sale_date(value):
    """Return yyyy-MM-dd from a source sale timestamp; never infer a missing date."""
    from datetime import datetime, date
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text_value = str(value).strip()
    for fmt in (
        "%H:%M:%S %d.%m.%Y",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y",
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
    ):
        try:
            return datetime.strptime(text_value, fmt).date().isoformat()
        except ValueError:
            pass
    return None

def _chz_price_to_kopecks(value):
    from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
    if value is None or str(value).strip() == "":
        return None
    try:
        amount = Decimal(str(value).replace(" ", "").replace(",", "."))
        if not amount.is_finite() or amount < 0:
            return None
        kopecks = (amount * Decimal("100")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        result = int(kopecks)
        return result if result <= 99999999999999999 else None
    except (InvalidOperation, ValueError, TypeError):
        return None

def _chz_normalize_confirmed_gs_markers(value, confirmed=False):
    """Convert only the known WB export representation of GS, after explicit user confirmation."""
    raw = str(value or "").strip()
    if not confirmed:
        return raw
    # The supplied WB workbook uses exactly two replacement glyphs around AI 91EE12 and AI 92.
    # Do not normalize arbitrary U+FFFD occurrences.
    if raw.count("\ufffd") != 2 or raw.count("\ufffd91EE12\ufffd92") != 1:
        return raw
    return raw.replace("\ufffd91EE12\ufffd92", chr(29) + "91EE12" + chr(29) + "92", 1)

def _chz_import_wb_sales_workbook(path, normalize_gs=False):
    """Read the WB export sheet КИЗ and retain only rows with operation Продажа."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if "КИЗ" not in wb.sheetnames:
            return None
        ws = wb["КИЗ"]
        iterator = ws.iter_rows(values_only=True)
        headers = next(iterator, None)
        if not headers:
            raise ValueError("Лист «КИЗ» пустой.")
        index = {str(v).strip(): i for i, v in enumerate(headers) if v is not None}
        required = {"КИЗ", "Стоимость", "Дата", "Тип операции"}
        missing = sorted(required - set(index))
        if missing:
            raise ValueError("На листе «КИЗ» отсутствуют колонки: " + ", ".join(missing))

        records = []
        for row_number, row in enumerate(iterator, start=2):
            operation = str(row[index["Тип операции"]] or "").strip()
            if operation != "Продажа":
                continue
            raw_cis = row[index["КИЗ"]]
            cis_source = "" if raw_cis is None else str(raw_cis).strip()
            cis = _chz_normalize_confirmed_gs_markers(cis_source, confirmed=normalize_gs)
            raw_price = row[index["Стоимость"]]
            raw_date = row[index["Дата"]]
            records.append({
                "source_row": row_number,
                "cis": cis,
                "cis_source": cis_source,
                "action_date": _chz_parse_sale_date(raw_date),
                "source_date": "" if raw_date is None else str(raw_date).strip(),
                "action_date_source": "WB Excel / лист «КИЗ» / колонка «Дата»",
                "product_cost": _chz_price_to_kopecks(raw_price),
                "source_price": "" if raw_price is None else str(raw_price).strip(),
                "operation": operation,
            })
        return records
    finally:
        wb.close()

def import_chz_codes():
    global _chz_codes, _chz_sale_records
    path = filedialog.askopenfilename(
        title="Импорт продаж и КИЗ из Wildberries",
        filetypes=[("Excel WB", "*.xlsx"), ("Текст/CSV", "*.txt *.csv"), ("Все файлы", "*.*")],
    )
    if not path:
        return
    try:
        if path.lower().endswith(".xlsx"):
            sales_records = _chz_import_wb_sales_workbook(path)
            if sales_records is not None:
                _chz_sale_records = sales_records
                _chz_codes = [r["cis"] for r in sales_records if r["cis"]]
                chz_codes_text.delete("1.0", "end")
                chz_codes_text.insert("1.0", "\n".join(_chz_codes))
                chz_codes_count_var.set(f"Кодов продаж: {len(_chz_codes)}")
                missing_dates = sum(1 for r in sales_records if not r["action_date"])
                missing_prices = sum(1 for r in sales_records if r["product_cost"] is None)
                replacement = sum(1 for r in sales_records if "\ufffd" in r["cis"])
                duplicates = len(_chz_codes) - len(set(_chz_codes))
                log(
                    f"Честный ЗНАК: из WB Excel импортировано продаж: {len(sales_records)}; "
                    f"дубликатов: {duplicates}; без даты: {missing_dates}; без цены: {missing_prices}; "
                    f"КИЗ с символом замены: {replacement}"
                )
                messagebox.showinfo(
                    "Импорт продаж WB",
                    f"Строк «Продажа»: {len(sales_records)}\n"
                    f"КИЗ: {len(_chz_codes)}\n"
                    f"Повторы: {duplicates}\n"
                    f"Без даты продажи: {missing_dates}\n"
                    f"Без стоимости: {missing_prices}\n"
                    f"КИЗ с символом � (U+FFFD): {replacement}\n\n"
                    "Коды сохранены без замены символов. Если есть U+FFFD, документ будет "
                    "заблокирован для отправки до восстановления исходного КИЗ."
                )
                return

            # For unrelated workbooks, retain the older generic import fallback.
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            values = []
            for row in ws.iter_rows(values_only=True):
                for cell in row:
                    if cell is not None and str(cell).strip():
                        values.append(str(cell).strip())
            wb.close()
        else:
            values = []
            with open(path, "r", encoding="utf-8-sig") as f:
                for line in f:
                    values.extend(x.strip().strip('"') for x in re.split(r"[;,\t]", line) if x.strip())

        seen = set()
        cleaned = []
        for value in values:
            if value.lower() in {"код", "код маркировки", "киз", "marking_code", "code"}:
                continue
            if value not in seen:
                seen.add(value)
                cleaned.append(value)
        _chz_sale_records = []
        _chz_codes = cleaned
        chz_codes_text.delete("1.0", "end")
        chz_codes_text.insert("1.0", "\n".join(_chz_codes))
        chz_codes_count_var.set(f"Кодов: {len(_chz_codes)}")
        log(f"Честный ЗНАК: импортировано кодов — {len(_chz_codes)} (без данных продаж)")
        messagebox.showinfo(
            "Импорт кодов",
            f"Импортировано кодов: {len(_chz_codes)}.\n"
            "Внимание: файл не содержит подтверждённых данных продажи WB. "
            "Для документа DISTANCE также нужны дата продажи и стоимость каждого КИЗ. "
            "Подготовка к отправке будет заблокирована, пока эти данные не будут загружены."
        )
    except Exception as e:
        messagebox.showerror("Импорт кодов", f"Не удалось прочитать файл: {e}")

def _read_chz_codes_from_ui():
    raw = chz_codes_text.get("1.0", "end").strip()
    seen = set()
    result = []
    for line in re.split(r"[\r\n;,\t]+", raw):
        code = line.strip().strip('"')
        if code and code not in seen:
            seen.add(code)
            result.append(code)
    return result

def update_chz_code_count(_event=None):
    chz_codes_count_var.set(f"Кодов: {len(_read_chz_codes_from_ui())}")

def _validate_chz_endpoint(endpoint):
    from urllib.parse import urlparse
    parsed = urlparse(endpoint)
    if parsed.scheme != "https" or parsed.hostname not in CHZ_ALLOWED_API_HOSTS:
        raise ValueError(
            "Разрешены только HTTPS-адреса официального промышленного или песочного "
            "контура True API Честного ЗНАКа."
        )
    if parsed.username or parsed.password:
        raise ValueError("Не указывайте логин/пароль в URL.")
    return parsed

def validate_chz_settings():
    save_chz_api_settings(show_message=False)
    problems = []
    cert = chz_cert_var.get().strip()
    if cert and not os.path.isfile(cert):
        problems.append("Файл открытого сертификата не найден.")
    endpoint = chz_endpoint_var.get().strip()
    try:
        _validate_chz_endpoint(endpoint)
    except Exception as exc:
        problems.append(str(exc))
    try:
        import keyring  # noqa: F401
    except Exception:
        problems.append("Пакет keyring не установлен; сохранение токена в Windows Credential Manager недоступно.")
    if problems:
        messagebox.showwarning("Проверка настроек", "\n".join(problems))
        return
    messagebox.showinfo(
        "Проверка настроек",
        "Локальная проверка пройдена: адрес HTTPS входит в список разрешённых, "
        "системное хранилище доступно.\n\n"
        "Это НЕ проверка токена и НЕ соединение с True API. Для реальной отправки "
        "перед отправкой требуется сформировать и подписать документ LK_RECEIPT "
        "по схеме True API v749.0; текущая версия выполняет только локальную подготовку."
    )

def validate_chz_code_list(show_dialog=True):
    """Preliminary offline checks only; cannot certify code validity in GIS MT."""
    raw = chz_codes_text.get("1.0", "end-1c")
    lines = [line.strip() for line in re.split(r"[\r\n;\t]+", raw) if line.strip()]
    seen = set()
    duplicates = []
    suspicious = []
    for item in lines:
        if item in seen:
            duplicates.append(item)
        seen.add(item)
        # Cautious warnings only: actual code formats/lengths can vary by product and encoding.
        if len(item) < 10:
            suspicious.append(f"Короткая строка ({len(item)} символов): {item[:32]}")
        if any(ord(ch) < 32 for ch in item):
            suspicious.append(f"Управляющие символы в строке: {item[:32]}")
        if item != item.strip():
            suspicious.append("Пробелы по краям строки")
    unique = list(dict.fromkeys(lines))
    report = [
        "ПРЕДВАРИТЕЛЬНАЯ ЛОКАЛЬНАЯ ПРОВЕРКА",
        f"Непустых строк: {len(lines)}",
        f"Уникальных кодов: {len(unique)}",
        f"Повторных строк: {len(duplicates)}",
        f"Подозрительных строк: {len(suspicious)}",
        "",
        "Важно: проверка не подтверждает подлинность/статус кода в ГИС МТ.",
        "Окончательная проверка возможна только через официальный True API.",
    ]
    if duplicates:
        report += ["", "ПОВТОРЫ (первые 20):"] + [f"• {x[:80]}" for x in list(dict.fromkeys(duplicates))[:20]]
    if suspicious:
        report += ["", "ПОДОЗРИТЕЛЬНЫЕ СТРОКИ (первые 20):"] + [f"• {x}" for x in suspicious[:20]]
    if show_dialog:
        messagebox.showinfo("Проверка кодов (офлайн)", "\n".join(report))
    return {"raw_lines": len(lines), "unique_codes": len(unique), "duplicates": len(duplicates), "warnings": suspicious, "report": report}

def _chz_display_cis(value):
    """Compact display only: show GTIN + serial before GS-separated crypto AIs 91/92.

    Never use this shortened value for matching, hashing, signing, or API payloads.
    The original complete CIS remains stored in the row's 'КИЗ'/'КИЗ с GS' fields.
    """
    raw = str(value or "").strip()
    return re.split(r"[\x1d\ufffd]", raw, maxsplit=1)[0].strip()


def _chz_canonical_cis(value):
    """Return GTIN + serial identity, removing only the GS1 separator and trailing AIs.

    WB/MarkZnak files may represent GS (ASCII 29) as the real control character,
    U+FFFD replacement marker, or a visible escaped sequence. Keep the complete
    identity before that separator; never split on ordinary letters/digits.
    """
    raw = str(value or "").strip()
    # Normalize textual escape spellings sometimes produced by CSV/Excel exports.
    raw = raw.replace(r"\u001d", chr(29)).replace(r"\x1d", chr(29))
    return re.split(r"[\x1d\ufffd]", raw, maxsplit=1)[0].strip()

def _wb_replace_markznak_conflict_codes(codes):
    """Persist current MarkZnak duplicate-CIS conflicts locally; no raw full codes stored."""
    import hashlib
    from datetime import datetime
    canonical = {_chz_canonical_cis(x) for x in codes if _chz_canonical_cis(x)}
    conn = _wb_history_connect()
    try:
        conn.execute("DELETE FROM markznak_cis_conflicts")
        stamp = datetime.now().astimezone().isoformat(timespec="seconds")
        for cis in canonical:
            digest = hashlib.sha256(cis.encode("utf-8")).hexdigest()
            conn.execute(
                "INSERT OR REPLACE INTO markznak_cis_conflicts(cis_hash, cis_preview, updated_at) VALUES (?, ?, ?)",
                (digest, cis[:24] + "…", stamp),
            )
        conn.commit()
    finally:
        conn.close()
    return len(canonical)

def _wb_get_markznak_conflict_hashes():
    conn = _wb_history_connect()
    try:
        return {row[0] for row in conn.execute("SELECT cis_hash FROM markznak_cis_conflicts")}
    finally:
        conn.close()

def _chz_build_withdrawal_preview(operation_label="Вывод из оборота", reason_label="Дистанционная продажа"):
    """Build LK_RECEIPT payloads from WB sale rows. Offline only; never sends."""
    import uuid
    import hashlib
    from collections import Counter, defaultdict

    inn = chz_inn_var.get().strip()
    fias_id = _chz_get_fias_id()
    blockers = []
    warnings = []

    # Only this operation/reason pair has a verified payload mapping in this build.
    # Other visible choices are selectable for workflow parity, but fail closed until
    # their exact True API action codes and document schemas are implemented.
    if operation_label != "Вывод из оборота":
        blockers.append(
            f"Операция «{operation_label}» пока не поддерживается подготовкой LK_RECEIPT. "
            "Выбери «Вывод из оборота»."
        )
    if reason_label != "Дистанционная продажа":
        blockers.append(
            f"Причина «{reason_label}» пока не сопоставлена с проверенным кодом True API. "
            "В этой версии безопасно поддерживается только «Дистанционная продажа»."
        )

    if not inn.isdigit() or len(inn) not in (10, 12):
        blockers.append("Укажите корректный ИНН участника (10 цифр для юрлица или 12 для ИП).")
    if fias_id:
        try:
            uuid.UUID(fias_id)
        except Exception:
            blockers.append("ФИАС должен быть UUID. Исправьте идентификатор МОД или очистите поле.")
    if not _chz_sale_records:
        blockers.append(
            "Нет строк продаж из листа «КИЗ» WB Excel. Импортируйте исходный XLSX с колонками "
            "«КИЗ», «Стоимость», «Дата», «Тип операции»."
        )

    codes = [r.get("cis", "") for r in _chz_sale_records if r.get("cis")]
    # Conflicts saved by the WB/MarkZnak comparison remain blocked across restarts.
    conflict_hashes = _wb_get_markznak_conflict_hashes()
    conflicted_rows = [
        r for r in _chz_sale_records
        if r.get("cis") and hashlib.sha256(
            _chz_canonical_cis(r.get("cis")).encode("utf-8")
        ).hexdigest() in conflict_hashes
    ]
    if conflicted_rows:
        examples = ", ".join(
            (_chz_canonical_cis(r.get("cis"))[:24] + "…")
            for r in conflicted_rows[:3]
        )
        blockers.append(
            f"{len(conflicted_rows)} строк содержат КИЗ с конфликтом по сверке МаркЗнака. "
            "Они заблокированы для подготовки документов до ручного разрешения. "
            f"Примеры: {examples}"
        )
    counts = Counter(codes)
    duplicate_codes = [code for code, count in counts.items() if count > 1]
    if duplicate_codes:
        blockers.append(f"Найдены повторяющиеся КИЗ: {len(duplicate_codes)}. Устраните повторы в исходных данных.")

    replacement_rows = [r for r in _chz_sale_records if "\ufffd" in (r.get("cis") or "")]
    if replacement_rows:
        blockers.append(
            f"{len(replacement_rows)} КИЗ содержат символ замены U+FFFD (�). "
            "Это не GS-разделитель. Программа сохраняет символ как есть; отправлять такие коды нельзя."
        )

    control_rows = [
        r for r in _chz_sale_records
        if any(ord(ch) < 32 and ch != chr(29) for ch in (r.get("cis") or ""))
    ]
    if control_rows:
        blockers.append(
            f"{len(control_rows)} КИЗ содержат неожиданные управляющие символы (кроме GS, ASCII 29)."
        )

    missing_code = [r for r in _chz_sale_records if not r.get("cis")]
    if missing_code:
        blockers.append(f"В {len(missing_code)} строках «Продажа» отсутствует КИЗ.")

    missing_date = [r for r in _chz_sale_records if not r.get("action_date")]
    if missing_date:
        blockers.append(
            f"В {len(missing_date)} строках отсутствует или не распознана дата продажи. "
            "Дата не подставляется автоматически, чтобы не исказить сведения."
        )

    missing_cost = [r for r in _chz_sale_records if r.get("product_cost") is None]
    if missing_cost:
        blockers.append(f"В {len(missing_cost)} строках отсутствует или некорректна стоимость.")

    # API v749.0: action_date is document-level; product_cost is per product and in kopecks.
    grouped = defaultdict(list)
    for record in _chz_sale_records:
        if record.get("cis") and record.get("action_date") and record.get("product_cost") is not None:
            product = {
                "cis": record["cis"],
                "product_cost": record["product_cost"],
            }
            grouped[record["action_date"]].append(product)

    documents = []
    for action_date, products in sorted(grouped.items()):
        document = {
            "inn": inn,
            "action": "DISTANCE" if (
                operation_label == "Вывод из оборота"
                and reason_label == "Дистанционная продажа"
            ) else "UNSUPPORTED_SELECTION_NOT_FOR_SUBMISSION",
            "action_date": action_date,
        }
        # FIAS is optional for LP in the v749.0 MОD requirement table; include it only
        # when the user has an active MОD identifier configured. КПП is omitted for IP.
        if fias_id:
            document["fias_id"] = fias_id
        document["products"] = products
        documents.append({
            "type": "LK_RECEIPT",
            "document_format": "MANUAL",
            "product_document": document,
        })

    if not documents:
        blockers.append("Не удалось сформировать ни одного документа: проверьте даты и цены.")

    # Never allow a preview with blockers to be mistaken for a sendable API request.
    return {
        "preview_only": True,
        "send_enabled": False,
        "system": "ГИС МТ / Честный ЗНАК",
        "product_group": "Лёгкая промышленность (pg=lp)",
        "api_document_type": "LK_RECEIPT",
        "document_format": "MANUAL",
        "operation_label": operation_label,
        "reason": "DISTANCE" if (
            operation_label == "Вывод из оборота"
            and reason_label == "Дистанционная продажа"
        ) else None,
        "reason_label": reason_label,
        "inn": inn,
        "fias_id": fias_id,
        "kpp": None,  # КПП в документации указан только для юридических лиц.
        "source_sales_rows": len(_chz_sale_records),
        "unique_code_count": len(set(codes)),
        "duplicate_code_count": len(duplicate_codes),
        "markznak_conflict_row_count": len(conflicted_rows),
        "documents": documents,
        "blockers": blockers,
        "warnings": warnings,
        "notes": [
            "Локальная подготовка по схеме True API v749.0; запрос не отправлен.",
            "Для DISTANCE product_cost обязателен для каждого товара и указывается в копейках.",
            "Дата action_date берётся из исходного WB Excel: лист «КИЗ», колонка «Дата» (фискальная дата операции).",
            "Дата сканирования товара/ШК ТТН, дата создания задания и системная дата не используются как дата продажи.",
            "Если выполнена сверка с МаркЗнаком, его «Дата чека» служит независимым контролем даты WB; расхождение блокирует подготовку.",
            "Для одного документа action_date общий; поэтому строки сгруппированы по дате продажи из листа «КИЗ».",
            "Подписание доступно отдельной локальной командой; /lk/documents/create в этой версии отключён.",
            "КИЗ, отмеченные конфликтными при сверке МаркЗнака, блокируются и здесь, в том числе после перезапуска.",
            "Статус КИЗ в ГИС МТ этой офлайн-проверкой не подтверждается.",
        ],
    }

def _chz_get_united_token():
    """Read unified True API token from Windows Credential Manager."""
    try:
        token = _chz_keyring().get_password(CHZ_CREDENTIAL_SERVICE, "true_api_united_token")
    except Exception as exc:
        raise RuntimeError(f"Не удалось прочитать защищённый токен True API: {exc}") from exc
    if not token:
        raise RuntimeError("Нет сохранённого токена True API. Сначала выполните авторизацию через УКЭП.")
    return token

def _chz_sign_detached_document(document_bytes, thumbprint):
    """Create detached CAdES-BES signature for exact UTF-8 JSON bytes."""
    _chz_com_initialize()
    store = None
    try:
        import base64
        import win32com.client
        store = win32com.client.Dispatch("CAdESCOM.Store")
        store.Open(2, "My", 0)
        certs = store.Certificates
        wanted = (thumbprint or "").replace(" ", "").upper()
        cert = None
        for i in range(1, certs.Count + 1):
            candidate = certs.Item(i)
            if str(candidate.Thumbprint).replace(" ", "").upper() == wanted:
                cert = candidate
                break
        if cert is None:
            raise RuntimeError("Выбранный сертификат не найден в хранилище Windows. Подключите Рутокен.")
        signer = win32com.client.Dispatch("CAdESCOM.CPSigner")
        signer.Certificate = cert
        signer.CheckCertificate = True

        signed_data = win32com.client.Dispatch("CAdESCOM.CadesSignedData")
        signed_data.ContentEncoding = 1  # CADESCOM_BASE64_TO_BINARY
        signed_data.Content = base64.b64encode(document_bytes).decode("ascii")
        # CAdES-BES; detached=True; binary encoding.
        signature = signed_data.SignCades(signer, 1, True, 0)
        if not signature:
            raise RuntimeError("CryptoPro вернул пустую откреплённую подпись.")

        # Verify the detached signature against the exact same UTF-8 JSON bytes.
        verifier = win32com.client.Dispatch("CAdESCOM.CadesSignedData")
        verifier.ContentEncoding = 1
        verifier.Content = base64.b64encode(document_bytes).decode("ascii")
        verifier.VerifyCades(str(signature), 1, True)
        return str(signature)
    except Exception as exc:
        raise RuntimeError(
            "Не удалось создать откреплённую УКЭП документа через CryptoPro/Рутокен. "
            "Проверьте сертификат, подключение Рутокена и PIN. Подробности: " + str(exc)
        ) from exc
    finally:
        if store is not None:
            try:
                store.Close()
            except Exception:
                pass
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass

def _chz_create_lk_receipt(document, token, thumbprint):
    """Live document creation is intentionally disabled in v50."""
    raise RuntimeError(
        "Реальная отправка /lk/documents/create отключена в v50. "
        "Разрешены только локальная подготовка и подписание."
    )


def _chz_sign_and_save_prepared_documents(preview, parent):
    """Sign each prepared LK_RECEIPT locally with Rutoken/CryptoPro; never sends to API."""
    import base64
    import hashlib
    from pathlib import Path
    from tkinter import filedialog, messagebox

    if preview.get("blockers"):
        messagebox.showwarning(
            "Подписание заблокировано",
            "Сначала исправь все ошибки исходных данных и конфликты КИЗ.",
            parent=parent,
        )
        return
    documents = preview.get("documents") or []
    if not documents:
        messagebox.showwarning("Нет документов", "Нет документов для подписания.", parent=parent)
        return

    thumb = chz_cert_thumbprint_var.get().strip()
    if not thumb:
        messagebox.showerror(
            "Нет сертификата УКЭП",
            "Выбери сертификат Рутокена в настройках Честного ЗНАКа.",
            parent=parent,
        )
        return

    if not messagebox.askyesno(
        "Подписание документов",
        "Будут созданы УКЭП для подготовленных документов через CryptoPro/Рутокен "
        "и сохранены локально.\\n\\n"
        "СЕТЕВОЙ ОТПРАВКИ НЕ БУДЕТ.\\n"
        "Файлы будут содержать КИЗ и электронные подписи. Сохраняй их только "
        "в защищённую папку на своём компьютере.\\n\\n"
        f"Документов: {len(documents)}\\nКИЗ: {preview.get('unique_code_count', 0)}\\n\\n"
        "Продолжить подписание?",
        parent=parent,
        icon="warning",
    ):
        return

    output_dir = filedialog.askdirectory(
        parent=parent,
        title="Выбери защищённую папку для подписанных документов",
        mustexist=True,
    )
    if not output_dir:
        return

    signed_items = []
    try:
        # Complete every signature before writing any output files.
        for index, item in enumerate(documents, start=1):
            product_document = item.get("product_document") or {}
            raw_document = json.dumps(
                product_document, ensure_ascii=False, separators=(",", ":")
            ).encode("utf-8")
            signature_b64 = _chz_sign_detached_document(raw_document, thumb)
            envelope = {
                "document_format": "MANUAL",
                "product_document": base64.b64encode(raw_document).decode("ascii"),
                "type": "LK_RECEIPT",
                "signature": signature_b64,
            }
            action_date = str(product_document.get("action_date", "date_unknown"))
            safe_date = re.sub(r"[^0-9A-Za-z_-]", "-", action_date)[:32] or "date_unknown"
            filename = f"LK_RECEIPT_{index:03d}_{safe_date}.signed.json"
            signed_items.append({
                "filename": filename,
                "envelope": envelope,
                "document_sha256": hashlib.sha256(raw_document).hexdigest(),
                "cis_count": len(product_document.get("products", [])),
                "action_date": action_date,
            })

        out_dir = Path(output_dir)
        batch_stamp = time.strftime("%Y%m%d_%H%M%S")
        manifest = {
            "status": "SIGNED_LOCALLY_NOT_SENT",
            "created_at_local": time.strftime("%Y-%m-%d %H:%M:%S"),
            "document_type": "LK_RECEIPT",
            "document_format": "MANUAL",
            "product_group": "lp",
            "reason": "DISTANCE",
            "inn": preview.get("inn"),
            "documents": [],
            "network_submission": False,
            "note": "Документы подписаны локально CryptoPro/Рутокеном. Запросы к /lk/documents/create не выполнялись.",
        }

        written_paths = []
        try:
            for item in signed_items:
                final_name = batch_stamp + "_" + item["filename"]
                destination = out_dir / final_name
                temp_path = destination.with_suffix(destination.suffix + ".tmp")
                with open(temp_path, "w", encoding="utf-8") as f:
                    json.dump(item["envelope"], f, ensure_ascii=False, indent=2)
                os.replace(temp_path, destination)
                written_paths.append(destination)
                manifest["documents"].append({
                    "filename": final_name,
                    "sha256_product_document": item["document_sha256"],
                    "signature_created_and_verified": True,
                    "cis_count": item["cis_count"],
                    "action_date": item["action_date"],
                })
            manifest_path = out_dir / ("manifest_signed_not_sent_" + batch_stamp + ".json")
            temp_manifest = manifest_path.with_suffix(".json.tmp")
            with open(temp_manifest, "w", encoding="utf-8") as f:
                json.dump(manifest, f, ensure_ascii=False, indent=2)
            os.replace(temp_manifest, manifest_path)
        except Exception:
            for partial in written_paths:
                try:
                    partial.unlink()
                except Exception:
                    pass
            raise

    except Exception as exc:
        messagebox.showerror(
            "Подписание не завершено",
            "Не все документы удалось подписать и сохранить. "
            "Отправка в ГИС МТ не выполнялась.\\n\\n" + str(exc),
            parent=parent,
        )
        return

    messagebox.showinfo(
        "Документы подписаны и сохранены",
        f"Подписано документов: {len(signed_items)}\\n"
        f"КИЗ: {preview.get('unique_code_count', 0)}\\n"
        f"Папка: {output_dir}\\n\\n"
        "Подписи созданы и проверены CryptoPro/Рутокеном. "
        "Сетевых запросов и отправки в Честный ЗНАК не было.",
        parent=parent,
    )

def _chz_submit_prepared_documents(preview, parent):
    """Send exactly one already-signed LK_RECEIPT file after explicit confirmation."""
    import base64
    import hashlib
    import urllib.request
    import urllib.error
    from pathlib import Path
    from datetime import date
    from tkinter import filedialog, messagebox

    path = filedialog.askopenfilename(
        parent=parent,
        title="Выбери ОДИН подписанный документ LK_RECEIPT",
        filetypes=[("Подписанные JSON", "*.signed.json"), ("JSON", "*.json")],
    )
    if not path:
        return

    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            envelope = json.load(f)
        if not isinstance(envelope, dict):
            raise ValueError("Файл должен содержать JSON-объект.")
        if envelope.get("document_format") != "MANUAL":
            raise ValueError("Ожидался document_format=MANUAL.")
        if envelope.get("type") != "LK_RECEIPT":
            raise ValueError("Ожидался тип документа LK_RECEIPT.")
        product_b64 = envelope.get("product_document")
        signature = envelope.get("signature")
        if not isinstance(product_b64, str) or not product_b64:
            raise ValueError("В подписанном файле отсутствует product_document.")
        if not isinstance(signature, str) or not signature.strip():
            raise ValueError("В подписанном файле отсутствует откреплённая подпись.")
        try:
            raw_document = base64.b64decode(product_b64, validate=True)
        except Exception as exc:
            raise ValueError("product_document содержит некорректный Base64.") from exc
        document = json.loads(raw_document.decode("utf-8"))
        if not isinstance(document, dict):
            raise ValueError("Внутренний product_document должен быть JSON-объектом.")
        if document.get("action") != "DISTANCE":
            raise ValueError(
                "Документ имеет действие не DISTANCE. Отправка заблокирована, "
                "чтобы не отправить неподтверждённую причину вывода."
            )
        if str(document.get("inn", "")).strip() != str(chz_inn_var.get()).strip():
            raise ValueError(
                "ИНН в подписанном документе не совпадает с ИНН в настройках WB Loader."
            )
        expected_fias_id = _chz_get_fias_id()
        signed_fias_id = str(document.get("fias_id", "") or "").strip()
        if not signed_fias_id:
            raise ValueError(
                "В подписанном документе отсутствует ФИАС активного МОД. "
                "Вернись к подготовке, сформируй документы заново и подпиши их повторно."
            )
        if signed_fias_id != expected_fias_id:
            raise ValueError(
                "ФИАС в подписанном документе не совпадает с активным МОД в настройках. "
                "Сформируй и подпиши документ заново."
            )
        try:
            import uuid
            uuid.UUID(signed_fias_id)
        except Exception as exc:
            raise ValueError("В подписанном документе указан некорректный ФИАС UUID.") from exc
        products = document.get("products")
        if not isinstance(products, list) or not products:
            raise ValueError("В документе нет массива products.")
        cises = [str(x.get("cis", "")).strip() for x in products if isinstance(x, dict)]
        if len(cises) != len(products) or any(not x for x in cises):
            raise ValueError("Есть товар без корректного поля cis.")
        if len(cises) != len(set(cises)):
            raise ValueError("Внутри документа обнаружены повторяющиеся КИЗ.")
        if any(not isinstance(x.get("product_cost"), int) or x["product_cost"] < 0 for x in products):
            raise ValueError("У каждого товара должна быть целая стоимость в копейках.")
        action_date = str(document.get("action_date", "")).strip()
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", action_date):
            raise ValueError("Некорректная дата документа.")
        date.fromisoformat(action_date)
        inn = str(document.get("inn", "")).strip()
        if not re.fullmatch(r"\d{10}|\d{12}", inn):
            raise ValueError("В документе некорректный ИНН.")
        token = _chz_get_united_token()
        endpoint = _normalize_chz_api_base(chz_endpoint_var.get()).rstrip("/")
        _validate_chz_endpoint(endpoint)
    except Exception as exc:
        messagebox.showerror(
            "Подписанный документ не прошёл проверку",
            f"Ничего не отправлено.\n\n{exc}",
            parent=parent,
        )
        return

    digest = hashlib.sha256(raw_document).hexdigest()
    confirm = messagebox.askyesno(
        "Подтверждение отправки ОДНОГО документа",
        "Сейчас будет выполнен реальный POST в ГИС МТ.\n\n"
        f"Файл: {Path(path).name}\n"
        f"Дата продажи: {action_date}\n"
        f"КИЗ: {len(cises)}\n"
        f"ИНН: {inn}\n"
        f"Действие: DISTANCE (дистанционная продажа)\n"
        f"SHA-256: {digest}\n\n"
        "Отправится только этот один подписанный документ. "
        "Автоматических повторов не будет. Если соединение оборвётся после отправки, "
        "результат может остаться неизвестным — нельзя отправлять его повторно "
        "до проверки документов в личном кабинете.\n\n"
        "Подтверждаешь реальную отправку?",
        parent=parent,
        icon="warning",
    )
    if not confirm:
        return

    status_win = tk.Toplevel(parent)
    status_win.title("Отправка одного документа в Честный ЗНАК")
    status_win.geometry("520x170")
    status_win.transient(parent)
    status_win.grab_set()
    status_var = tk.StringVar(value="Отправляю один подписанный документ…")
    tk.Label(status_win, textvariable=status_var, bg=PANEL, fg=WHITE,
             wraplength=470, justify="left").pack(padx=18, pady=20)
    bar = ttk.Progressbar(status_win, mode="indeterminate")
    bar.pack(fill="x", padx=18, pady=(0, 18))
    bar.start(12)

    def worker():
        result = {
            "created_at_local": time.strftime("%Y-%m-%d %H:%M:%S"),
            "file": Path(path).name,
            "sha256_product_document": digest,
            "action_date": action_date,
            "inn": inn,
            "cis_count": len(cises),
            "document_type": "LK_RECEIPT",
            "document_format": "MANUAL",
            "action": "DISTANCE",
            "submission_attempted": True,
        }
        try:
            body = json.dumps(envelope, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            req = urllib.request.Request(
                endpoint + "/lk/documents/create?pg=lp",
                data=body,
                headers={
                    "Authorization": "Bearer " + token,
                    "Accept": "application/json",
                    "Content-Type": "application/json",
                },
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=60) as response:
                    response_body = response.read().decode("utf-8-sig", errors="replace")
                    result["http_status"] = response.status
            except urllib.error.HTTPError as exc:
                response_body = exc.read().decode("utf-8", errors="replace")
                result["http_status"] = exc.code
                result["server_response"] = response_body[:5000]
                result["status"] = "REJECTED_HTTP"
                raise RuntimeError(f"HTTP {exc.code}: {response_body[:2000]}") from exc
            result["server_response"] = response_body[:5000]
            if result["http_status"] not in (200, 201):
                result["status"] = "UNKNOWN_RESPONSE"
                raise RuntimeError(
                    f"Неожиданный HTTP {result['http_status']}: {response_body[:2000]}"
                )
            try:
                parsed = json.loads(response_body)
            except Exception:
                parsed = response_body.strip().strip('"')
            doc_id = None
            if isinstance(parsed, str):
                doc_id = parsed.strip()
            elif isinstance(parsed, dict):
                doc_id = parsed.get("id") or parsed.get("document_id") or parsed.get("documentId")
            if not doc_id:
                result["status"] = "CREATED_ID_NOT_PARSED"
                raise RuntimeError(
                    "Сервер ответил успешным HTTP, но идентификатор документа не распознан. "
                    "Не отправляй файл повторно; проверь раздел документов в ЛК."
                )
            result["gis_document_id"] = str(doc_id)
            result["status"] = "CREATED_PENDING_STATUS_CHECK"

            # Current document-info endpoint is v4; create remains the unified v3 endpoint.
            parsed_endpoint = urllib.parse.urlparse(endpoint)
            api_root = f"{parsed_endpoint.scheme}://{parsed_endpoint.netloc}"
            info_url = api_root + "/api/v4/true-api/doc/" + urllib.parse.quote(str(doc_id), safe="") + "/info?body=false"
            info_req = urllib.request.Request(
                info_url,
                headers={"Authorization": "Bearer " + token, "Accept": "application/json"},
                method="GET",
            )
            try:
                with urllib.request.urlopen(info_req, timeout=45) as info_response:
                    info_text = info_response.read().decode("utf-8-sig", errors="replace")
                    result["status_http"] = info_response.status
                    try:
                        result["processing_result"] = json.loads(info_text)
                    except Exception:
                        result["processing_result"] = info_text[:5000]
                    result["status"] = "CREATED_STATUS_RETRIEVED"
            except Exception as status_exc:
                result["status_check_error"] = str(status_exc)
                result["status"] = "CREATED_STATUS_NOT_YET_AVAILABLE"
        except Exception as exc:
            result.setdefault("status", "SUBMISSION_RESULT_UNKNOWN")
            result["error"] = str(exc)

        # Keep a local audit record without token or signature material.
        try:
            log_path = Path(BASE_DIR) / "chz_submission_log.json"
            try:
                existing = json.loads(log_path.read_text(encoding="utf-8"))
                if not isinstance(existing, list):
                    existing = []
            except Exception:
                existing = []
            existing.append(result)
            temp = log_path.with_suffix(".json.tmp")
            temp.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(temp, log_path)
            result["local_log"] = str(log_path)
        except Exception as log_exc:
            result["local_log_error"] = str(log_exc)

        def finish():
            try:
                bar.stop()
                status_win.grab_release()
                status_win.destroy()
            except Exception:
                pass
            state = result.get("status", "")
            if state == "CREATED_STATUS_RETRIEVED":
                messagebox.showinfo(
                    "Документ принят сервером",
                    "Запрос создания документа принят. Это ещё не означает, что КИЗ уже выведены из оборота.\n\n"
                    f"ID документа ГИС МТ: {result.get('gis_document_id')}\n"
                    f"HTTP создания: {result.get('http_status')}\n"
                    f"HTTP проверки: {result.get('status_http')}\n"
                    f"Ответ обработки:\n{json.dumps(result.get('processing_result'), ensure_ascii=False, indent=2)[:3500]}\n\n"
                    "Сверь итоговый статус документа и статусы КИЗ в ЛК.",
                    parent=parent,
                )
            elif state == "CREATED_STATUS_NOT_YET_AVAILABLE":
                messagebox.showwarning(
                    "Документ создан, статус пока не получен",
                    "Не отправляй этот файл повторно.\n\n"
                    f"ID документа: {result.get('gis_document_id')}\n"
                    f"HTTP создания: {result.get('http_status')}\n"
                    f"Проверка статуса: {result.get('status_check_error')}\n\n"
                    "Открой раздел документов в ЛК Честного ЗНАКа и проверь этот ID.",
                    parent=parent,
                )
            else:
                messagebox.showerror(
                    "Результат отправки требует проверки",
                    "Не выполняй повторную отправку автоматически.\n\n"
                    f"Статус: {state}\n"
                    f"HTTP: {result.get('http_status')}\n"
                    f"Ошибка: {result.get('error')}\n"
                    f"Ответ сервера: {result.get('server_response', '')[:1800]}\n\n"
                    "Если сервер мог получить запрос, сначала проверь документ в ЛК.",
                    parent=parent,
                )
        parent.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()


def _chz_extract_status_records(payload):
    """Extract CIS status records from known True API response envelopes without guessing status."""
    records = []
    def walk(node):
        if isinstance(node, dict):
            cis = node.get("cis") or node.get("requestedCis") or node.get("requested_cis")
            status = node.get("status") or node.get("cisStatus") or node.get("statusName")
            if cis and status:
                records.append((str(cis), str(status), node))
            for key in ("cisInfo", "result", "results", "codes", "items", "data"):
                if key in node:
                    walk(node[key])
        elif isinstance(node, list):
            for item in node:
                walk(item)
    walk(payload)
    return records

def check_chz_remote_statuses():
    """Read-only /cises/info status check; never submits withdrawal documents."""
    if not _chz_sale_records:
        messagebox.showwarning(
            "Проверка статусов КИЗ",
            "Сначала импортируй продажи из Excel Wildberries.",
            parent=root,
        )
        return
    codes = list(dict.fromkeys(
        str(row.get("cis", "")).strip() for row in _chz_sale_records
        if str(row.get("cis", "")).strip()
    ))
    if not codes:
        messagebox.showwarning("Проверка статусов КИЗ", "В Excel не найдено КИЗ.", parent=root)
        return
    try:
        token = _chz_get_united_token()
    except Exception:
        if messagebox.askyesno(
            "Нужна авторизация",
            "Токен True API отсутствует или истёк.\n\n"
            "Выполнить авторизацию через выбранный сертификат Рутокена? "
            "КИЗ и документы вывода отправляться не будут.",
            parent=root,
        ):
            authenticate_chz_true_api()
        return

    status_window = tk.Toplevel(root)
    status_window.title("Проверка статусов КИЗ — только чтение")
    status_window.geometry("480x150")
    status_window.transient(root)
    status_text = tk.StringVar(value=f"Проверяю {len(codes)} уникальных КИЗ через True API…")
    tk.Label(status_window, textvariable=status_text, bg=PANEL, fg=WHITE,
             wraplength=440, justify="left").pack(padx=18, pady=22)
    progress = ttk.Progressbar(status_window, mode="indeterminate")
    progress.pack(fill="x", padx=18, pady=(0, 18))
    progress.start(12)

    def worker():
        import urllib.request, urllib.error
        endpoint = _normalize_chz_api_base(chz_endpoint_var.get()).rstrip("/")
        _validate_chz_endpoint(endpoint)
        found = {}
        # True API /cises/info supports up to 1000 CIS per request.
        for offset in range(0, len(codes), 1000):
            batch = codes[offset:offset+1000]
            body = json.dumps(batch, ensure_ascii=False).encode("utf-8")
            req = urllib.request.Request(
                endpoint + "/cises/info?pg=lp",
                data=body,
                headers={
                    "Authorization": "Bearer " + token,
                    "Accept": "application/json",
                    "Content-Type": "application/json",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=120) as response:
                raw = response.read()
                if response.status != 200:
                    raise RuntimeError(f"True API HTTP {response.status}: {raw[:1200]!r}")
                payload = json.loads(raw.decode("utf-8-sig"))
            for cis, status, record in _chz_extract_status_records(payload):
                found[cis] = {"status": status, "raw": record}
        missing = [c for c in codes if c not in found]
        def finish():
            global _chz_remote_status_results
            _chz_remote_status_results = found
            progress.stop()
            status_window.destroy()
            # Match status values by exact CIS returned from the API.
            for row in _chz_sale_records:
                row["remote_status"] = found.get(str(row.get("cis", "")).strip(), {}).get("status", "")
            introduced = sum(1 for c in codes if found.get(c, {}).get("status", "").upper() in
                             {"INTRODUCED", "В ОБОРОТЕ"})
            not_in_turnover = sum(1 for c in codes if c in found and
                                  found[c]["status"].upper() not in {"INTRODUCED", "В ОБОРОТЕ"})
            messagebox.showinfo(
                "Проверка статусов завершена",
                f"Уникальных КИЗ: {len(codes)}\n"
                f"В обороте: {introduced}\n"
                f"Не в обороте / другой статус: {not_in_turnover}\n"
                f"Нет однозначного ответа: {len(missing)}\n\n"
                "Это только чтение статусов. Документы не подписывались и не отправлялись.\n"
                "Коды без однозначного ответа не считаются готовыми к выводу.",
                parent=root,
            )
        root.after(0, finish)

    def worker_guard():
        try:
            worker()
        except Exception as exc:
            def fail(message=str(exc)):
                progress.stop()
                status_window.destroy()
                messagebox.showerror("Проверка статусов КИЗ", message, parent=root)
            root.after(0, fail)
    threading.Thread(target=worker_guard, daemon=True).start()

def preview_chz_withdrawal():
    """Interactive offline preview with MarkZnak-style operation and reason dropdowns."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    operation_options = [
        "Ввод в оборот",
        "Отгрузка",
        "Отгрузка в ЕАЭС",
        "Вывод из оборота",
        "Возврат в оборот",
        "Наборы",
        "Перемаркировка",
    ]
    reason_options = [
        "Розничная реализация",
        "Трансграничная продажа в страны ЕАЭС",
        "Экспорт за пределы стран ЕАЭС",
        "Возврат физическому лицу",
        "Дистанционная продажа",
        "Использование для собственных нужд",
        "Утрата",
        "Уничтожение",
        "Конфискация",
        "Утилизация",
        "Демонстрационные образцы",
    ]

    operation_var = tk.StringVar(value="Вывод из оборота")
    reason_var = tk.StringVar(value="Дистанционная продажа")
    preview = _chz_build_withdrawal_preview(operation_var.get(), reason_var.get())

    win = tk.Toplevel(root)
    win.title("WB Loader — подготовка документов Честного ЗНАКа")
    win.geometry("1120x780")
    win.minsize(800, 560)

    top = tk.Frame(win, bg=PANEL_2, padx=12, pady=10)
    top.pack(fill="x")
    title_label = tk.Label(
        top, text="", bg=PANEL_2, fg=WHITE,
        font=("Segoe UI", 10, "bold")
    )
    title_label.pack(anchor="w")

    selectors = tk.Frame(win, bg=PANEL, padx=12, pady=9)
    selectors.pack(fill="x")

    tk.Label(
        selectors, text="Операция", bg=PANEL, fg=WHITE,
        font=("Segoe UI", 9, "bold")
    ).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 4))
    operation_box = ttk.Combobox(
        selectors, textvariable=operation_var,
        values=operation_options, state="readonly", width=42
    )
    operation_box.grid(row=1, column=0, sticky="ew", padx=(0, 14))

    tk.Label(
        selectors, text="Причина вывода из оборота", bg=PANEL, fg=WHITE,
        font=("Segoe UI", 9, "bold")
    ).grid(row=0, column=1, sticky="w", padx=(0, 8), pady=(0, 4))
    reason_box = ttk.Combobox(
        selectors, textvariable=reason_var,
        values=reason_options, state="readonly", width=48
    )
    reason_box.grid(row=1, column=1, sticky="ew")
    selectors.columnconfigure(0, weight=1)
    selectors.columnconfigure(1, weight=1)

    status_label = tk.Label(
        top, text="", bg=PANEL_2, fg="#FF7777",
        justify="left", wraplength=1060
    )
    status_label.pack(anchor="w", pady=(6, 0))

    text_box = tk.Text(
        win, bg=LOG_BG, fg=WHITE, insertbackground=WHITE,
        wrap="none", font=("Consolas", 9)
    )
    text_box.pack(fill="both", expand=True, padx=12, pady=10)

    buttons = tk.Frame(win, bg=PANEL)
    buttons.pack(fill="x", padx=12, pady=(0, 12))
    sign_button = None

    def refresh_preview(*_):
        nonlocal preview
        preview = _chz_build_withdrawal_preview(
            operation_var.get(), reason_var.get()
        )
        title_label.configure(
            text=(
                f"{operation_var.get()} · {reason_var.get()} | "
                f"Продаж WB: {preview['source_sales_rows']} | "
                f"Уникальных КИЗ: {preview['unique_code_count']} | "
                f"Документов по датам: {len(preview['documents'])}"
            )
        )
        if preview["blockers"]:
            status_label.configure(
                text="ПОДГОТОВКА ЗАБЛОКИРОВАНА — " + " | ".join(preview["blockers"]),
                fg="#FF7777",
            )
        else:
            status_label.configure(
                text=(
                    "Локальные проверки пройдены. Это предварительная подготовка; "
                    "статус кодов в ГИС МТ отдельно не подтверждается."
                ),
                fg="#55D68B",
            )
        text_box.configure(state="normal")
        text_box.delete("1.0", "end")
        text_box.insert("1.0", json.dumps(preview, ensure_ascii=False, indent=2))
        text_box.configure(state="disabled")
        if sign_button is not None:
            sign_button.configure(
                state="disabled" if preview["blockers"] else "normal",
                bg="#B42318" if preview["blockers"] else PURPLE,
            )

    def export_manual_codes_and_prices():
        """Export a one-column KI upload sheet plus aligned WB prices for manual entry."""
        try:
            import openpyxl
            from openpyxl.styles import Font, Alignment
            from openpyxl.utils import get_column_letter

            if preview.get("blockers"):
                raise ValueError(
                    "Экспорт заблокирован: сначала исправь причины блокировки в предварительной проверке."
                )
            rows = []
            seen = set()
            for document in preview.get("documents", []):
                pd = document.get("product_document", {})
                for product in pd.get("products", []):
                    full_cis = str(product.get("cis", "")).strip()
                    ki = full_cis.split(chr(29), 1)[0].strip()
                    cost = product.get("product_cost")
                    if not ki:
                        raise ValueError("В подготовке найден пустой КИЗ.")
                    if ki in seen:
                        raise ValueError(f"Повтор КИЗ в подготовке: {ki}")
                    if not isinstance(cost, int) or cost < 0:
                        raise ValueError(f"Для КИЗ {ki} отсутствует корректная стоимость.")
                    seen.add(ki)
                    rows.append((ki, round(cost / 100, 2), pd.get("action_date", "")))

            if not rows:
                raise ValueError("В подготовке нет КИЗ для экспорта.")

            destination = filedialog.asksaveasfilename(
                title="Сохранить КИЗ и цены для ручного заполнения Честного ЗНАКа",
                initialdir=BASE_DIR,
                initialfile="chz_codes_and_prices.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Книга Excel", "*.xlsx")],
                parent=win,
            )
            if not destination:
                return

            out_wb = openpyxl.Workbook()
            upload_ws = out_wb.active
            upload_ws.title = "Данные для ЧЗ"
            # CRPT XLSX form-import: mandatory code column first, then VAT-inclusive unit price.
            upload_ws.append(["Код маркировки", "Цена за единицу с НДС"])
            for header_cell in upload_ws[1]:
                header_cell.font = Font(bold=True)
            for idx, (ki, price, action_date) in enumerate(rows, start=2):
                code_cell = upload_ws.cell(idx, 1, ki)
                code_cell.number_format = "@"
                price_cell = upload_ws.cell(idx, 2, price)
                price_cell.number_format = "0.00"
            upload_ws.column_dimensions["A"].width = 48
            upload_ws.column_dimensions["B"].width = 26
            upload_ws.freeze_panes = "A2"

            price_ws = out_wb.create_sheet("Цены по порядку")
            price_ws["A1"] = "Цена из WB, ₽"
            price_ws["A1"].font = Font(bold=True)
            for idx, (ki, price, action_date) in enumerate(rows, start=2):
                c = price_ws.cell(idx, 1, price)
                c.number_format = "0.00"
            price_ws.column_dimensions["A"].width = 22
            price_ws.freeze_panes = "A2"

            full_ws = out_wb.create_sheet("Сверка КИЗ и цены")
            full_ws.append(["КИ (первая и вторая группы)", "Стоимость из WB, ₽", "Дата продажи WB"])
            for cell in full_ws[1]:
                cell.font = Font(bold=True)
            for ki, price, action_date in rows:
                full_ws.append([ki, price, action_date])
                full_ws.cell(full_ws.max_row, 1).number_format = "@"
                full_ws.cell(full_ws.max_row, 2).number_format = "0.00"
            full_ws.column_dimensions["A"].width = 48
            full_ws.column_dimensions["B"].width = 22
            full_ws.column_dimensions["C"].width = 20
            full_ws.freeze_panes = "A2"

            info_ws = out_wb.create_sheet("Инструкция")
            info_ws.append(["Важно"])
            info_ws.append(["Вкладка «Данные для ЧЗ» предназначена для загрузки всех данных сразу: первый столбец — КИЗ, второй — цена за единицу с НДС."])
            info_ws.append(["В окне загрузки Честного ЗНАКа выбери «Использовать все данные», включи «В файле есть заголовки» и сопоставь второй столбец с полем «Цена за единицу с НДС»."])
            info_ws.append(["Вкладка «Цены по порядку» и вкладка «Сверка КИЗ и цены» оставлены для дополнительного контроля."])
            info_ws.append(["Стоимость взята из исходного WB Excel, лист «КИЗ», колонка «Стоимость», и переведена из копеек в рубли."])
            info_ws.append(["Перед внесением в поле «Цена за единицу с НДС» проверь, что колонка WB «Стоимость» соответствует требуемой цене с НДС. НДС автоматически не пересчитывался."])
            info_ws.column_dimensions["A"].width = 115
            for row in info_ws.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            out_wb.save(destination)

            # Read back and verify row counts and positional correspondence.
            check = openpyxl.load_workbook(destination, data_only=True, read_only=True)
            upload_count = sum(1 for r in check["КИ для загрузки"].iter_rows(values_only=True) if r[0] is not None)
            price_count = sum(1 for r in check["Цены по порядку"].iter_rows(min_row=2, values_only=True) if r[0] is not None)
            full_count = check["Сверка КИЗ и цены"].max_row - 1
            check.close()
            if not (upload_count == price_count == full_count == len(rows)):
                raise ValueError("Контрольная проверка количества строк в Excel не пройдена.")

            messagebox.showinfo(
                "Excel КИЗ и цены готов",
                f"Сохранено КИЗ: {len(rows)}\n"
                f"Цен: {len(rows)}\n\n"
                "Для загрузки в Честный ЗНАК используй вкладку «Данные для ЧЗ» и выбери «Использовать все данные». "
                "Сопоставь второй столбец с полем «Цена за единицу с НДС». "
                "Перед подписанием проверь, что стоимость WB действительно является ценой с НДС.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Экспорт КИЗ и цен", str(exc), parent=win)

    def export_true_api_json():
        """Export unsigned True API MANUAL/LK_RECEIPT payloads for review; never submits."""
        try:
            if preview.get("blockers"):
                raise ValueError(
                    "Экспорт заблокирован: сначала исправь ошибки подготовки и конфликты КИЗ."
                )
            fias_id = str(preview.get("fias_id") or _chz_get_fias_id()).strip()
            if not fias_id:
                raise ValueError("Не указан ФИАС активного МОД.")
            import uuid
            uuid.UUID(fias_id)

            documents = preview.get("documents") or []
            if not documents:
                raise ValueError("Нет документов для экспорта.")

            # Keep the exact API envelope structure expected before detached signing.
            api_documents = []
            total_codes = 0
            for item in documents:
                pd = dict(item.get("product_document") or {})
                if str(pd.get("fias_id") or "").strip() != fias_id:
                    raise ValueError(
                        "ФИАС отсутствует или отличается в одном из документов. "
                        "Пересобери предварительную проверку."
                    )
                if pd.get("action") != "DISTANCE":
                    raise ValueError("Поддерживается только причина DISTANCE (дистанционная продажа).")
                products = pd.get("products")
                if not isinstance(products, list) or not products:
                    raise ValueError("В одном из документов отсутствуют товары.")
                for product in products:
                    if not product.get("cis"):
                        raise ValueError("В документе найден товар без КИЗ.")
                    if not isinstance(product.get("product_cost"), int):
                        raise ValueError("В документе найдена цена не в целых копейках.")
                total_codes += len(products)
                api_documents.append({
                    "type": "LK_RECEIPT",
                    "document_format": "MANUAL",
                    "product_document": pd,
                })

            payload = {
                "format": "True API / MANUAL / LK_RECEIPT",
                "exported_at_local": __import__("time").strftime("%Y-%m-%d %H:%M:%S"),
                "submission_status": "NOT_SENT",
                "signature_status": "NOT_SIGNED",
                "inn": str(preview.get("inn") or chz_inn_var.get()).strip(),
                "fias_id": fias_id,
                "kpp": None,
                "document_count": len(api_documents),
                "unique_code_count": total_codes,
                "documents": api_documents,
                "important": [
                    "Это локальный неподписанный файл подготовки, а не готовый запрос на отправку.",
                    "Перед отправкой каждый product_document должен быть подписан УКЭП; подпись не включена в этот файл.",
                    "Проверь ФИАС, даты и цены. Автоматической отправки нет.",
                ],
            }

            destination = filedialog.asksaveasfilename(
                title="Сохранить JSON для True API (без подписи и отправки)",
                initialdir=BASE_DIR,
                initialfile="chz_true_api_unsigned.json",
                defaultextension=".json",
                filetypes=[("JSON", "*.json")],
                parent=win,
            )
            if not destination:
                return
            temp_path = destination + ".tmp"
            with open(temp_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            os.replace(temp_path, destination)

            # Read back and verify FIAS is present in every per-date product_document.
            with open(destination, "r", encoding="utf-8") as f:
                check = json.load(f)
            if len(check.get("documents", [])) != len(api_documents):
                raise ValueError("Контрольная проверка количества документов не пройдена.")
            if any(
                d.get("product_document", {}).get("fias_id") != fias_id
                for d in check["documents"]
            ):
                raise ValueError("Контрольная проверка ФИАС не пройдена.")

            messagebox.showinfo(
                "JSON для True API сформирован",
                f"Документов: {len(api_documents)}\n"
                f"КИЗ: {total_codes}\n"
                f"ФИАС МОД: {fias_id}\n\n"
                "Файл сохранён без подписи и НЕ отправлен. "
                "Для реальной отправки используй отдельный процесс подписания и подтверждённую интеграцию.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Экспорт JSON True API", str(exc), parent=win)

    def save_preview():
        path = filedialog.asksaveasfilename(
            title="Сохранить предварительную проверку вывода",
            initialdir=BASE_DIR,
            initialfile="chz_withdrawal_preview_v70.json",
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
            parent=win,
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(preview, f, ensure_ascii=False, indent=2)
            messagebox.showinfo(
                "Предварительная проверка сохранена",
                f"Файл сохранён:\n{path}\n\n"
                "Это локальный preview. Он не является подписанным запросом и не отправлен в ГИС МТ.",
                parent=win,
            )
        except Exception as exc:
            messagebox.showerror("Сохранение", str(exc), parent=win)

    sign_button = tk.Button(
        buttons,
        text="Подписать Рутокеном и сохранить (БЕЗ ОТПРАВКИ)",
        command=lambda: _chz_sign_and_save_prepared_documents(preview, win),
        bg="#B42318" if preview["blockers"] else PURPLE,
        fg=WHITE, padx=14, pady=7, relief="flat",
        state="disabled" if preview["blockers"] else "normal",
    )
    sign_button.pack(side="left")
    tk.Button(
        buttons,
        text="JSON для True API (без отправки)",
        command=export_true_api_json,
        bg="#315A8A", fg=WHITE, padx=12, pady=7, relief="flat",
    ).pack(side="left", padx=(8, 0))
    tk.Button(
        buttons,
        text="Excel: КИЗ + цены для ЧЗ",
        command=export_manual_codes_and_prices,
        bg="#167A45", fg=WHITE, padx=12, pady=7, relief="flat",
    ).pack(side="left", padx=(8, 0))
    tk.Button(
        buttons, text="Сохранить проверку JSON", command=save_preview,
        bg=PURPLE, fg=WHITE, padx=14, pady=7, relief="flat"
    ).pack(side="right")
    tk.Button(
        buttons, text="Закрыть", command=win.destroy,
        bg=PANEL_3, fg=WHITE, padx=14, pady=7, relief="flat"
    ).pack(side="right", padx=(0, 8))

    operation_box.bind("<<ComboboxSelected>>", refresh_preview)
    reason_box.bind("<<ComboboxSelected>>", refresh_preview)
    refresh_preview()


def export_chz_draft():
    preview_chz_withdrawal()

def open_sales_review_table():
    """Открывает локальный CSV-отчёт в таблице с фильтрами; ничего не отправляет."""
    import csv
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    path = filedialog.askopenfilename(
        title="Откройте отчёт archive_sales_review.csv",
        filetypes=[("CSV", "*.csv"), ("Все файлы", "*.*")],
    )
    if not path:
        return

    try:
        with open(path, "r", newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f, delimiter=";")
            rows = list(reader)
            headers = reader.fieldnames or []
        if not headers:
            raise ValueError("CSV не содержит заголовков.")
    except Exception as exc:
        messagebox.showerror("Таблица проверки", f"Не удалось прочитать CSV:\n{exc}")
        return

    required = ["№ задания", "Стикер", "Статус задания", "КИЗ_оригинал_без_изменений", "Проверка"]
    missing = [h for h in required if h not in headers]
    if missing:
        messagebox.showerror(
            "Таблица проверки",
            "Это не ожидаемый отчёт продаж. Не найдены столбцы:\n" + ", ".join(missing)
        )
        return

    win = tk.Toplevel(root)
    win.title("WB Loader — проверка продаж и КИЗ")
    win.geometry("1400x760")
    win.minsize(900, 500)

    top = tk.Frame(win, padx=10, pady=8)
    top.pack(fill="x")
    tk.Label(top, text=f"Отчёт: {os.path.basename(path)} · строк: {len(rows)}").pack(side="left")

    filters = tk.Frame(win, padx=10, pady=4)
    filters.pack(fill="x")
    tk.Label(filters, text="Категория:").pack(side="left", padx=(0, 5))
    category_var = tk.StringVar(value="Все записи")
    categories = [
        "Все записи",
        "Дубликаты КИЗ",
        "U+FFFD — проверить код",
        "Неполные реквизиты",
        "Нет связанного задания",
        "Статус задания",
        "Без предупреждений (кроме статуса ГИС МТ)",
        "Уже встречался ранее",
    ]
    category_box = ttk.Combobox(filters, textvariable=category_var, values=categories, state="readonly", width=38)
    category_box.pack(side="left", padx=(0, 12))
    tk.Label(filters, text="Поиск:").pack(side="left")
    search_var = tk.StringVar()
    search_entry = tk.Entry(filters, textvariable=search_var, width=34)
    search_entry.pack(side="left", padx=(5, 8))

    columns = [
        "№ задания", "Стикер", "Статус задания", "Результат сопоставления",
        "КИЗ_оригинал_без_изменений", "Номер чека", "Дата",
        "Повторов КИЗ в продажах", "Ранее встречался в WB Loader", "Проверка",
    ]
    columns = [c for c in columns if c in headers]
    body = tk.Frame(win, padx=10, pady=4)
    body.pack(fill="both", expand=True)
    tree = ttk.Treeview(body, columns=columns, show="headings", selectmode="extended")
    ybar = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
    xbar = ttk.Scrollbar(body, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
    tree.grid(row=0, column=0, sticky="nsew")
    ybar.grid(row=0, column=1, sticky="ns")
    xbar.grid(row=1, column=0, sticky="ew")
    body.rowconfigure(0, weight=1)
    body.columnconfigure(0, weight=1)

    widths = {
        "№ задания": 125, "Стикер": 125, "Статус задания": 130,
        "Результат сопоставления": 230, "КИЗ_оригинал_без_изменений": 360,
        "Номер чека": 130, "Дата": 150, "Повторов КИЗ в продажах": 145,
        "Проверка": 480, "Ранее встречался в WB Loader": 170,
    }
    for col in columns:
        tree.heading(col, text=col)
        tree.column(col, width=widths.get(col, 150), minwidth=90, stretch=True)

    visible_ids = []
    row_by_iid = {}

    def matches_filter(row):
        check = row.get("Проверка", "").casefold()
        cat = category_var.get()
        if cat == "Дубликаты КИЗ" and "дубликат" not in check:
            return False
        if cat == "U+FFFD — проверить код" and ("u+fffd" not in check and "�" not in row.get("КИЗ_оригинал_без_изменений", "")):
            return False
        if cat == "Неполные реквизиты" and "неполные фискальные" not in check:
            return False
        if cat == "Нет связанного задания" and "нет связанного задания" not in check:
            return False
        if cat == "Статус задания" and "статус задания" not in check:
            return False
        if cat == "Без предупреждений (кроме статуса ГИС МТ)" and "предварительно согласуется" not in check:
            return False
        if cat == "Уже встречался ранее" and row.get("Ранее встречался в WB Loader", "").strip().upper() != "ДА":
            return False
        query = search_var.get().strip().casefold()
        if query and not any(query in str(row.get(k, "")).casefold() for k in row):
            return False
        return True

    def refresh(*_):
        tree.delete(*tree.get_children())
        row_by_iid.clear()
        count = 0
        for idx, row in enumerate(rows):
            if not matches_filter(row):
                continue
            iid = str(idx)
            tree.insert("", "end", iid=iid, values=[row.get(col, "") for col in columns])
            row_by_iid[iid] = row
            count += 1
        count_label.configure(text=f"Показано: {count} из {len(rows)}")

    category_box.bind("<<ComboboxSelected>>", refresh)
    search_var.trace_add("write", refresh)

    bottom = tk.Frame(win, padx=10, pady=8)
    bottom.pack(fill="x")
    count_label = tk.Label(bottom, text="")
    count_label.pack(side="left")

    def export_selected():
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("Экспорт", "Сначала выдели строки в таблице.", parent=win)
            return
        dest = filedialog.asksaveasfilename(
            parent=win, title="Экспортировать выбранные строки",
            initialfile="wb_sales_selected.csv", defaultextension=".csv",
            filetypes=[("CSV UTF-8", "*.csv")],
        )
        if not dest:
            return
        try:
            with open(dest, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=headers, delimiter=";")
                writer.writeheader()
                for iid in selected:
                    writer.writerow(row_by_iid[iid])
            messagebox.showinfo("Экспорт", f"Экспортировано строк: {len(selected)}\n{dest}", parent=win)
        except Exception as exc:
            messagebox.showerror("Экспорт", str(exc), parent=win)

    def export_filtered():
        chosen = [row for row in rows if matches_filter(row)]
        if not chosen:
            messagebox.showwarning("Экспорт", "Нет строк для экспорта.", parent=win)
            return
        dest = filedialog.asksaveasfilename(
            parent=win, title="Экспортировать текущий фильтр",
            initialfile="wb_sales_filtered.csv", defaultextension=".csv",
            filetypes=[("CSV UTF-8", "*.csv")],
        )
        if not dest:
            return
        try:
            with open(dest, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=headers, delimiter=";")
                writer.writeheader()
                writer.writerows(chosen)
            messagebox.showinfo("Экспорт", f"Экспортировано строк: {len(chosen)}\n{dest}", parent=win)
        except Exception as exc:
            messagebox.showerror("Экспорт", str(exc), parent=win)

    tk.Button(bottom, text="Экспорт выделенных", command=export_selected).pack(side="right", padx=(6, 0))
    tk.Button(bottom, text="Экспорт текущего фильтра", command=export_filtered).pack(side="right", padx=(6, 0))
    tk.Button(bottom, text="Обновить", command=refresh).pack(side="right", padx=(6, 0))
    refresh()


def prepare_wb_sales_candidates():
    """
    Офлайн-отчёты:
    1) строки с типом операции «Продажа», с дедупликацией и сверкой статуса задания;
    2) отдельный список кодов, требующих восстановления/ручной проверки.
    КИЗ не исправляются и ничего не отправляется в ГИС МТ.
    """
    import csv
    from collections import Counter, defaultdict

    path = filedialog.askopenfilename(
        title="Выберите оригинальный Excel Wildberries",
        filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
    )
    if not path:
        return

    try:
        import openpyxl
    except Exception:
        messagebox.showerror(
            "Подготовка продаж",
            "Для чтения Excel нужен пакет openpyxl.\n"
            f"Установите командой:\n{sys.executable} -m pip install openpyxl"
        )
        return

    def nh(value):
        return re.sub(r"\s+", " ", str(value or "")).strip().casefold()

    def fmt(value):
        if value is None:
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)

    def header_map(row):
        return {nh(v): i for i, v in enumerate(row) if v is not None}

    def get(row, hm, name):
        idx = hm.get(nh(name))
        return row[idx] if idx is not None and idx < len(row) else ""

    wb = None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "КИЗ" not in wb.sheetnames:
            raise ValueError("В книге нет листа «КИЗ».")
        if "Сборочные задания" not in wb.sheetnames:
            raise ValueError("В книге нет листа «Сборочные задания».")

        # Read task statuses and index by both task ID + sticker, with task ID fallback.
        task_ws = wb["Сборочные задания"]
        task_iter = task_ws.iter_rows(values_only=True)
        task_hm = header_map(next(task_iter, ()))
        for required in ("№ задания", "Статус задания"):
            if nh(required) not in task_hm:
                raise ValueError(f"На листе «Сборочные задания» нет столбца «{required}».")

        task_by_pair = defaultdict(list)
        task_by_id = defaultdict(list)
        for row in task_iter:
            task_id = fmt(get(row, task_hm, "№ задания")).strip()
            sticker = fmt(get(row, task_hm, "Стикер")).strip()
            status = fmt(get(row, task_hm, "Статус задания")).strip()
            if not task_id and not sticker:
                continue
            item = {
                "task_id": task_id,
                "sticker": sticker,
                "status": status,
                "name": fmt(get(row, task_hm, "Наименование")),
                "size": fmt(get(row, task_hm, "Размер")),
                "color": fmt(get(row, task_hm, "Цвет")),
                "barcode": fmt(get(row, task_hm, "Баркод")),
            }
            if task_id:
                task_by_id[nh(task_id)].append(item)
            task_by_pair[(nh(task_id), nh(sticker))].append(item)

        kiz_ws = wb["КИЗ"]
        kiz_iter = kiz_ws.iter_rows(values_only=True)
        kiz_hm = header_map(next(kiz_iter, ()))
        required_kiz = ("№ задания", "Стикер", "КИЗ", "Тип операции")
        missing = [h for h in required_kiz if nh(h) not in kiz_hm]
        if missing:
            raise ValueError("На листе «КИЗ» не найдены столбцы: " + ", ".join(missing))

        kiz_rows = []
        all_code_counts = Counter()
        for row_num, row in enumerate(kiz_iter, start=2):
            task_id = fmt(get(row, kiz_hm, "№ задания")).strip()
            sticker = fmt(get(row, kiz_hm, "Стикер")).strip()
            raw_code = fmt(get(row, kiz_hm, "КИЗ"))
            operation = fmt(get(row, kiz_hm, "Тип операции")).strip()
            if not task_id and not sticker and not raw_code:
                continue
            if raw_code:
                all_code_counts[raw_code] += 1
            kiz_rows.append({
                "excel_row": row_num,
                "task_id": task_id,
                "sticker": sticker,
                "code": raw_code,
                "operation": operation,
                "receipt": fmt(get(row, kiz_hm, "Номер чека")),
                "cost": fmt(get(row, kiz_hm, "Стоимость")),
                "currency": fmt(get(row, kiz_hm, "Валюта")),
                "fn": fmt(get(row, kiz_hm, "Номер фискального накопителя")),
                "date": fmt(get(row, kiz_hm, "Дата")),
            })

        sales = [r for r in kiz_rows if nh(r["operation"]) == nh("Продажа")]
        sale_code_counts = Counter(r["code"] for r in sales if r["code"])
        sale_rows = []
        recovery_rows = []
        counts = Counter()

        # Snapshot BEFORE this run is recorded: all rows in this same workbook are
        # assessed consistently, while repeated imports in later runs are detected.
        history_conn = _wb_history_connect()
        prior_hashes = {
            row[0] for row in history_conn.execute("SELECT code_hash FROM seen_kiz")
        }
        import hashlib
        import datetime
        source_basename = os.path.basename(path)


        for item in sales:
            code = item["code"]
            code_hash = hashlib.sha256(code.encode("utf-8")).hexdigest() if code else ""
            seen_before = bool(code_hash and code_hash in prior_hashes)
            has_replacement = "\ufffd" in code
            duplicate_total = sale_code_counts.get(code, 0) if code else 0

            pair_matches = task_by_pair.get((nh(item["task_id"]), nh(item["sticker"])), [])
            matches = pair_matches or task_by_id.get(nh(item["task_id"]), [])
            unique_statuses = sorted({m["status"] for m in matches if m["status"]})
            task_status = " / ".join(unique_statuses) if unique_statuses else ""
            task_link = "СОВПАДЕНИЕ ПО № ЗАДАНИЯ + СТИКЕРУ" if pair_matches else (
                "СОВПАДЕНИЕ ТОЛЬКО ПО № ЗАДАНИЯ" if matches else "ЗАДАНИЕ НЕ НАЙДЕНО"
            )

            flags = []
            if not code:
                flags.append("ПУСТОЙ КИЗ")
            if has_replacement:
                flags.append("КИЗ С U+FFFD — НУЖНО ПОЛУЧИТЬ ИСХОДНЫЙ КОД")
            if code and duplicate_total > 1:
                flags.append(f"ДУБЛИКАТ КИЗ В ПРОДАЖАХ ({duplicate_total} вхожд.)")
            if seen_before:
                flags.append("УЖЕ ВСТРЕЧАЛСЯ В ПРЕДЫДУЩЕЙ ВЫГРУЗКЕ WB LOADER — НЕ СТАТУС ГИС МТ")
            if not matches:
                flags.append("НЕТ СВЯЗАННОГО ЗАДАНИЯ")
            elif not pair_matches:
                flags.append("СВЯЗЬ ТОЛЬКО ПО № ЗАДАНИЯ — ПРОВЕРИТЬ СТИКЕР")
            if matches and any(nh(st) != nh("Продано") for st in unique_statuses):
                flags.append("СТАТУС ЗАДАНИЯ НЕ «ПРОДАНО» ИЛИ ЕСТЬ КОНФЛИКТ")
            if not item["receipt"] or not item["fn"] or not item["date"]:
                flags.append("НЕПОЛНЫЕ ФИСКАЛЬНЫЕ РЕКВИЗИТЫ")

            if not flags:
                flags.append("ПРЕДВАРИТЕЛЬНО СОГЛАСУЕТСЯ — СТАТУС В ГИС МТ НЕ ПРОВЕРЕН")
            issue = "; ".join(flags)
            counts.update(flags)

            sale_rows.append({
                "Строка Excel КИЗ": item["excel_row"],
                "№ задания": item["task_id"],
                "Стикер": item["sticker"],
                "Статус задания": task_status,
                "Результат сопоставления": task_link,
                "КИЗ_оригинал_без_изменений": code,
                "Тип операции": item["operation"],
                "Номер чека": item["receipt"],
                "Стоимость": item["cost"],
                "Валюта": item["currency"],
                "Номер фискального накопителя": item["fn"],
                "Дата": item["date"],
                "Повторов КИЗ в продажах": duplicate_total,
                "Ранее встречался в WB Loader": "ДА" if seen_before else "НЕТ",
                "Проверка": issue,
                "Отправлять автоматически": "НЕТ",
            })

            if not code or has_replacement or (code and duplicate_total > 1) or not matches or not pair_matches:
                recovery_rows.append({
                    "Строка Excel КИЗ": item["excel_row"],
                    "№ задания": item["task_id"],
                    "Стикер": item["sticker"],
                    "Статус задания": task_status,
                    "КИЗ_оригинал_без_изменений": code,
                    "Тип операции": item["operation"],
                    "Повторов КИЗ в продажах": duplicate_total,
                    "Ранее встречался в WB Loader": "ДА" if seen_before else "НЕТ",
                    "Причина ручной проверки": issue,
                    "Действие": "Получить/сверить исходные данные; не исправлять КИЗ автоматически",
                })

        wb.close()
        wb = None

        out_dir = filedialog.askdirectory(
            title="Выберите папку для двух отчётов",
            initialdir=os.path.dirname(path),
        )
        if not out_dir:
            return

        base = os.path.splitext(os.path.basename(path))[0]
        sales_path = os.path.join(out_dir, f"{base}_sales_review.csv")
        recovery_path = os.path.join(out_dir, f"{base}_kiz_recovery.csv")

        sales_columns = [
            "Строка Excel КИЗ", "№ задания", "Стикер", "Статус задания",
            "Результат сопоставления", "КИЗ_оригинал_без_изменений", "Тип операции",
            "Номер чека", "Стоимость", "Валюта", "Номер фискального накопителя",
            "Дата", "Повторов КИЗ в продажах", "Ранее встречался в WB Loader", "Проверка", "Отправлять автоматически",
        ]
        recovery_columns = [
            "Строка Excel КИЗ", "№ задания", "Стикер", "Статус задания",
            "КИЗ_оригинал_без_изменений", "Тип операции", "Повторов КИЗ в продажах",
            "Ранее встречался в WB Loader", "Причина ручной проверки", "Действие",
        ]
        with open(sales_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=sales_columns, delimiter=";")
            writer.writeheader()
            writer.writerows(sale_rows)
        with open(recovery_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=recovery_columns, delimiter=";")
            writer.writeheader()
            writer.writerows(recovery_rows)

        # Record exact raw values only after report files were written successfully.
        now = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
        for item in sales:
            code = item["code"]
            if not code:
                continue
            code_hash = hashlib.sha256(code.encode("utf-8")).hexdigest()
            preview = code[:48]
            task_id = item["task_id"]
            sticker = item["sticker"]
            existing = history_conn.execute(
                "SELECT occurrences FROM seen_kiz WHERE code_hash = ?", (code_hash,)
            ).fetchone()
            if existing:
                history_conn.execute(
                    """UPDATE seen_kiz SET last_seen=?, source_file=?, occurrences=occurrences+1,
                       task_id=?, sticker=?, code_preview=? WHERE code_hash=?""",
                    (now, source_basename, task_id, sticker, preview, code_hash)
                )
            else:
                history_conn.execute(
                    """INSERT INTO seen_kiz
                       (code_hash, code_preview, task_id, sticker, first_seen, last_seen, source_file, occurrences)
                       VALUES (?, ?, ?, ?, ?, ?, ?, 1)""",
                    (code_hash, preview, task_id, sticker, now, now, source_basename)
                )
        history_conn.commit()
        history_conn.close()

        msg = (
            f"Строк с типом операции «Продажа»: {len(sales)}\n"
            f"В списке ручной проверки: {len(recovery_rows)}\n"
            f"КИЗ с U+FFFD: {sum(1 for r in sales if chr(65533) in r['code'])}\n"
            f"Строк продаж с дублирующимся КИЗ: {sum(1 for r in sales if r['code'] and sale_code_counts[r['code']] > 1)}\n\n"
            "Сохранены два отчёта: продажи и отдельный список восстановления/ручной проверки.\n"
            "История встречавшихся КИЗ обновлена локально. Это не статус ГИС МТ.\n"
            "Исходные КИЗ не изменялись. Ни один документ не отправлен.\n\n"
            f"Продажи:\n{sales_path}\n\n"
            f"Ручная проверка:\n{recovery_path}"
        )
        log(f"Честный ЗНАК: подготовлены отчёты продаж и ручной проверки; без отправки.")
        messagebox.showinfo("Отчёты подготовлены", msg)

    except Exception as exc:
        try:
            if wb:
                wb.close()
        except Exception:
            pass
        messagebox.showerror("Подготовка продаж", f"Не удалось обработать Excel:\n{exc}")



def check_and_prepare_kiz_excel():
    """
    Офлайн-проверка КИЗ из экспортной книги WB.
    Важно: исходный код сохраняется буквально; U+FFFD не заменяется автоматически.
    """
    import csv
    from collections import Counter

    path = filedialog.askopenfilename(
        title="Выберите Excel, скачанный из Wildberries",
        filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
    )
    if not path:
        return

    try:
        import openpyxl
    except Exception:
        messagebox.showerror(
            "Проверка КИЗ",
            "Для чтения Excel нужен пакет openpyxl.\n"
            f"Установите командой:\n{sys.executable} -m pip install openpyxl"
        )
        return

    def norm_header(value):
        return re.sub(r"\s+", " ", str(value or "")).strip().casefold()

    def visible_code(value):
        # Только для отображения в отчёте: исходное значение не меняется.
        return str(value).replace("\x1d", "<GS:0x1D>").replace("\x1e", "<RS:0x1E>").replace("\x1f", "<US:0x1F>")

    wb = None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "КИЗ" not in wb.sheetnames:
            raise ValueError("В выбранной книге не найден лист «КИЗ».")

        ws = wb["КИЗ"]
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, ())
        header_map = {norm_header(v): i for i, v in enumerate(headers) if v is not None}

        code_idx = header_map.get("киз")
        if code_idx is None:
            raise ValueError("На листе «КИЗ» не найден столбец «КИЗ».")

        def get(row, title):
            idx = header_map.get(norm_header(title))
            return row[idx] if idx is not None and idx < len(row) else ""

        output_rows = []
        code_counter = Counter()
        total = 0
        empty = 0
        replacement_char = 0
        actual_gs = 0
        duplicates = 0
        seen = set()

        for row in rows:
            raw = row[code_idx] if code_idx < len(row) else None
            if raw is None or str(raw) == "":
                # Пропускаем пустые полностью строки, но считаем строки с заданием без КИЗ.
                task = get(row, "№ задания")
                sticker = get(row, "Стикер")
                if task not in (None, "") or sticker not in (None, ""):
                    total += 1
                    empty += 1
                    output_rows.append({
                        "№ задания": task or "",
                        "Стикер": sticker or "",
                        "КИЗ_оригинал_без_изменений": "",
                        "КИЗ_для_просмотра": "",
                        "Тип операции": get(row, "Тип операции") or "",
                        "Диагностика": "ПУСТОЙ КИЗ",
                        "Можно использовать для API": "НЕТ — нет кода",
                    })
                continue

            raw_text = str(raw)
            total += 1
            has_replacement = "\ufffd" in raw_text
            has_gs = "\x1d" in raw_text
            if has_replacement:
                replacement_char += 1
            if has_gs:
                actual_gs += 1
            if raw_text in seen:
                duplicates += 1
            seen.add(raw_text)
            code_counter[raw_text] += 1

            if has_replacement:
                diagnosis = "ЕСТЬ U+FFFD — исходный разделитель неизвестен; не исправлять автоматически"
                api_ready = "НЕТ — требуется получить исходный код без потери символа"
            elif has_gs:
                diagnosis = "Содержит настоящий управляющий символ GS (0x1D); сохранён как есть"
                api_ready = "НЕ ПРОВЕРЕНО — сверить формат с официальной схемой API"
            else:
                diagnosis = "Символ U+FFFD не обнаружен; формат всё равно требует проверки"
                api_ready = "НЕ ПРОВЕРЕНО — формат и статус кода не подтверждены"

            output_rows.append({
                "№ задания": get(row, "№ задания") or "",
                "Стикер": get(row, "Стикер") or "",
                "КИЗ_оригинал_без_изменений": raw_text,
                "КИЗ_для_просмотра": visible_code(raw_text),
                "Тип операции": get(row, "Тип операции") or "",
                "Номер чека": get(row, "Номер чека") or "",
                "Номер фискального накопителя": get(row, "Номер фискального накопителя") or "",
                "Дата": get(row, "Дата") or "",
                "Диагностика": diagnosis,
                "Можно использовать для API": api_ready,
            })

        wb.close()
        wb = None

        save_path = filedialog.asksaveasfilename(
            title="Сохранить отчёт проверки КИЗ",
            initialdir=os.path.dirname(path),
            initialfile="wb_kiz_integrity_check.csv",
            defaultextension=".csv",
            filetypes=[("CSV UTF-8", "*.csv")],
        )
        if not save_path:
            return

        columns = [
            "№ задания", "Стикер", "КИЗ_оригинал_без_изменений", "КИЗ_для_просмотра",
            "Тип операции", "Номер чека", "Номер фискального накопителя", "Дата",
            "Диагностика", "Можно использовать для API",
        ]
        with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns, delimiter=";")
            writer.writeheader()
            writer.writerows(output_rows)

        unique_codes = len(code_counter)
        message = (
            f"Строк проверено: {total}\n"
            f"Строк без КИЗ: {empty}\n"
            f"Кодов с символом U+FFFD (�): {replacement_char}\n"
            f"Кодов с настоящим GS (0x1D): {actual_gs}\n"
            f"Повторных вхождений одинакового исходного значения: {duplicates}\n"
            f"Уникальных исходных значений КИЗ: {unique_codes}\n\n"
            "Исходные значения не изменялись. Символ � не заменялся на GS.\n"
            "Отчёт не проверяет статус кода в ГИС МТ и не отправляет документы.\n\n"
            f"Отчёт сохранён:\n{save_path}"
        )
        log("Честный ЗНАК: выполнена офлайн-проверка целостности КИЗ; исходные значения не менялись.")
        messagebox.showinfo("Проверка КИЗ завершена", message)

    except Exception as exc:
        try:
            if wb:
                wb.close()
        except Exception:
            pass
        messagebox.showerror("Проверка КИЗ", f"Не удалось проверить книгу:\n{exc}")


def audit_wb_kiz_workbook():
    """
    Офлайн-сверка листов «Сборочные задания» и «КИЗ».
    Ничего не отправляет в ГИС МТ и не делает вывод о юридическом факте продажи.
    """
    import collections
    path = filedialog.askopenfilename(
        title="Выберите Excel с листами «Сборочные задания» и «КИЗ»",
        filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
    )
    if not path:
        return

    try:
        import openpyxl
    except Exception:
        messagebox.showerror(
            "Проверка Excel",
            "Не найден openpyxl. Установите его командой:\n"
            f"{sys.executable} -m pip install openpyxl"
        )
        return

    def norm(value):
        if value is None:
            return ""
        # Excel может читать целочисленные номера как int или float.
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return re.sub(r"\s+", " ", str(value)).strip().casefold()

    def header_map(row):
        return {norm(value): i for i, value in enumerate(row) if value is not None}

    def cell(row, mapping, name):
        idx = mapping.get(norm(name))
        return row[idx] if idx is not None and idx < len(row) else None

    wb = None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "Сборочные задания" not in wb.sheetnames or "КИЗ" not in wb.sheetnames:
            raise ValueError(
                "В книге должны быть листы с точными названиями "
                "«Сборочные задания» и «КИЗ»."
            )

        tasks_ws = wb["Сборочные задания"]
        kiz_ws = wb["КИЗ"]
        task_iter = tasks_ws.iter_rows(values_only=True)
        kiz_iter = kiz_ws.iter_rows(values_only=True)
        task_headers = header_map(next(task_iter, ()))
        kiz_headers = header_map(next(kiz_iter, ()))

        required_tasks = ["№ задания", "Стикер", "Статус задания"]
        required_kiz = ["№ задания", "Стикер", "КИЗ", "Тип операции"]
        missing_tasks = [h for h in required_tasks if norm(h) not in task_headers]
        missing_kiz = [h for h in required_kiz if norm(h) not in kiz_headers]
        if missing_tasks or missing_kiz:
            raise ValueError(
                "Не найдены обязательные столбцы.\n"
                + (f"Лист заданий: {', '.join(missing_tasks)}\n" if missing_tasks else "")
                + (f"Лист КИЗ: {', '.join(missing_kiz)}" if missing_kiz else "")
            )

        task_rows = []
        kiz_by_pair = {}
        kiz_rows_count = 0
        kiz_blank_codes = 0

        for row in task_iter:
            task_id = cell(row, task_headers, "№ задания")
            sticker = cell(row, task_headers, "Стикер")
            status = str(cell(row, task_headers, "Статус задания") or "").strip()
            if task_id is None and sticker is None:
                continue
            task_rows.append({
                "task_id": str(task_id or "").strip(),
                "sticker": str(sticker or "").strip(),
                "status": status,
                "name": str(cell(row, task_headers, "Наименование") or "").strip(),
                "size": str(cell(row, task_headers, "Размер") or "").strip(),
                "color": str(cell(row, task_headers, "Цвет") or "").strip(),
                "barcode": str(cell(row, task_headers, "Баркод") or "").strip(),
            })

        for row in kiz_iter:
            task_id = cell(row, kiz_headers, "№ задания")
            sticker = cell(row, kiz_headers, "Стикер")
            kiz_code = str(cell(row, kiz_headers, "КИЗ") or "").strip()
            if task_id is None and sticker is None and not kiz_code:
                continue
            kiz_rows_count += 1
            if not kiz_code:
                kiz_blank_codes += 1
            pair = (norm(task_id), norm(sticker))
            kiz_by_pair.setdefault(pair, []).append({
                "kiz": kiz_code,
                "operation": str(cell(row, kiz_headers, "Тип операции") or "").strip(),
                "receipt": str(cell(row, kiz_headers, "Номер чека") or "").strip(),
                "fn": str(cell(row, kiz_headers, "Номер фискального накопителя") or "").strip(),
                "date": str(cell(row, kiz_headers, "Дата") or "").strip(),
            })

        detail_rows = []
        counts = collections.Counter()
        for task in task_rows:
            status_n = norm(task["status"])
            pair = (norm(task["task_id"]), norm(task["sticker"]))
            matches = kiz_by_pair.get(pair, [])
            if not matches:
                category = "НЕТ СВЯЗАННОГО КИЗ"
                reason = "Для задания не найдено совпадение по № задания и стикеру."
                counts[category] += 1
                detail_rows.append({**task, "kiz": "", "operation": "", "receipt": "", "fn": "", "date": "", "category": category, "reason": reason})
                continue

            for match in matches:
                operation_n = norm(match["operation"])
                if status_n == norm("Продано") and operation_n == norm("Продажа"):
                    if match["receipt"] and match["fn"] and match["date"]:
                        category = "ПРОДАЖА — ПРОВЕРИТЬ СТАТУС В ЧЗ"
                        reason = "В Excel есть тип операции «Продажа» и фискальные реквизиты; не отправлять повторно без проверки статуса в ГИС МТ."
                    else:
                        category = "ПРОДАЖА — НЕПОЛНЫЕ РЕКВИЗИТЫ"
                        reason = "Статус задания и тип операции указывают на продажу, но часть фискальных реквизитов отсутствует."
                elif status_n == norm("Продано") and operation_n == norm("Возврат"):
                    category = "КОНФЛИКТ: ПРОДАНО / ВОЗВРАТ"
                    reason = "Статус задания и тип операции расходятся; нужна ручная проверка."
                elif status_n == norm("Продано"):
                    category = "ПРОДАНО — ОПЕРАЦИЯ НЕ ЯСНА"
                    reason = "Не удалось однозначно определить операцию по данным Excel."
                elif operation_n == norm("Продажа"):
                    category = "ПРОДАЖА В КИЗ / ЗАДАНИЕ НЕ ПРОДАНО"
                    reason = "Статус задания не «Продано», но в листе КИЗ указан тип «Продажа»."
                elif operation_n == norm("Возврат"):
                    category = "ВОЗВРАТ — НЕ ОТПРАВЛЯТЬ АВТОМАТИЧЕСКИ"
                    reason = "В Excel указан возврат; фактическое состояние кода нужно сверить в ГИС МТ."
                else:
                    category = "РУЧНАЯ ПРОВЕРКА"
                    reason = "Статус задания или тип операции не дают однозначного результата."
                counts[category] += 1
                detail_rows.append({
                    **task,
                    "kiz": match["kiz"],
                    "operation": match["operation"],
                    "receipt": match["receipt"],
                    "fn": match["fn"],
                    "date": match["date"],
                    "category": category,
                    "reason": reason,
                })

        if wb:
            wb.close()
            wb = None

        report_path = filedialog.asksaveasfilename(
            title="Сохранить отчёт сверки",
            initialdir=os.path.dirname(path),
            initialfile="wb_kiz_offline_audit.csv",
            defaultextension=".csv",
            filetypes=[("CSV UTF-8", "*.csv")],
        )
        if not report_path:
            return

        import csv
        columns = [
            ("task_id", "№ задания"), ("sticker", "Стикер"), ("status", "Статус задания"),
            ("name", "Наименование"), ("size", "Размер"), ("color", "Цвет"),
            ("barcode", "Баркод"), ("kiz", "КИЗ"), ("operation", "Тип операции"),
            ("receipt", "Номер чека"), ("fn", "Номер фискального накопителя"),
            ("date", "Дата операции"), ("category", "Категория проверки"), ("reason", "Комментарий"),
        ]
        with open(report_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=[label for _, label in columns], delimiter=";")
            writer.writeheader()
            for item in detail_rows:
                writer.writerow({label: item.get(key, "") for key, label in columns})

        summary_lines = [
            f"Лист «Сборочные задания»: {len(task_rows)} строк",
            f"Лист «КИЗ»: {kiz_rows_count} строк",
            f"Строк КИЗ без кода: {kiz_blank_codes}",
            "",
            "Результаты сверки:",
        ]
        for category, count in counts.most_common():
            summary_lines.append(f"• {category}: {count}")
        summary_lines += [
            "",
            "Это офлайн-сверка Excel, не проверка статуса кода в ГИС МТ.",
            "Отчёт не отправляет документы и не подтверждает необходимость вывода из оборота.",
            f"Отчёт сохранён: {report_path}",
        ]
        log("API / Честный ЗНАК: завершена локальная сверка Excel без отправки документов.")
        messagebox.showinfo("Сверка WB + КИЗ", "\n".join(summary_lines))
    except Exception as exc:
        try:
            if wb:
                wb.close()
        except Exception:
            pass
        messagebox.showerror("Сверка WB + КИЗ", f"Не удалось проверить файл:\n{exc}")


def clear_chz_codes():
    chz_codes_text.delete("1.0", "end")
    chz_codes_count_var.set("Кодов: 0")

api_intro = tk.Label(
    api_frame,
    text="Защищённые настройки True API и подготовка кодов одежды для вывода из оборота",
    bg=PANEL, fg=WHITE, font=("Segoe UI", 15, "bold"), anchor="w"
)
api_intro.pack(fill="x", pady=(0, 6))
tk.Label(
    api_frame,
    text="Закрытый ключ остаётся на Рутокене. WB Loader получает одноразовый challenge True API, подписывает его через CryptoPro и получает токен. Отправка доступна только по одному уже подписанному документу, с отдельным подтверждением и журналом результата.",
    bg=PANEL, fg="#F0C674", wraplength=980, justify="left", anchor="w"
).pack(fill="x", pady=(0, 14))

api_settings_card = tk.Frame(api_frame, bg=PANEL_2, padx=14, pady=12, highlightbackground=BORDER, highlightthickness=1)
api_settings_card.pack(fill="x", pady=(0, 12))
tk.Label(api_settings_card, text="НАСТРОЙКИ API", bg=PANEL_2, fg=WHITE, font=("Segoe UI", 10, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
tk.Label(api_settings_card, text="Товарная группа", bg=PANEL_2, fg=GRAY).grid(row=1, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Label(api_settings_card, text="Одежда и товары лёгкой промышленности", bg=PANEL_2, fg=WHITE).grid(row=1, column=1, sticky="w", pady=5)
tk.Label(api_settings_card, text="Базовый адрес True API v3", bg=PANEL_2, fg=GRAY).grid(row=2, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Entry(api_settings_card, textvariable=chz_endpoint_var, bg=PANEL, fg=WHITE, insertbackground=WHITE, relief="flat", width=64).grid(row=2, column=1, sticky="ew", pady=5)
tk.Label(api_settings_card, text="Сертификат УКЭП в Windows / Рутокен", bg=PANEL_2, fg=GRAY).grid(row=3, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Entry(api_settings_card, textvariable=chz_cert_var, bg=PANEL, fg=WHITE, insertbackground=WHITE, relief="flat", width=64).grid(row=3, column=1, sticky="ew", pady=5)
tk.Button(api_settings_card, text="Выбрать из хранилища…", command=choose_chz_certificate_from_store).grid(row=3, column=2, padx=(8, 0), pady=5)
tk.Label(api_settings_card, text="ИНН участника (обязательно для LK_RECEIPT)", bg=PANEL_2, fg=GRAY).grid(row=4, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Entry(api_settings_card, textvariable=chz_inn_var, bg=PANEL, fg=WHITE, insertbackground=WHITE, relief="flat", width=24).grid(row=4, column=1, sticky="w", pady=5)
tk.Label(api_settings_card, text="ФИАС активного МОД (КПП для ИП не указывается)", bg=PANEL_2, fg=GRAY).grid(row=5, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Entry(api_settings_card, textvariable=chz_fias_id_var, bg=PANEL, fg=WHITE, insertbackground=WHITE, relief="flat", width=48).grid(row=5, column=1, sticky="w", pady=5)
tk.Label(api_settings_card, text="Старый X-API-KEY (если используется)", bg=PANEL_2, fg=GRAY).grid(row=6, column=0, sticky="w", padx=(0, 10), pady=5)
tk.Entry(api_settings_card, textvariable=chz_token_var, show="•", bg=PANEL, fg=WHITE, insertbackground=WHITE, relief="flat", width=64).grid(row=6, column=1, sticky="ew", pady=5)
tk.Button(api_settings_card, text="Сохранить токен защищённо", command=save_chz_token).grid(row=6, column=2, padx=(8, 0), pady=5)
tk.Label(api_settings_card, textvariable=chz_api_status_var, bg=PANEL_2, fg=GREEN, wraplength=700, justify="left").grid(row=7, column=1, sticky="w", pady=(2, 5))
tk.Button(api_settings_card, text="Удалить сохранённый токен", command=delete_chz_token).grid(row=7, column=2, padx=(8, 0), pady=5)
tk.Button(api_settings_card, text="Сохранить настройки", command=save_chz_api_settings).grid(row=8, column=1, sticky="w", pady=(8, 0))
tk.Button(api_settings_card, text="Проверить настройки", command=validate_chz_settings).grid(row=8, column=2, padx=(8, 0), pady=(8, 0))
api_settings_card.grid_columnconfigure(1, weight=1)
auth_buttons = tk.Frame(api_settings_card, bg=PANEL_2)
auth_buttons.grid(row=9, column=1, columnspan=2, sticky="ew", pady=(10, 0))
tk.Button(auth_buttons, text="Проверить подпись CryptoPro", command=test_chz_cryptopro_signing).pack(side="left", padx=(0, 8))
tk.Button(auth_buttons, text="Авторизоваться в True API через УКЭП", command=authenticate_chz_true_api).pack(side="left")

tk.Button(
    api_frame,
    text="Отправить ОДИН подписанный документ в Честный ЗНАК (тест)",
    command=lambda: _chz_submit_prepared_documents({}, api_frame),
    bg="#B42318", fg="white", activebackground="#912018",
    relief="flat", padx=14, pady=9,
).pack(anchor="w", pady=(0, 12))


def open_theme_creator():
    """Создаёт тематический WB Excel, сохраняя карточки по столбцу «Группа»."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import os, re
    try:
        import openpyxl
    except Exception as exc:
        messagebox.showerror("Создание тем", f"Для работы нужен openpyxl:\n{exc}")
        return

    # Форма размещается на отдельной странице «Создание тем» в боковом меню.
    win = tk.Frame(theme_frame, bg=PANEL, highlightthickness=1, highlightbackground="#34394A")
    win.pack(fill="both", expand=True, padx=0, pady=(0, 8))

    pad = {"padx": 10, "pady": 4}
    tk.Label(win, text="СОЗДАНИЕ ТЕМ ДЛЯ КАРТОЧЕК WB", font=("Segoe UI", 12, "bold"),
             bg=PANEL, fg=WHITE).pack(anchor="w", padx=12, pady=(10, 4))
    tk.Label(
        win,
        text="Выбери один из пяти типов товара и свежий Excel-шаблон WB. Каждое значение в первом столбце «Группа» останется отдельной карточкой. Все группы сохраняются, включая неполные последние группы.",
        justify="left", wraplength=1000, bg=PANEL, fg=GRAY
    ).pack(anchor="w", padx=12, pady=(0, 8))

    form = tk.Frame(win, bg=PANEL)
    form.pack(fill="x", padx=8)

    template_var = tk.StringVar()
    tk.Label(form, text="Шаблон Excel", width=22, anchor="w", bg=PANEL, fg=WHITE).grid(row=0, column=0, sticky="w", **pad)
    template_entry = tk.Entry(form, textvariable=template_var, width=58)
    template_entry.grid(row=0, column=1, sticky="ew", **pad)

    def browse_template():
        path = filedialog.askopenfilename(
            parent=win, title="Выбери шаблон Wildberries",
            filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")]
        )
        if path:
            template_var.set(path)

    tk.Button(form, text="Обзор…", command=browse_template).grid(row=0, column=2, **pad)

    product_types = {
        "Футболки": {"title": "Футболка", "sizes": 9, "rows_per_sku": 9, "rule": "30 вариантов: 15 белых + 15 чёрных, по 9 размеров"},
        "Трусы": {"title": "Трусы женские", "sizes": 3, "rows_per_sku": 3, "rule": "30 вариантов: 15 белых + 15 чёрных, по 3 размера"},
        "Мешки": {"title": "Мешок для обуви", "sizes": 0, "rows_per_sku": 1, "rule": "30 чёрных принтов, без размерного ряда"},
        "Термонаклейки": {"title": "Термонаклейка", "sizes": 0, "rows_per_sku": 1, "rule": "30 принтов, без размерного ряда"},
        "Шопперы": {"title": "Шоппер", "sizes": 0, "rows_per_sku": 1, "rule": "30 вариантов: 15 белых + 15 чёрных"},
    }
    product_type_var = tk.StringVar(value="Футболки")
    theme_var = tk.StringVar(value="Футурама")
    tk.Label(form, text="Тема / франшиза", width=22, anchor="w", bg=PANEL, fg=WHITE).grid(row=1, column=0, sticky="w", **pad)
    theme_entry = tk.Entry(form, textvariable=theme_var, width=58)
    theme_entry.grid(row=1, column=1, columnspan=2, sticky="ew", **pad)

    title_var = tk.StringVar(value="Футболка Футурама принт")
    tk.Label(form, text="Название (до 60 символов)", width=22, anchor="w", bg=PANEL, fg=WHITE).grid(row=2, column=0, sticky="w", **pad)
    title_entry = tk.Entry(form, textvariable=title_var, width=58)
    title_entry.grid(row=2, column=1, columnspan=2, sticky="ew", **pad)
    title_count = tk.Label(form, text=f"{len(title_var.get())}/60 символов", anchor="w", bg=PANEL, fg=GRAY)
    title_count.grid(row=3, column=1, sticky="w", padx=12, pady=(0, 4))

    # Local AI text generation via Ollama. No cloud API key is required.
    ai_frame = tk.LabelFrame(win, text="ИИ для текста (локально, через Ollama)", bg=PANEL, fg=WHITE,
                             padx=8, pady=6)
    ai_frame.pack(fill="x", padx=10, pady=(4, 8))
    ollama_url_var = tk.StringVar(value="http://localhost:11434")
    ollama_model_var = tk.StringVar(value="qwen2.5:3b")
    tk.Label(ai_frame, text="Адрес", bg=PANEL, fg=GRAY).grid(row=0, column=0, sticky="w", padx=4, pady=3)
    tk.Entry(ai_frame, textvariable=ollama_url_var, width=30).grid(row=0, column=1, sticky="ew", padx=4, pady=3)
    tk.Label(ai_frame, text="Модель", bg=PANEL, fg=GRAY).grid(row=0, column=2, sticky="w", padx=4, pady=3)
    tk.Entry(ai_frame, textvariable=ollama_model_var, width=18).grid(row=0, column=3, sticky="ew", padx=4, pady=3)
    ai_status = tk.Label(ai_frame, text="Не проверено. Установи Ollama и модель qwen2.5:3b.", bg=PANEL, fg="#FFC857")
    ai_status.grid(row=1, column=0, columnspan=4, sticky="w", padx=4, pady=3)
    ai_frame.grid_columnconfigure(1, weight=1)

    description_var = tk.StringVar()
    tk.Label(form, text="Описание товара", width=22, anchor="nw", bg=PANEL, fg=WHITE).grid(row=4, column=0, sticky="nw", **pad)
    description_box = tk.Text(form, height=7, wrap="word", bg="#202435", fg=WHITE, insertbackground=WHITE,
                              relief="flat", font=("Segoe UI", 9))
    description_box.grid(row=4, column=1, columnspan=2, sticky="ew", **pad)

    keywords_var = tk.StringVar()
    tk.Label(form, text="Ключевые слова", width=22, anchor="w", bg=PANEL, fg=WHITE).grid(row=5, column=0, sticky="w", **pad)
    tk.Entry(form, textvariable=keywords_var).grid(row=5, column=1, columnspan=2, sticky="ew", **pad)

    print_idea_var = tk.StringVar()
    tk.Label(form, text="Идея принта (для следующего этапа)", width=22, anchor="w", bg=PANEL, fg=WHITE).grid(row=6, column=0, sticky="w", **pad)
    tk.Entry(form, textvariable=print_idea_var).grid(row=6, column=1, columnspan=2, sticky="ew", **pad)

    def update_title_count(*_):
        title_count.configure(text=f"{len(title_var.get())}/60 символов")
    title_var.trace_add("write", update_title_count)

    def update_title(*_):
        cfg = product_types.get(product_type_var.get(), product_types["Футболки"])
        theme = theme_var.get().strip()
        title_var.set((cfg["title"] + " " + theme + " принт").strip() if theme else cfg["title"] + " принт")
    theme_var.trace_add("write", update_title)

    range_frame = tk.Frame(form, bg=PANEL)
    range_frame.grid(row=7, column=0, columnspan=3, sticky="ew", padx=12, pady=8)
    tk.Label(range_frame, text="Тип товара:", bg=PANEL, fg=WHITE).pack(side="left", padx=(0, 8))
    product_type_box = ttk.Combobox(
        range_frame, textvariable=product_type_var, values=list(product_types),
        state="readonly", width=18
    )
    product_type_box.pack(side="left", padx=(0, 10))
    product_rule_var = tk.StringVar(value=product_types[product_type_var.get()]["rule"])
    tk.Label(range_frame, textvariable=product_rule_var, bg=PANEL, fg=GRAY).pack(side="left", padx=4)

    group_summary_var = tk.StringVar(value="Группы Excel пока не проверены")
    group_summary_label = tk.Label(win, textvariable=group_summary_var, bg=PANEL, fg="#36D399",
                                   justify="left", wraplength=1000, anchor="w")
    group_summary_label.pack(fill="x", padx=14, pady=(0, 8))

    def refresh_product_type(*_):
        cfg = product_types.get(product_type_var.get(), product_types["Футболки"])
        product_rule_var.set(cfg["rule"])
        theme = theme_var.get().strip()
        title_var.set((cfg["title"] + " " + theme + " принт").strip() if theme else cfg["title"] + " принт")

    def refresh_group_summary(*_):
        path = template_var.get().strip()
        if not path or not os.path.isfile(path):
            group_summary_var.set("Выбери Excel-файл — программа прочитает столбец «Группа».")
            return
        try:
            check_book = openpyxl.load_workbook(path, read_only=True, data_only=True)
            if "Товары" not in check_book.sheetnames:
                raise ValueError("нет листа «Товары»")
            check_sheet = check_book["Товары"]
            group_counts = {}
            for row in check_sheet.iter_rows(min_row=5, max_col=2, values_only=True):
                group_value, article_value = row[0], row[1]
                if group_value is None or not article_value:
                    continue
                entry = group_counts.setdefault(str(group_value), {"rows": 0, "articles": set()})
                entry["rows"] += 1
                entry["articles"].add(str(article_value).strip())
            check_book.close()
            if not group_counts:
                group_summary_var.set("В столбце «Группа» не найдены заполненные строки.")
                return
            parts = [f"Группа {g}: {v['rows']} строк / {len(v['articles'])} артикулов"
                     for g, v in sorted(group_counts.items(), key=lambda x: (not x[0].isdigit(), int(x[0]) if x[0].isdigit() else x[0]))]
            group_summary_var.set("Найдены карточки: " + "  •  ".join(parts))
        except Exception as exc:
            group_summary_var.set("Не удалось прочитать группы: " + str(exc)[:180])

    product_type_var.trace_add("write", refresh_product_type)
    template_var.trace_add("write", refresh_group_summary)

    def ollama_request(endpoint, payload=None, timeout=20):
        import json
        import urllib.request
        base = ollama_url_var.get().strip().rstrip("/")
        if not base.startswith(("http://", "https://")):
            raise ValueError("Адрес Ollama должен начинаться с http:// или https://")
        req_data = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            base + endpoint, data=req_data,
            headers={"Content-Type": "application/json"} if req_data is not None else {},
            method="GET" if req_data is None else "POST"
        )
        with urllib.request.urlopen(req, timeout=timeout) as response:
            return json.loads(response.read().decode("utf-8"))

    def check_ollama():
        try:
            result = ollama_request("/api/tags", timeout=8)
            models = [m.get("name", "") for m in result.get("models", [])]
            chosen = ollama_model_var.get().strip()
            if not models:
                ai_status.configure(text="Ollama запущена, но модели не найдены. Выполни: ollama pull " + chosen, fg="#FFC857")
            elif chosen not in models and not any(m.split(":")[0] == chosen.split(":")[0] for m in models):
                ai_status.configure(text="Ollama доступна. Модель не найдена; выполни: ollama pull " + chosen, fg="#FFC857")
            else:
                ai_status.configure(text="Ollama подключена. Модели: " + ", ".join(models[:5]), fg="#36D399")
            return True
        except Exception as exc:
            ai_status.configure(text="Ollama недоступна: " + str(exc)[:180], fg="#FF6B6B")
            return False

    def generate_ai_text():
        theme = theme_var.get().strip()
        if not theme:
            messagebox.showwarning("ИИ для текста", "Сначала введи тему.", parent=win)
            return
        model = ollama_model_var.get().strip()
        if not model:
            messagebox.showwarning("ИИ для текста", "Укажи модель Ollama, например qwen2.5:3b.", parent=win)
            return
        ai_status.configure(text="Генерирую текст… это может занять некоторое время.", fg="#FFC857")
        win.update_idletasks()
        product_name = product_types.get(product_type_var.get(), product_types["Футболки"])["title"].lower()
        prompt = (
            "Ты помощник продавца на маркетплейсе. Ответь только валидным JSON без Markdown "
            "с ключами title, description, keywords, print_idea. Язык русский. "
            "Тема товара: " + theme + ". Тип товара: " + product_name + " с принтом. "
            "title: естественное название товара максимум 60 символов, без набора повторяющихся ключевых слов. "
            "description: уникальное читабельное описание на 700-1200 символов, описывай тему и стиль принта, "
            "не выдумывай состав ткани, плотность, страну производства, свойства печати, гарантию и другие факты, "
            "которых нет во входных данных. Не утверждай официальную лицензию/связь с правообладателем. "
            "keywords: 8-12 релевантных ключевых слов через запятую, без спама. "
            "print_idea: краткая идея изображения для принта, которую можно использовать как prompt для генератора. "
            "Не включай в ответ объяснения вне JSON."
        )
        try:
            result = ollama_request("/api/generate", {
                "model": model,
                "prompt": prompt,
                "stream": False,
                "format": "json",
                "options": {"temperature": 0.7}
            }, timeout=240)
            import json
            content = result.get("response", "")
            data = json.loads(content)
            generated_title = str(data.get("title", "")).strip()
            generated_description = str(data.get("description", "")).strip()
            generated_keywords = str(data.get("keywords", "")).strip()
            generated_idea = str(data.get("print_idea", "")).strip()
            if not generated_title or not generated_description:
                raise ValueError("Модель не вернула название или описание. Попробуй ещё раз.")
            if len(generated_title) > 60:
                # Prefer trimming at a word boundary and always enforce the 60-character limit.
                generated_title = generated_title[:60].rsplit(" ", 1)[0].rstrip(" ,.-")
            title_var.set(generated_title)
            description_box.delete("1.0", "end")
            description_box.insert("1.0", generated_description)
            keywords_var.set(generated_keywords)
            print_idea_var.set(generated_idea)
            ai_status.configure(text=f"Текст создан моделью {model}. Проверь его перед экспортом.", fg="#36D399")
        except Exception as exc:
            ai_status.configure(text="Не удалось сгенерировать текст.", fg="#FF6B6B")
            messagebox.showerror(
                "ИИ для текста",
                "Не удалось получить текст от Ollama. Убедись, что Ollama запущена и модель скачана.\n\n"
                "Для установки модели выполни в PowerShell:\nollama pull " + model + "\n\nОшибка: " + str(exc),
                parent=win
            )

    def image_api_request(method, endpoint, payload=None, timeout=30):
        import json
        import urllib.request
        base = image_api_url_var.get().strip().rstrip("/")
        if not base.startswith(("http://", "https://")):
            raise ValueError("Адрес генератора должен начинаться с http:// или https://")
        data = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            base + endpoint,
            data=data,
            headers={"Content-Type": "application/json"} if data is not None else {},
            method=method,
        )
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read()
        return json.loads(raw.decode("utf-8")) if raw else {}

    def check_image_generator():
        try:
            result = image_api_request("GET", "/sdapi/v1/options", None, timeout=10)
            checkpoint = result.get("sd_model_checkpoint", "(модель не указана)")
            image_status.configure(text="Генератор доступен. Модель: " + str(checkpoint), fg="#36D399")
            return True
        except Exception as exc:
            image_status.configure(
                text="Генератор недоступен. Нужен локальный WebUI/Forge API на " + image_api_url_var.get().strip() + " — " + str(exc)[:140],
                fg="#FF6B6B"
            )
            return False

    def generate_print_prompt_ai():
        theme = theme_var.get().strip()
        title = title_var.get().strip()
        if not theme:
            messagebox.showwarning("Генерация принта", "Сначала введи тему.", parent=win)
            return
        model = ollama_model_var.get().strip()
        image_status.configure(text="Генерирую prompt для принта…", fg="#FFC857")
        win.update_idletasks()
        prompt = (
            "Ты создаёшь prompt для генерации отдельного принта для товара типа " + product_type_var.get().lower() + ". "
            "Ответь только валидным JSON без Markdown с ключами prompt и negative_prompt. "
            "Язык ответа: английский для prompt и negative_prompt. "
            "Тема: " + theme + ". "
            "Название товара: " + title + ". "
            "Идея принта: " + print_idea_var.get().strip() + ". "
            "Нужен clean isolated graphic print design, centered composition, no mockup, "
            "no product photo, no person, no background scene, suitable for print file. "
            "Prompt должен описывать только рисунок. "
            "Negative prompt должен исключать mockup, product photo, model, watermark, text artifacts, frame, background."
        )
        try:
            result = ollama_request("/api/generate", {
                "model": model,
                "prompt": prompt,
                "stream": False,
                "format": "json",
                "options": {"temperature": 0.6}
            }, timeout=240)
            import json
            data = json.loads(result.get("response", ""))
            prompt_text = str(data.get("prompt", "")).strip()
            negative_text = str(data.get("negative_prompt", "")).strip()
            if not prompt_text:
                raise ValueError("Пустой prompt от модели.")
            prompt_box.delete("1.0", "end")
            prompt_box.insert("1.0", prompt_text)
            negative_box.delete("1.0", "end")
            negative_box.insert("1.0", negative_text or default_negative_prompt)
            image_status.configure(text="Prompt для принта создан. Проверь текст и запусти генерацию.", fg="#36D399")
        except Exception as exc:
            image_status.configure(text="Не удалось сгенерировать prompt.", fg="#FF6B6B")
            messagebox.showerror("Генерация принта", f"Не удалось получить prompt от Ollama:\n{exc}", parent=win)

    def generate_print_image():
        import os
        import base64
        import datetime
        prompt_text = prompt_box.get("1.0", "end-1c").strip()
        negative_text = negative_box.get("1.0", "end-1c").strip()
        if not prompt_text:
            messagebox.showwarning("Генерация принта", "Сначала создай или введи prompt для рисунка.", parent=win)
            return
        try:
            width = int(img_width_var.get())
            height = int(img_height_var.get())
            steps = int(img_steps_var.get())
            cfg = float(img_cfg_var.get())
        except Exception:
            messagebox.showwarning("Генерация принта", "Проверь параметры width / height / steps / CFG.", parent=win)
            return

        image_status.configure(text="Генерирую принт… подожди.", fg="#FFC857")
        win.update_idletasks()
        try:
            result = image_api_request("POST", "/sdapi/v1/txt2img", {
                "prompt": prompt_text,
                "negative_prompt": negative_text,
                "width": width,
                "height": height,
                "steps": steps,
                "cfg_scale": cfg,
                "sampler_name": "DPM++ 2M Karras",
                "batch_size": 1,
                "n_iter": 1,
            }, timeout=600)
            images = result.get("images", [])
            if not images:
                raise ValueError("Генератор не вернул изображение.")
            raw = base64.b64decode(images[0])
            out_dir = os.path.join(os.path.expanduser("~"), "WB_Loader_data", "generated_prints")
            os.makedirs(out_dir, exist_ok=True)
            safe_theme = re.sub(r"[^a-zA-Zа-яА-Я0-9_-]+", "_", theme_var.get().strip() or "print")
            filename = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_") + safe_theme[:40] + ".png"
            save_path = os.path.join(out_dir, filename)
            with open(save_path, "wb") as f:
                f.write(raw)
            generated_print_path_var.set(save_path)

            try:
                from PIL import Image, ImageTk
                from io import BytesIO
                image = Image.open(BytesIO(raw))
                image.thumbnail((320, 320))
                photo = ImageTk.PhotoImage(image)
                preview_label.configure(image=photo, text="")
                preview_label.image = photo
            except Exception:
                preview_label.configure(image="", text="Изображение создано.\nПредпросмотр Pillow недоступен.")

            image_status.configure(text="Принт создан и сохранён: " + save_path, fg="#36D399")
        except Exception as exc:
            image_status.configure(text="Ошибка генерации принта.", fg="#FF6B6B")
            messagebox.showerror(
                "Генерация принта",
                "Не удалось получить изображение от локального генератора.\n"
                "Проверь, что запущен WebUI/Forge/API по адресу:\n"
                + image_api_url_var.get().strip() + "\n\nОшибка:\n" + str(exc),
                parent=win
            )

    ai_buttons = tk.Frame(ai_frame, bg=PANEL)
    ai_buttons.grid(row=2, column=0, columnspan=4, sticky="w", padx=4, pady=(4, 0))
    tk.Button(ai_buttons, text="Проверить Ollama", command=check_ollama, bg=PANEL_3, fg=WHITE).pack(side="left", padx=(0, 6))
    tk.Button(ai_buttons, text="Сгенерировать текст ИИ", command=generate_ai_text, bg="#7C2DFF", fg="white").pack(side="left")
    form.grid_columnconfigure(1, weight=1)

    image_frame = tk.LabelFrame(win, text="Генерация принта (локально, через SD WebUI / Forge)", bg=PANEL, fg=WHITE,
                                padx=8, pady=6)
    image_frame.pack(fill="x", padx=10, pady=(4, 8))

    image_api_url_var = tk.StringVar(value="http://127.0.0.1:7860")
    img_width_var = tk.StringVar(value="768")
    img_height_var = tk.StringVar(value="768")
    img_steps_var = tk.StringVar(value="24")
    img_cfg_var = tk.StringVar(value="7")
    generated_print_path_var = tk.StringVar(value="")
    default_negative_prompt = "mockup, t-shirt, tshirt, shirt, person, model, mannequin, watermark, signature, frame, background scene, border, low quality, blurry, extra objects, text artifacts"

    tk.Label(image_frame, text="Адрес API", bg=PANEL, fg=GRAY).grid(row=0, column=0, sticky="w", padx=4, pady=3)
    tk.Entry(image_frame, textvariable=image_api_url_var, width=28).grid(row=0, column=1, sticky="ew", padx=4, pady=3)
    tk.Label(image_frame, text="Размер", bg=PANEL, fg=GRAY).grid(row=0, column=2, sticky="w", padx=4, pady=3)
    size_row = tk.Frame(image_frame, bg=PANEL)
    size_row.grid(row=0, column=3, sticky="w", padx=4, pady=3)
    tk.Entry(size_row, textvariable=img_width_var, width=6).pack(side="left")
    tk.Label(size_row, text="x", bg=PANEL, fg=GRAY).pack(side="left", padx=3)
    tk.Entry(size_row, textvariable=img_height_var, width=6).pack(side="left")
    tk.Label(image_frame, text="Steps", bg=PANEL, fg=GRAY).grid(row=0, column=4, sticky="w", padx=4, pady=3)
    tk.Entry(image_frame, textvariable=img_steps_var, width=6).grid(row=0, column=5, sticky="w", padx=4, pady=3)
    tk.Label(image_frame, text="CFG", bg=PANEL, fg=GRAY).grid(row=0, column=6, sticky="w", padx=4, pady=3)
    tk.Entry(image_frame, textvariable=img_cfg_var, width=6).grid(row=0, column=7, sticky="w", padx=4, pady=3)
    image_frame.grid_columnconfigure(1, weight=1)

    image_status = tk.Label(
        image_frame,
        text="Не проверено. Для рисунков нужен локальный Stable Diffusion WebUI / Forge с включённым API.",
        bg=PANEL, fg="#FFC857", justify="left", wraplength=1000
    )
    image_status.grid(row=1, column=0, columnspan=8, sticky="w", padx=4, pady=4)

    tk.Label(image_frame, text="Prompt принта", bg=PANEL, fg=WHITE, anchor="w").grid(row=2, column=0, sticky="nw", padx=4, pady=3)
    prompt_box = tk.Text(image_frame, height=6, wrap="word", bg="#202435", fg=WHITE, insertbackground=WHITE,
                         relief="flat", font=("Segoe UI", 9))
    prompt_box.grid(row=2, column=1, columnspan=7, sticky="ew", padx=4, pady=3)

    tk.Label(image_frame, text="Negative prompt", bg=PANEL, fg=WHITE, anchor="w").grid(row=3, column=0, sticky="nw", padx=4, pady=3)
    negative_box = tk.Text(image_frame, height=3, wrap="word", bg="#202435", fg=WHITE, insertbackground=WHITE,
                           relief="flat", font=("Segoe UI", 9))
    negative_box.grid(row=3, column=1, columnspan=7, sticky="ew", padx=4, pady=3)
    negative_box.insert("1.0", default_negative_prompt)

    img_buttons = tk.Frame(image_frame, bg=PANEL)
    img_buttons.grid(row=4, column=0, columnspan=8, sticky="w", padx=4, pady=6)
    tk.Button(img_buttons, text="Проверить генератор", command=check_image_generator, bg=PANEL_3, fg=WHITE).pack(side="left", padx=(0, 6))
    tk.Button(img_buttons, text="Создать prompt ИИ", command=generate_print_prompt_ai, bg=PANEL_3, fg=WHITE).pack(side="left", padx=(0, 6))
    tk.Button(img_buttons, text="Сгенерировать принт", command=generate_print_image, bg="#7C2DFF", fg="white").pack(side="left")

    preview_wrap = tk.Frame(image_frame, bg=PANEL)
    preview_wrap.grid(row=5, column=0, columnspan=8, sticky="ew", padx=4, pady=(4, 2))
    preview_label = tk.Label(preview_wrap, text="Предпросмотр принта появится здесь", width=42, height=12,
                             bg="#202435", fg=GRAY, relief="flat")
    preview_label.pack(side="left", padx=(0, 8))
    right_preview = tk.Frame(preview_wrap, bg=PANEL)
    right_preview.pack(side="left", fill="both", expand=True)
    tk.Label(right_preview, text="Файл PNG", bg=PANEL, fg=WHITE, anchor="w").pack(fill="x")
    tk.Entry(right_preview, textvariable=generated_print_path_var).pack(fill="x", pady=(4, 6))

    def choose_save_print_path():
        dest = filedialog.asksaveasfilename(
            title="Сохранить PNG принта",
            defaultextension=".png",
            filetypes=[("PNG", "*.png")],
            initialfile=(re.sub(r"[^a-zA-Zа-яА-Я0-9_-]+", "_", theme_var.get().strip() or "print")[:40] or "print") + ".png",
            parent=win
        )
        if not dest:
            return
        current = generated_print_path_var.get().strip()
        if current and os.path.isfile(current):
            import shutil
            shutil.copyfile(current, dest)
            generated_print_path_var.set(dest)
            image_status.configure(text="PNG сохранён в " + dest, fg="#36D399")
        else:
            generated_print_path_var.set(dest)
            image_status.configure(text="Путь сохранения выбран. Сначала сгенерируй изображение.", fg="#FFC857")

    tk.Button(right_preview, text="Сохранить PNG как…", command=choose_save_print_path, bg=PANEL_3, fg=WHITE).pack(anchor="w")

    tk.Label(
        win,
        text="Правило группировки: каждое значение в первом столбце «Группа» — отдельная карточка WB. Программа сохраняет все группы и все строки внутри них, не пересчитывает артикулы и не удаляет неполные группы. Название и описание обновляются; фотографии, характеристики, размеры, цвета и остальные поля берутся из исходного шаблона.",
        fg="#FFC857", bg=PANEL, justify="left", wraplength=1000
    ).pack(anchor="w", padx=12, pady=(8, 10))

    def generate():
        template = template_var.get().strip()
        theme = theme_var.get().strip()
        title = title_var.get().strip()
        product_type = product_type_var.get().strip()
        cfg = product_types.get(product_type)
        if not cfg:
            messagebox.showwarning("Создание тем", "Выбери тип товара.", parent=win)
            return
        if not template or not os.path.isfile(template):
            messagebox.showwarning("Создание тем", "Выбери файл шаблона Excel.", parent=win)
            return
        if not theme:
            messagebox.showwarning("Создание тем", "Введи тему.", parent=win)
            return
        if not title:
            messagebox.showwarning("Создание тем", "Название не может быть пустым.", parent=win)
            return
        if len(title) > 60:
            messagebox.showerror("Создание тем", f"Название содержит {len(title)} символов. Максимум — 60.", parent=win)
            return

        try:
            book = openpyxl.load_workbook(template)
            if "Товары" not in book.sheetnames:
                raise ValueError("В шаблоне не найден лист «Товары».")
            sheet = book["Товары"]
            header_row, data_start = 3, 5
            headers = {}
            for col in range(1, sheet.max_column + 1):
                value = sheet.cell(header_row, col).value
                if value is not None:
                    headers[str(value).strip().casefold()] = col
            group_col = headers.get("группа", 1)
            article_col = headers.get("артикул продавца", 2)
            title_col = headers.get("наименование", 4)
            description_col = headers.get("описание", 7)
            color_col = next((col for name, col in headers.items() if name == "цвет"), None)
            size_col = next((col for name, col in headers.items() if name in ("размер", "рос. размер")), None)

            rows_by_group = {}
            all_data_rows = []
            for row_idx in range(data_start, sheet.max_row + 1):
                group_value = sheet.cell(row_idx, group_col).value
                article_value = sheet.cell(row_idx, article_col).value
                if group_value is None and not article_value:
                    continue
                if group_value is None or not article_value:
                    raise ValueError(f"Строка {row_idx}: заполнены не все обязательные поля «Группа» и «Артикул продавца».")
                group_key = str(group_value).strip()
                article = str(article_value).strip()
                if not group_key:
                    raise ValueError(f"Строка {row_idx}: пустой номер группы.")
                rows_by_group.setdefault(group_key, []).append((row_idx, article))
                all_data_rows.append(row_idx)

            if not rows_by_group:
                raise ValueError("В шаблоне нет товарных строк со значениями в столбцах «Группа» и «Артикул продавца».")

            group_report = []
            total_articles = 0
            total_rows = 0
            for group_key, group_rows in rows_by_group.items():
                article_rows = {}
                for row_idx, article in group_rows:
                    article_rows.setdefault(article, []).append(row_idx)
                unique_articles = list(article_rows)
                suffixes = {}
                for article in unique_articles:
                    match = re.search(r"/(BL|WH)$", article, re.IGNORECASE)
                    suffix = match.group(1).upper() if match else "NONE"
                    suffixes.setdefault(suffix, 0)
                    suffixes[suffix] += 1
                if len(unique_articles) > 30:
                    raise ValueError(f"Группа {group_key}: найдено {len(unique_articles)} артикулов, больше лимита 30.")

                rows_per_sku = cfg["rows_per_sku"]
                bad_counts = {a: len(rs) for a, rs in article_rows.items() if len(rs) != rows_per_sku}
                if bad_counts:
                    sample = ", ".join(f"{a}: {n} строк" for a, n in list(bad_counts.items())[:5])
                    raise ValueError(f"Группа {group_key}: для типа «{product_type}» ожидается {rows_per_sku} строк(и) на артикул. Несовпадения: {sample}.")

                if product_type in ("Футболки", "Трусы", "Шопперы"):
                    if suffixes.get("BL", 0) + suffixes.get("WH", 0) != len(unique_articles):
                        raise ValueError(f"Группа {group_key}: у {product_type.lower()} артикулы должны оканчиваться на /BL или /WH.")
                    if abs(suffixes.get("BL", 0) - suffixes.get("WH", 0)) > 1:
                        raise ValueError(f"Группа {group_key}: слишком большой перекос цветов — /BL: {suffixes.get('BL', 0)}, /WH: {suffixes.get('WH', 0)}.")
                elif product_type == "Мешки":
                    if suffixes.get("BL", 0) != len(unique_articles):
                        raise ValueError(f"Группа {group_key}: у мешков все артикулы должны иметь суффикс /BL.")
                elif product_type == "Термонаклейки":
                    if any(s != "NONE" for s in suffixes):
                        raise ValueError(f"Группа {group_key}: у термонаклеек ожидаются артикулы без суффикса цвета /BL или /WH.")

                if cfg["sizes"] and size_col:
                    for article, article_row_indices in article_rows.items():
                        sizes = [str(sheet.cell(r, size_col).value).strip() for r in article_row_indices
                                 if sheet.cell(r, size_col).value not in (None, "")]
                        if len(set(sizes)) != cfg["sizes"]:
                            raise ValueError(f"Группа {group_key}, артикул {article}: ожидалось {cfg['sizes']} разных размеров, найдено {len(set(sizes))}.")

                total_articles += len(unique_articles)
                total_rows += len(group_rows)
                group_report.append(f"{group_key}: {len(unique_articles)} артикулов / {len(group_rows)} строк")

            description = description_box.get("1.0", "end-1c").strip()
            if not description:
                raise ValueError("Поле «Описание товара» пустое. Введи описание вручную или сгенерируй его через ИИ.")

            # Apply text only to actual data rows. Preserve the Group column and every row.
            for row_idx in all_data_rows:
                sheet.cell(row_idx, title_col).value = title
                sheet.cell(row_idx, description_col).value = description
                if color_col:
                    article = str(sheet.cell(row_idx, article_col).value or "").strip()
                    match = re.search(r"/(BL|WH)$", article, re.IGNORECASE)
                    if match:
                        sheet.cell(row_idx, color_col).value = "белый" if match.group(1).upper() == "WH" else "черный"

            groups_count = len(rows_by_group)
            safe_theme = re.sub(r'[<>:"/\\|?*]', "_", theme)
            default_name = f"WB_{product_type}_{safe_theme}_{groups_count}_карточек.xlsx"
            destination = filedialog.asksaveasfilename(
                parent=root, title="Сохранить готовый шаблон",
                initialfile=default_name, defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")]
            )
            if not destination:
                return
            book.save(destination)
            messagebox.showinfo(
                "Создание тем",
                f"Файл создан.\n\nТип товара: {product_type}\nТема: {theme}\n"
                f"Название: {title} ({len(title)} символов)\nКарточек по столбцу «Группа»: {groups_count}\n"
                f"Уникальных артикулов: {total_articles}\nСтрок товаров сохранено: {total_rows}\n"
                f"Описание заполнено: да\nPNG принта: " + (generated_print_path_var.get().strip() or "не создан") + "\n\n"
                + "\n".join(group_report[:30]) + f"\n\n{destination}",
                parent=root
            )
        except Exception as exc:
            messagebox.showerror("Создание тем", f"Не удалось создать файл:\n{exc}", parent=root)

    buttons = tk.Frame(win, bg=PANEL)
    buttons.pack(fill="x", padx=12, pady=(0, 10))
    tk.Button(buttons, text="Создать Excel", command=generate, bg="#7C2DFF", fg="white", padx=18, pady=6).pack(side="right")




open_theme_creator()


tk.Label(
    api_frame, text="ОБРАБОТКА ПРОДАЖ WB И ПРОВЕРКА КИЗ",
    bg=PANEL, fg=WHITE, font=("Segoe UI", 11, "bold")
).pack(anchor="w", pady=(4, 8))

tk.Label(
    api_frame,
    text="Импорт Excel, сверка заданий и стикеров, проверка статусов КИЗ через True API, "
         "цветовая сортировка и подготовка документов выполняются в одном рабочем экране WB.",
    bg=PANEL, fg=GRAY, wraplength=950, justify="left"
).pack(anchor="w", pady=(0, 8))

tk.Button(
    api_frame, text="Открыть рабочий экран WB",
    command=open_wb_processing_dashboard,
    bg=PURPLE, fg=WHITE, activebackground=PURPLE_HOVER,
    activeforeground=WHITE, padx=16, pady=9, relief="flat"
).pack(anchor="w", pady=(0, 8))


def _wb_layout_wb_toolbar_grid(frame, columns=3):
    """Use the shared responsive button grid for the WB toolbar."""
    _wb_make_responsive_button_flow(
        frame,
        min_cell_width=235,
        horizontal_padding=8,
        max_columns=columns,
    )


def _wb_make_responsive_button_flow(
    frame,
    min_cell_width=300,
    horizontal_padding=8,
    max_columns=3,
):
    """Responsive toolbar: measure the real visible workspace and never hide buttons."""
    buttons = [
        widget for widget in frame.winfo_children()
        if isinstance(widget, tk.Button)
    ]
    if not buttons:
        return

    state = {
        "columns": None,
        "width": None,
        "busy": False,
        "fallback": False,
    }

    def reflow(_event=None):
        if state["busy"]:
            return
        try:
            if not frame.winfo_exists():
                return
            actual_width = frame.winfo_width()
            # Do not lay out controls against Tk's temporary 1px pre-map width.
            if actual_width <= 1:
                frame.after(120, reflow)
                return

            available = max(280, actual_width)
            min_width = max(260, int(min_cell_width))
            columns = max(
                1,
                min(len(buttons), max(1, int(max_columns)), available // min_width),
            )
            cell_width = max(220, (available // columns) - horizontal_padding * 2)

            if (
                state["columns"] == columns
                and state["width"] == available
                and not state["fallback"]
            ):
                return

            state["busy"] = True

            # Remove the previous geometry manager before applying the new grid.
            for button in buttons:
                try:
                    button.pack_forget()
                except Exception:
                    pass
                try:
                    button.grid_forget()
                except Exception:
                    pass

            for column in range(len(buttons)):
                frame.grid_columnconfigure(
                    column,
                    weight=1 if column < columns else 0,
                    uniform="wb_button_flow",
                )

            try:
                for index, button in enumerate(buttons):
                    button.configure(
                        width=28,
                        height=2,
                        wraplength=max(180, cell_width - 24),
                        anchor="center",
                        justify="center",
                        font=("Segoe UI", 9, "bold"),
                        padx=10,
                        pady=7,
                    )
                    button.grid(
                        row=index // columns,
                        column=index % columns,
                        sticky="nsew",
                        padx=horizontal_padding,
                        pady=4,
                        ipadx=4,
                        ipady=3,
                    )
                state["fallback"] = False
            except Exception as grid_error:
                # Fail safe: if Tk refuses grid on this toolbar, show every
                # button in a readable vertical list instead of leaving a blank area.
                for button in buttons:
                    try:
                        button.grid_forget()
                        button.pack_forget()
                        button.configure(
                            width=28,
                            height=2,
                            wraplength=max(180, available - 48),
                            anchor="center",
                            justify="center",
                            font=("Segoe UI", 9, "bold"),
                        )
                        button.pack(fill="x", padx=horizontal_padding, pady=4)
                    except Exception:
                        pass
                state["fallback"] = True
                try:
                    log(f"WB toolbar: включён вертикальный резервный режим · {grid_error}")
                except Exception:
                    pass

            state["columns"] = columns
            state["width"] = available
        except Exception as layout_error:
            try:
                log(f"WB toolbar: ошибка адаптивной раскладки · {layout_error}")
            except Exception:
                pass
        finally:
            state["busy"] = False

    # Store a callback so opening this section can force a fresh measurement.
    try:
        frame._wb_responsive_reflow = reflow
    except Exception:
        pass

    frame.bind("<Configure>", reflow, add="+")
    # The toolbar is often constructed while its section is hidden. Re-measure
    # after the section has been opened and the right drawer has taken its width.
    try:
        frame.after_idle(reflow)
        frame.after(180, reflow)
        frame.after(650, reflow)
    except Exception:
        reflow()


def _wb_apply_responsive_button_grids(section_frame):
    """Apply the shared responsive grid to every pure button group in a page."""
    visited = set()

    def visit(parent):
        try:
            if parent is None or not parent.winfo_exists():
                return
            marker = str(parent)
            if marker in visited:
                return
            visited.add(marker)

            children = list(parent.winfo_children())
            managed_children = []
            for child in children:
                try:
                    if child.winfo_manager():
                        managed_children.append(child)
                except Exception:
                    managed_children.append(child)

            if not getattr(parent, "_wb_keep_pack_layout", False):
                buttons = [
                    child for child in managed_children
                    if isinstance(child, tk.Button)
                ]
                if len(buttons) >= 2 and len(buttons) == len(managed_children):
                    callback = getattr(parent, "_wb_responsive_reflow", None)
                    if callable(callback):
                        callback()
                    else:
                        _wb_make_responsive_button_flow(
                            parent,
                            min_cell_width=235,
                            horizontal_padding=8,
                            max_columns=3,
                        )

            for child in children:
                try:
                    if child.winfo_children():
                        visit(child)
                except Exception:
                    continue
        except Exception as exc:
            try:
                log(f"WB Loader: ошибка адаптивной сетки кнопок · {exc}")
            except Exception:
                pass

    visit(section_frame)


def _wb_reflow_active_section():
    """Recalculate all button grids after the slide-out status panel changes width."""
    try:
        active = _wb_active_section_frame
        if active is not None and active.winfo_exists():
            _wb_apply_responsive_button_grids(active)
    except Exception:
        pass



def _wb_fit_button_to_parent(button, parent, side_padding=28):
    """Make a single wide action button fill its card and wrap its caption on resize."""
    try:
        button.configure(width=0, anchor="center", justify="center")
    except Exception:
        pass

    def fit(_event=None):
        try:
            width = max(180, parent.winfo_width() - side_padding)
            button.configure(wraplength=max(140, width - 28))
        except Exception:
            pass

    parent.bind("<Configure>", fit, add="+")
    try:
        parent.after_idle(fit)
    except Exception:
        fit()


# ===== PRINTS =====
tk.Label(
    print_frame,
    text="Сбор принтов по PDF",
    bg=PANEL,
    fg=WHITE,
    font=("Segoe UI", 16, "bold"),
).pack(anchor="w", pady=(0, 4))

tk.Label(
    print_frame,
    text="Выберите PDF, каталог исходных принтов и папку назначения.",
    bg=PANEL,
    fg=GRAY,
).pack(anchor="w", pady=(0, 16))

pdf_card = tk.Frame(print_frame, bg=PANEL_2, highlightbackground=BORDER, highlightthickness=1)
pdf_card.pack(fill="x", pady=(0, 10))

pdf_download_button = tk.Button(
    pdf_card,
    text="⬇  СКАЧАТЬ PDF ЛИСТ ПОДБОРА ИЗ WB",
    width=0,
    command=download_print_picking_list_pdf,
    bg=PURPLE,
    fg=WHITE,
    activebackground=PURPLE_HOVER,
    activeforeground=WHITE,
    relief="flat",
).pack(fill="x", padx=14, pady=(10, 10))

tk.Label(pdf_card, text="Или выберите PDF вручную:", bg=PANEL_2, fg=GRAY).pack(anchor="w", padx=14, pady=(4, 3))

pdf_upload_button = tk.Button(
    pdf_card,
    text="📄  ЗАГРУЗИТЬ PDF (можно выбрать несколько)",
    width=0,
    command=choose_print_pdf,
).pack(fill="x", padx=14, pady=(4, 8))

_wb_fit_button_to_parent(pdf_download_button, pdf_card, side_padding=56)
_wb_fit_button_to_parent(pdf_upload_button, pdf_card, side_padding=56)

print_pdf_status = tk.Label(pdf_card, text="Файл: не выбран", justify="left", wraplength=650, bg=PANEL_2, fg=WHITE)
print_pdf_status.pack(fill="x", padx=14, pady=(0, 12), anchor="w")

source_card = tk.Frame(print_frame, bg=PANEL_2, highlightbackground=BORDER, highlightthickness=1)
source_card.pack(fill="x", pady=10)

print_source_label = tk.Label(source_card, text=f"Исходные принты\n{PRINT_SOURCE_DIR}", justify="left", wraplength=650, bg=PANEL_2, fg=WHITE)
print_source_label.pack(fill="x", padx=14, pady=(10, 5), anchor="w")

source_dir_button = tk.Button(source_card, text="📁  ВЫБРАТЬ ПАПКУ С ПРИНТАМИ", width=0, command=choose_print_source_dir)
source_dir_button.pack(fill="x", padx=14, pady=(0, 12))
_wb_fit_button_to_parent(source_dir_button, source_card, side_padding=56)

dest_card = tk.Frame(print_frame, bg=PANEL_2, highlightbackground=BORDER, highlightthickness=1)
dest_card.pack(fill="x", pady=10)

print_dest_label = tk.Label(dest_card, text=f"Папка результата\n{PRINT_DEST_DIR}", justify="left", wraplength=650, bg=PANEL_2, fg=WHITE)
print_dest_label.pack(fill="x", padx=14, pady=(10, 5), anchor="w")

dest_dir_button = tk.Button(dest_card, text="📂  ВЫБРАТЬ ПАПКУ НАЗНАЧЕНИЯ", width=0, command=choose_print_dest_dir)
dest_dir_button.pack(fill="x", padx=14, pady=(0, 12))
_wb_fit_button_to_parent(dest_dir_button, dest_card, side_padding=56)

actions = tk.Frame(print_frame, bg=PANEL)
actions.pack(fill="x", pady=(14, 4))

tk.Button(actions, text="🖼  СОБРАТЬ ПРИНТЫ", width=0, command=collect_prints).pack(side="left", padx=(0, 8))
tk.Button(actions, text="🎨  PHOTOSHOP — СПОТЫ", width=0, command=start_photoshop_print_processing).pack(side="left", padx=8)

photoshop_pause_btn = tk.Button(actions, text="⏸  ПАУЗА PHOTOSHOP", width=0, command=toggle_photoshop_pause)
photoshop_pause_btn.pack(side="left", padx=8)
_wb_make_responsive_button_flow(actions, min_cell_width=220)

print_pdf_info = tk.Label(print_frame, text="Загрузите PDF и нажмите «СОБРАТЬ ПРИНТЫ».", justify="left", wraplength=650, bg=PANEL, fg=GRAY)
print_pdf_info.pack(pady=10, anchor="w")



########################################################################################
# BEGIN SOURCE: 07_chain.py
########################################################################################

# Автоцепочка FU/SHO/SB/WP, Excel и поставки
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

# ===== BUILD AUTO CHAIN =====
build_chain_enabled = False
build_chain_running = False
BUILD_AUTO_PREFIXES = ("FU-", "SHO-", "SB-", "WP-")

LIST_PODBORA_COPY_DEST_DIR = r"C:\Users\MalginHefner\Desktop\для работы\товары"


def _copy_list_podbora_to_products():
    """Копирует готовый List_podbora.xlsx в папку «для работы\товары».

    Вызывается один раз после полного завершения автоцепочки, чтобы в копии
    уже были накоплены данные FU-, SHO-, SB- и WP-. Существующий файл
    назначения заменяется свежей версией.
    """
    source = os.path.join(BASE_DIR, "List_podbora.xlsx")
    if not os.path.isfile(source):
        log("⚡ Excel: List_podbora.xlsx не найден для копирования ❌")
        return False

    try:
        os.makedirs(LIST_PODBORA_COPY_DEST_DIR, exist_ok=True)
        destination = os.path.join(LIST_PODBORA_COPY_DEST_DIR, "List_podbora.xlsx")
        shutil.copy2(source, destination)
        log(f"⚡ Excel: List_podbora.xlsx скопирован ✅ → {destination}")
        return True
    except PermissionError:
        log("⚡ Excel: не удалось скопировать List_podbora.xlsx — закройте файл в папке «товары» ❌")
        return False
    except Exception as e:
        log("⚡ Excel: ошибка копирования List_podbora.xlsx — " + str(e))
        return False


def _reset_list_podbora():
    """Очищает данные ТОЛЬКО текущего ИП один раз перед запуском всей автоцепочки.

    Второй ИП в List_podbora.xlsx вообще не трогаем. Оформление, заголовки,
    размеры и структура таблицы сохраняются.
    """
    if not OPENPYXL_AVAILABLE:
        log("⚡ Excel: openpyxl не установлен ❌")
        return False

    # Сначала определяем, под каким ИП сейчас открыт WB.
    # Если определить ИП не удалось — Excel НЕ трогаем, чтобы ничего лишнего не удалить.
    target, ip_name = detect_wb_ip()
    if target not in ("Митрофанова", "Мальгин"):
        log("⚡ Excel: не удалось определить текущий ИП — файл НЕ изменён ❌")
        return False

    excel_path = os.path.join(BASE_DIR, "List_podbora.xlsx")
    if not os.path.exists(excel_path):
        alt = os.path.join(BASE_DIR, "List_podbora_READY_FULL_SIZES.xlsx")
        if os.path.exists(alt):
            shutil.copy2(alt, excel_path)
        else:
            log("⚡ Excel: List_podbora.xlsx не найден рядом с программой ❌")
            return False

    try:
        from openpyxl import load_workbook

        wb = load_workbook(excel_path)
        ws = wb.active
        data_cells = set()

        if target == "Митрофанова":
            # Левая таблица — очищаем только её.
            # FU-
            for row in (5, 6):
                for col in range(2, 11):   # B:J
                    data_cells.add((row, col))
            # SHO-, SB-
            for addr in ("B10", "D10", "F10"):
                data_cells.add((ws[addr].row, ws[addr].column))
            # WP-
            for row in (14, 15):
                for addr in ("D13", "F13", "H13"):
                    data_cells.add((row, ws[addr].column))

        else:  # Мальгин
            # Правая таблица — очищаем только её.
            # FU-
            for row in (5, 6):
                for col in range(13, 22):  # M:U
                    data_cells.add((row, col))
            # SHO-, SB-
            for addr in ("M10", "O10", "Q10"):
                data_cells.add((ws[addr].row, ws[addr].column))
            # WP-
            for row in (14, 15):
                for addr in ("O13", "Q13", "S13"):
                    data_cells.add((row, ws[addr].column))

        for row, col in data_cells:
            ws.cell(row=row, column=col).value = None

        # Один сброс в самом начале цепочки.
        temp_path = excel_path + ".new"
        wb.save(temp_path)
        wb.close()
        os.replace(temp_path, excel_path)
        log(f"⚡ Excel: очищена только таблица {ip_name} ✅ Второй ИП сохранён")
        return True

    except PermissionError:
        log("⚡ Excel: закройте List_podbora.xlsx в Excel и повторите ❌")
        return False
    except Exception as e:
        log("⚡ Excel: ошибка подготовки List_podbora.xlsx — " + str(e))
        try:
            temp_path = excel_path + ".new"
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except Exception:
            pass
        return False

def _set_build_search_text(value):
    """Безопасно меняет поле поиска из рабочего потока цепочки."""
    done = threading.Event()

    def apply_value():
        try:
            build_search_var.set(value)
        finally:
            done.set()

    try:
        root.after(0, apply_value)
        done.wait(2.0)
    except Exception:
        try:
            build_search_var.set(value)
        except Exception:
            pass


def _set_build_chain_button():
    """Обновляет внешний вид кнопки автoцепочки в главном Tk-потоке."""
    try:
        if build_chain_enabled:
            build_chain_btn.config(
                text="⚡ ЦЕПОЧКА: FU → SHO → SB → WP — ОСТАНОВИТЬ",
                bg=GREEN,
                activebackground=GREEN,
            )
        else:
            build_chain_btn.config(
                text="⚡ ЦЕПОЧКА: FU → SHO → SB → WP — ЗАПУСТИТЬ",
                bg=PURPLE,
                activebackground=PURPLE_HOVER,
            )
    except Exception:
        pass


def _run_chain_for_prefix(prefix):
    """Выполняет шаги 1 → 2 → 3 → 4 для одного префикса."""
    global build_found_ids

    _set_build_search_text(prefix)
    build_found_ids = []
    log(f"⚡ [{prefix}] начинаем 1 → 2 → 3 → 4")

    if not build_chain_enabled:
        return False

    log(f"⚡ [{prefix}] Шаг 1/4: найти и выделить")
    build_find_and_highlight()
    if not build_chain_enabled:
        return False

    if not build_found_ids:
        log(f"⚡ [{prefix}] ничего не найдено — переходим к следующему префиксу")
        return True
    time.sleep(0.5)

    if not build_chain_enabled:
        return False
    log(f"⚡ [{prefix}] Шаг 2/4: поставить галочки")
    build_select_checkboxes()
    if not build_chain_enabled:
        return False
    time.sleep(0.5)

    if not build_chain_enabled:
        return False
    log(f"⚡ [{prefix}] Шаг 3/4: собрать размеры и цвета")
    build_export_variants()
    if not build_chain_enabled:
        return False
    time.sleep(0.7)

    if not build_chain_enabled:
        return False
    log(f"⚡ [{prefix}] Шаг 4/4: переместить в поставку {prefix}")
    move_to_existing_supply()
    time.sleep(0.8)

    log(f"⚡ [{prefix}] готово ✅")
    return True


def _build_chain_worker():
    """Один запуск: чистый Excel, затем FU- → SHO- → SB- → WP-, для каждого 1→2→3→4."""
    global build_chain_enabled, build_chain_running
    try:
        log("⚡ Автоцепочка запущена: FU- → SHO- → SB- → WP-")

        # Чистим таблицу ОДИН раз перед всей серией, чтобы результаты четырёх групп накопились в ней.
        if not _reset_list_podbora():
            log("⚡ Цепочка остановлена: не удалось подготовить чистый List_podbora.xlsx ❌")
            return

        for prefix in BUILD_AUTO_PREFIXES:
            if not build_chain_enabled:
                log("⚡ Цепочка остановлена пользователем")
                return
            if not _run_chain_for_prefix(prefix):
                return

        if build_chain_enabled:
            log("⚡ FU- → SHO- → SB- → WP- полностью завершены ✅")
            # После того как весь лист подбора заполнен, кладём свежую копию
            # в рабочую папку с товарами. Копируем один раз, в самом конце.
            _copy_list_podbora_to_products()

    except Exception as e:
        log("⚡ Ошибка цепочки: " + str(e))
    finally:
        build_chain_enabled = False
        build_chain_running = False
        try:
            root.after(0, _set_build_chain_button)
        except Exception:
            pass


def toggle_build_chain():
    """Запускает/останавливает автоматическую обработку FU-, SHO-, SB-, WP-."""
    global build_chain_enabled, build_chain_running

    # Если цепочка уже работает — кнопка служит STOP.
    if build_chain_running:
        build_chain_enabled = False
        log("⚡ Остановка цепочки запрошена — остановится перед следующим шагом")
        _set_build_chain_button()
        return

    # Поле поиска теперь для автoцепочки заполнять не нужно: префиксы идут автоматически.
    build_chain_enabled = True
    build_chain_running = True
    _set_build_chain_button()
    threading.Thread(target=_build_chain_worker, daemon=True).start()


def open_supplies_page():
    """Открывает поставки в уже запущенном Chrome WB Loader через CDP."""
    url = "https://seller.wildberries.ru/marketplace-orders-fbs/on-assembly"

    def worker():
        try:
            import asyncio

            async def run():
                async with async_playwright() as p:
                    browser = await p.chromium.connect_over_cdp(CHROME_URL)
                    page = None
                    for ctx in browser.contexts:
                        for pg in ctx.pages:
                            if "seller.wildberries.ru" in pg.url:
                                page = pg
                                break
                        if page:
                            break
                    if page is None:
                        log("Поставки: окно WB Loader не найдено ❌")
                        return
                    await page.goto(url)
                    await page.wait_for_timeout(3000)

                    # Открываем поставку New/NEW/new без учёта регистра.
                    opened = await page.evaluate("""
                    () => {
                        const nodes = Array.from(document.querySelectorAll("*"))
                            .filter(el => {
                                const text = (el.innerText || el.textContent || "").trim().toUpperCase();
                                return el.children.length === 0 && text === "NEW";
                            });
                        if (!nodes.length) return false;
                        const el = nodes[0];
                        el.scrollIntoView({block: "center"});
                        el.click();
                        return true;
                    }
                    """)
                    if opened:
                        log("Поставки: поставка New открыта ✅")
                    else:
                        log("Поставки: поставка New не найдена ❌")
                    log("Поставки: открыты в рабочем браузере WB ✅")

            asyncio.run(run())
        except Exception as e:
            log("Поставки: ошибка открытия — " + str(e))

    threading.Thread(target=worker, daemon=True).start()



########################################################################################
# BEGIN SOURCE: 08_ui_controls.py
########################################################################################

# Интерфейс сборки, фото, цен, STOCK и запуск приложения
# Выполняется WB_Loader.py в общем namespace для полной совместимости с v18.

# ===== BUILD UI =====
build_search_var = tk.StringVar()
build_target_var = tk.StringVar(value="")

# ИП определяется автоматически со страницы WB

tk.Label(
    build_frame,
    text="Поиск текста на странице WB:"
).pack(pady=5)

tk.Entry(
    build_frame,
    textvariable=build_search_var,
    width=40
).pack(pady=5)

build_actions_frame = tk.Frame(build_frame, bg=PANEL)
build_actions_frame.pack(fill="x", pady=6)

tk.Button(
    build_actions_frame,
    text="📦 ОТКРЫТЬ ПОСТАВКИ",
    width=30,
    command=open_supplies_page,
    bg=PURPLE,
    fg=WHITE,
    activebackground=PURPLE_HOVER,
    activeforeground=WHITE,
    relief="flat"
).pack(pady=(8, 4))

# Одна кнопка запускает всю последовательность 1 → 2 → 3 → 4.
# Повторное нажатие во время работы запрашивает остановку.
# Переключение кабинета WB между ИП Митрофанова и ИП Мальгин.
tk.Button(
    build_actions_frame,
    text="🔄 ПЕРЕКЛЮЧИТЬ ИП",
    width=30,
    command=switch_wb_ip,
    bg=PURPLE,
    fg=WHITE,
    activebackground=PURPLE_HOVER,
    activeforeground=WHITE,
    relief="flat"
).pack(pady=(4, 8))

build_chain_btn = tk.Button(
    build_actions_frame,
    text="⚡ ЦЕПОЧКА: FU → SHO → SB → WP — ЗАПУСТИТЬ",
    width=42,
    command=toggle_build_chain,
    bg=PURPLE,
    fg=WHITE,
    activebackground=PURPLE_HOVER,
    activeforeground=WHITE,
    relief="flat"
)
build_chain_btn.pack(pady=(10, 12))

tk.Button(
    build_actions_frame,
    text="🔍 НАЙТИ И ВЫДЕЛИТЬ",
    width=30,
    command=build_find_and_highlight
).pack(pady=10)

tk.Button(
    build_actions_frame,
    text="☑ ПОСТАВИТЬ ГАЛОЧКИ",
    width=30,
    command=build_select_checkboxes
).pack(pady=5)

tk.Button(
    build_actions_frame,
    text="📊 СОБРАТЬ РАЗМЕРЫ И ЦВЕТА",
    width=30,
    command=build_export_variants
).pack(pady=5)

tk.Button(
    build_actions_frame,
    text="🧹 ОЧИСТИТЬ ВЫДЕЛЕНИЕ",
    width=30,
    command=build_clear_highlight
).pack(pady=5)

tk.Button(
    build_actions_frame,
    text="📦 ПЕРЕМЕСТИТЬ В ПОСТАВКУ",
    width=30,
    command=move_to_existing_supply
).pack(pady=(12, 5))

build_status = tk.Label(
    build_frame,
    text="Статус: ожидание"
)
build_status.pack()


# ===== PHOTO CONTROLS =====
choose_photo_folder_button = tk.Button(
    upload_frame,
    text="📂 ВЫБРАТЬ ПАПКУ ФОТО",
    width=0,
    command=choose_folder
)
choose_photo_folder_button.pack(fill="x", padx=8, pady=5)
_wb_fit_button_to_parent(choose_photo_folder_button, upload_frame, side_padding=40)

folder_label = tk.Label(
    upload_frame,
    text="📁 Папка не выбрана",
    justify="left",
    anchor="w"
)
folder_label.pack(pady=5, anchor="w")


# Показываем сохранённую папку фото сразу после запуска программы.
if photo_folder:
    try:
        _saved_photo_count = len([f for f in Path(photo_folder).glob("*") if f.is_file()])
    except Exception:
        _saved_photo_count = 0
    folder_label.config(
        text=f"📁 {photo_folder}\n🖼 Фото найдено: {_saved_photo_count}",
        fg=PURPLE
    )

photo_range_frame = tk.Frame(upload_frame, bg=BG)
photo_range_frame.pack(pady=5)

range_var = tk.BooleanVar(value=False)
range_check = tk.Checkbutton(
    photo_range_frame,
    text="Использовать диапазон фото",
    variable=range_var,
    bg=BG,
    fg=WHITE,
    activebackground=BG,
    activeforeground=WHITE,
    selectcolor=PURPLE,
    highlightthickness=0,
    font=("Arial", 10),
    cursor="hand2"
)
range_check.pack(side="left", padx=8)

start_var = tk.StringVar(value="1")
end_var = tk.StringVar(value="30")

tk.Label(photo_range_frame, text="Фото от", bg=BG, fg=WHITE).pack(side="left", padx=(15,5))
tk.Entry(photo_range_frame, textvariable=start_var, width=5).pack(side="left")

tk.Label(photo_range_frame, text="до", bg=BG, fg=WHITE).pack(side="left", padx=5)
tk.Entry(photo_range_frame, textvariable=end_var, width=5).pack(side="left")

# ===== СТИЛЬНЫЙ БЛОК РЕЖИМА ФОТО =====
mode_card = tk.Frame(
    upload_frame,
    bg=PANEL_2,
    highlightbackground=BORDER,
    highlightthickness=1
)
mode_card.pack(fill="x", padx=8, pady=8)

tk.Label(
    mode_card,
    text="Режим фото:",
    bg=PANEL_2,
    fg=WHITE,
    font=("Arial", 10, "bold")
).pack(anchor="w", padx=10, pady=(8, 5))

mode_var = tk.StringVar(value="instant")

mode1 = tk.Radiobutton(
    mode_card,
    text="Загрузка + сделать главным сразу",
    variable=mode_var,
    value="instant",
    bg=PANEL_2,
    fg=WHITE,
    activebackground=PANEL_2,
    activeforeground=WHITE,
    selectcolor=PURPLE,
    highlightthickness=0,
    bd=0,
    font=("Arial", 10),
    cursor="hand2"
)
mode1.pack(anchor="w", padx=10, pady=3)

mode2 = tk.Radiobutton(
    mode_card,
    text="Только загрузка (главные позже)",
    variable=mode_var,
    value="upload",
    bg=PANEL_2,
    fg=WHITE,
    activebackground=PANEL_2,
    activeforeground=WHITE,
    selectcolor=PURPLE,
    highlightthickness=0,
    bd=0,
    font=("Arial", 10),
    cursor="hand2"
)
mode2.pack(anchor="w", padx=10, pady=3)

mode3 = tk.Radiobutton(
    mode_card,
    text="Удалить главные фотографии",
    variable=mode_var,
    value="delete_main",
    bg=PANEL_2,
    fg=WHITE,
    activebackground=PANEL_2,
    activeforeground=WHITE,
    selectcolor=PURPLE,
    highlightthickness=0,
    bd=0,
    font=("Arial", 10),
    cursor="hand2"
)
mode3.pack(anchor="w", padx=10, pady=(3, 10))

def refresh_photo_action_button():
    try:
        if mode_var.get() == "delete_main":
            start_btn.config(text="🗑 УДАЛИТЬ ГЛАВНЫЕ ФОТО")
        else:
            start_btn.config(text="▶ НАЧАТЬ ЗАГРУЗКУ")
    except Exception:
        pass

mode1.config(command=refresh_photo_action_button)
mode2.config(command=refresh_photo_action_button)
mode3.config(command=refresh_photo_action_button)

upload_actions_frame = tk.Frame(upload_frame, bg=PANEL)
upload_actions_frame.pack(fill="x", pady=6)

def start_photo_upload():
    try:
        if mode_var.get() == "delete_main":
            set_delete_main_photos()
        else:
            log("Запуск загрузки фото...")
            start()
    except Exception as e:
        log("Ошибка запуска фото: " + str(e))

start_btn = tk.Button(
    upload_actions_frame,
    text="▶ НАЧАТЬ ЗАГРУЗКУ",
    width=35,
    command=start_photo_upload
)
start_btn.pack(pady=8)

main_photo_btn = tk.Button(
    upload_actions_frame,
    text="⭐ ТОЛЬКО ГЛАВНОЕ ФОТО",
    width=35,
    command=set_main_only
)
main_photo_btn.pack(pady=5)

# ===== УПРАВЛЕНИЕ ЗАГРУЗКОЙ =====
photo_control_frame = tk.Frame(upload_frame)
photo_control_frame.pack(fill="x", pady=8)

stop_btn = tk.Button(
    photo_control_frame,
    text="⛔ СТОП",
    width=15,
    command=stop_upload
)
stop_btn.pack(side="left", padx=5)

pause_btn = tk.Button(
    photo_control_frame,
    text="⏸ ПАУЗА",
    width=15,
    command=toggle_pause
)
pause_btn.pack(side="left", padx=5)

resume_btn = tk.Button(
    photo_control_frame,
    text="▶ ВОЗОБНОВИТЬ",
    width=15,
    command=resume_upload
)
resume_btn.pack(side="left", padx=5)

# ===== PHOTO_INTERNAL_CONTROL =====
photo_control_var = tk.StringVar(
    value="Управление загрузкой\nСостояние: ожидание\nПауза: нет\nОбработано: 0"
)

photo_control_info = tk.Label(
    upload_frame,
    textvariable=photo_control_var,
    justify="left"
)
photo_control_info.pack(pady=10, anchor="w")


def update_photo_control(state=None, done=None, total=None, current=None, paused=None):
    try:
        lines = ["Управление загрузкой"]
        if state is not None:
            lines.append(f"Состояние: {state}")
        if paused is not None:
            lines.append(f"Пауза: {'да' if paused else 'нет'}")
        if done is not None and total is not None:
            lines.append(f"Обработано: {done}/{total}")
        if current:
            lines.append(f"Файл: {current}")
        photo_control_var.set("\n".join(lines))
    except:
        pass


info_panel_control = tk.Label(control_frame, text="Состояние: ожидание\nПауза: нет\nОбработано: 0", justify="left")
info_panel_control.pack(pady=5, anchor="w")


# ===== PRICES AND DISCOUNTS BLOCK =====
def download_prices_discounts():
    """Открывает WB цены и скидки и скачивает шаблон Excel."""
    try:
        import asyncio

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)

                page = None
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in pg.url:
                            page = pg
                            break
                    if page:
                        break

                if not page:
                    log("Цены и скидки: WB не найден ❌")
                    return

                log("Цены и скидки: открываем страницу...")
                await page.goto("https://seller.wildberries.ru/discount-and-prices/main-table")
                await page.wait_for_timeout(5000)

                # Excel
                excel = page.get_by_text("Excel", exact=True)
                if await excel.count() == 0:
                    excel = page.locator("p.rt-1-symbol-md-primary.rt-1-text")
                if await excel.count():
                    await excel.first.click()
                    log("Цены и скидки: Excel открыт")
                else:
                    log("Цены и скидки: Excel не найден ❌")
                    return

                await page.wait_for_timeout(1000)

                # Меню "Цены и скидки"
                option = page.locator("button[data-testid='xlsx-action-options-test-id-dropdown-option']").filter(has_text="Цены и скидки")
                if await option.count() == 0:
                    option = page.get_by_role("button", name="Цены и скидки")

                if await option.count():
                    await option.first.click()
                    log("Цены и скидки: выбран раздел")
                else:
                    log("Цены и скидки: пункт не найден ❌")
                    return

                await page.wait_for_timeout(1000)

                # Скачать шаблон
                download_btn = page.get_by_text("Скачать шаблон", exact=True)
                if await download_btn.count():
                    async with page.expect_download(timeout=15000) as dl_info:
                        await download_btn.first.click()
                    dl = await dl_info.value
                    path = os.path.join(BASE_DIR, dl.suggested_filename)
                    await dl.save_as(path)
                    log(f"Цены и скидки: файл скачан ✅ {dl.suggested_filename}")
                else:
                    log("Цены и скидки: кнопка Скачать шаблон не найдена ❌")

        asyncio.run(run())

    except Exception as e:
        log("Цены и скидки ошибка: " + str(e))

def open_prices_page():
    """Открывает раздел цен и скидок WB в уже подключённом Chrome."""
    try:
        import asyncio

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)
                page = None
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in pg.url:
                            page = pg
                            break
                    if page:
                        break
                if page is None:
                    log("Цены и скидки: сначала открой WB в специальном Chrome ❌")
                    return
                await page.goto("https://seller.wildberries.ru/discount-and-prices/main-table")
                await page.wait_for_load_state("domcontentloaded")
                await page.wait_for_timeout(2500)
                log("Цены и скидки: раздел открыт в Chrome ✅")

        asyncio.run(run())
    except Exception as e:
        log(f"Цены и скидки: не удалось открыть раздел: {e} ❌")


def upload_prices_file_to_wb():
    """Загружает в WB последний обработанный программой Excel-файл."""
    file_path = globals().get("latest_price_output_path") or ""
    if not file_path or not os.path.isfile(file_path):
        messagebox.showwarning(
            "Нет готового файла",
            "Сначала выбери исходный Excel, затем примени скидку хотя бы к одной категории. "
            "После обработки здесь появится готовый файл для загрузки в WB."
        )
        log("Цены и скидки: сначала нужно обработать выбранный Excel-файл ❗")
        return

    try:
        import asyncio

        async def run():
            async with async_playwright() as p:
                browser = await p.chromium.connect_over_cdp(CHROME_URL)
                page = None
                for ctx in browser.contexts:
                    for pg in ctx.pages:
                        if "seller.wildberries.ru" in pg.url:
                            page = pg
                            break
                    if page:
                        break
                if page is None:
                    log("Цены и скидки: WB не найден в подключённом Chrome. Открой WB и повтори ❌")
                    return

                if "discount-and-prices" not in page.url:
                    await page.goto("https://seller.wildberries.ru/discount-and-prices/main-table")
                    await page.wait_for_load_state("domcontentloaded")
                    await page.wait_for_timeout(2500)

                log(f"Цены и скидки: отправляем в WB готовый файл {os.path.basename(file_path)}")
                # Открываем именно Excel-меню и выбираем пункт загрузки, а не скачивания.
                excel = page.get_by_text("Excel", exact=True)
                if await excel.count() == 0:
                    log("Цены и скидки: на странице WB не найдена кнопка Excel ❌")
                    return
                await excel.first.click()
                await page.wait_for_timeout(500)

                upload_option = page.get_by_role(
                    "button", name=re.compile(r"загрузить.*(цены|скидки)|(цены|скидки).*загрузить", re.I)
                )
                if await upload_option.count() == 0:
                    upload_option = page.get_by_text(
                        re.compile(r"загрузить.*(цены|скидки)|(цены|скидки).*загрузить", re.I)
                    )
                if await upload_option.count() == 0:
                    log("Цены и скидки: в меню Excel не найден пункт загрузки. Ничего не отправлено ❌")
                    return

                await upload_option.first.click()
                await page.wait_for_timeout(700)

                # WB может использовать скрытый input либо системный file chooser.
                file_inputs = page.locator('input[type="file"]')
                if await file_inputs.count():
                    await file_inputs.last.set_input_files(os.path.abspath(file_path))
                else:
                    log("Цены и скидки: WB не показал поле загрузки файла после выбора пункта. "
                        "Нужен текст ошибки/скрин этого шага ❌")
                    return

                await page.wait_for_timeout(2500)
                # Не сообщаем об успехе без явного подтверждения интерфейса WB.
                body_text = (await page.locator("body").inner_text())[:12000].casefold()
                if any(word in body_text for word in ("файл загружен", "загрузка завершена", "успешно загружен")):
                    log("Цены и скидки: WB подтвердил загрузку файла ✅")
                elif any(word in body_text for word in ("ошибка", "не удалось", "неверный формат")):
                    log("Цены и скидки: WB показал сообщение об ошибке после выбора файла. "
                        "Посмотри сообщение на странице WB ❌")
                else:
                    log("Цены и скидки: файл выбран в форме WB. "
                        "Проверь на странице WB, требуется ли нажать подтверждение загрузки ⚠️")

        asyncio.run(run())
    except Exception as e:
        log(f"Цены и скидки: ошибка загрузки в WB: {type(e).__name__}: {e} ❌")



selected_price_template_path = ""
latest_price_output_path = ""

def choose_prices_template_file():
    """Выбирает исходный WB Excel-шаблон «Цены и скидки»."""
    global selected_price_template_path
    path = filedialog.askopenfilename(
        title="Выбери скачанный с WB Excel-файл «Цены и скидки»",
        initialdir=BASE_DIR,
        filetypes=[("Excel WB (*.xlsx)", "*.xlsx")],
    )
    if not path:
        log("Цены и скидки: выбор исходного Excel отменён")
        return
    selected_price_template_path = os.path.abspath(path)
    try:
        global price_live_rows
        price_live_rows = load_live_price_rows(selected_price_template_path)
        refresh_live_price_calculator()
        info_panel_history.config(
            text=f"Цены и скидки\nИсходный Excel: {os.path.basename(path)}"
                 f"\nГотовый файл: ещё не создан"
        )
        log(f"Цены и скидки: выбран исходный Excel {os.path.basename(path)} ✅")
    except Exception as e:
        info_panel_history.config(
            text=f"Цены и скидки\nИсходный Excel: {os.path.basename(path)}\nОшибка чтения файла"
        )
        log(f"Цены и скидки: не удалось прочитать Excel: {type(e).__name__}: {e} ❌")
        messagebox.showerror("Ошибка Excel", f"Не удалось прочитать выбранный файл:\n{e}")



info_panel_history = tk.Label(
    history_frame,
    text="Цены и скидки\nИсходный Excel: не выбран\nГотовый файл: ещё не создан",
    justify="left",
    anchor="w",
)
info_panel_history.pack(pady=5, anchor="w", fill="x")

prices_file_actions = tk.Frame(history_frame, bg=PANEL)
prices_file_actions.pack(fill="x", pady=8)

tk.Button(
    prices_file_actions,
    text="↗ ОТКРЫТЬ ЦЕНЫ И СКИДКИ НА WB",
    command=open_prices_page,
).pack(fill="x", padx=4, pady=3)

tk.Button(
    prices_file_actions,
    text="📂 ВЫБРАТЬ EXCEL-ФАЙЛ С КОМПЬЮТЕРА",
    command=choose_prices_template_file,
).pack(fill="x", padx=4, pady=3)

tk.Button(
    prices_file_actions,
    text="↑ ЗАГРУЗИТЬ ГОТОВЫЙ ФАЙЛ НА WB",
    command=upload_prices_file_to_wb,
).pack(fill="x", padx=4, pady=3)

tk.Button(
    prices_file_actions,
    text="↻ СИНХРОНИЗИРОВАТЬ ЦЕНЫ УЧАСТИЯ В АКЦИЯХ С WB",
    command=lambda: sync_wb_promo_prices(),
).pack(fill="x", padx=4, pady=3)



# Категории, присутствующие в шаблоне WB «Цены и скидки».
# Перед обработкой список сверяется с фактическими значениями в выбранном файле.
PRICE_CATEGORIES = [
    "Футболки",
    "Сумки-шопперы",
    "Трусы",
    "Мешки для обуви",
    "Декор для одежды",
    "Наклейки на авто",
    "Органайзеры для хранения",
    "Флаконы косметические",
    "Клей",
    "Аксессуары для рукоделия",
    "Балаклавы",
    "Бейсболки",
    "Панамы",
    "Банданы",
    "Конструкторы",
    "Термокружки",
]
PRICE_DISCOUNT_PERCENT = 0
PRICE_DISCOUNT_UI_CATEGORIES = [
    "Футболки",
    "Сумки-шопперы",
    "Мешки для обуви",
    "Трусы",
    "Наклейки на авто",
]

# Сохраняем введённые скидки между запусками программы.
PRICE_DISCOUNT_SETTINGS_FILE = os.path.join(BASE_DIR, "price_discount_settings.json")
def load_price_discount_settings():
    try:
        with open(PRICE_DISCOUNT_SETTINGS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}

price_discount_settings = load_price_discount_settings()

# v4: добавлена категория наклеек; сохраняем уже заданные проценты остальных категорий.
# Пустое поле означает «оставить текущую скидку товара из столбца K WB Excel».
if price_discount_settings.get("settings_version") != 4:
    old_categories = price_discount_settings.get("categories", {})
    if not isinstance(old_categories, dict):
        old_categories = {}
    price_discount_settings = {
        "settings_version": 4,
        "all_discount": price_discount_settings.get("all_discount", "0"),
        "categories": {
            category: str(old_categories.get(category, "")).strip()
            for category in PRICE_DISCOUNT_UI_CATEGORIES
        },
    }
    try:
        with open(PRICE_DISCOUNT_SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(price_discount_settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def save_price_discount_settings(*_args):
    """Безопасно сохраняет общий процент и индивидуальные значения категорий."""
    try:
        data = {
            "settings_version": 4,
            "all_discount": str(all_discount_var.get()).strip() if "all_discount_var" in globals() else str(price_discount_settings.get("all_discount", "0")),
            "categories": {
                category: str(variable.get()).strip()
                for category, variable in price_discount_vars.items()
            } if "price_discount_vars" in globals() else price_discount_settings.get("categories", {}),
        }
        tmp_path = PRICE_DISCOUNT_SETTINGS_FILE + ".tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, PRICE_DISCOUNT_SETTINGS_FILE)
        price_discount_settings.clear()
        price_discount_settings.update(data)
    except Exception as exc:
        # Ошибка сохранения настроек не должна ломать работу основного интерфейса.
        try:
            log(f"Не удалось сохранить настройки скидок: {exc} ⚠️")
        except Exception:
            pass

price_summary_var = tk.StringVar(
    value="Самопроверка по каждому товару появится после обработки.\n"
          "Индивидуальные цены после скидки будут в отдельном Excel-отчёте; общие суммы не считаются."
)
price_summary_label = tk.Label(
    history_frame,
    textvariable=price_summary_var,
    justify="left",
    anchor="w",
    bg=PANEL_2,
    fg=WHITE,
    padx=12,
    pady=10,
    font=("Segoe UI", 10, "bold"),
    wraplength=620,
)
price_summary_label.pack(fill="x", pady=(12, 8))


def _apply_categories_discount_sync(category_names, discount_percent=PRICE_DISCOUNT_PERCENT):
    """Создаёт отдельный файл скидок для одной или нескольких категорий.

    Меняет только колонку L для выбранных категорий, сохраняет формулы WB в M/N,
    сохраняет исходные формулы WB и не формирует отдельный файл самопроверки.
    Openpyxl не вычисляет формулы, поэтому цена после скидки независимо рассчитывается
    по входной цене I или J (если в J уже указана новая цена), с округлением до копеек.
    """
    from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
    from openpyxl import load_workbook

    wb = None
    categories = list(category_names)
    if not categories:
        return
    # Строгий белый список: этот сценарий может менять только четыре категории PRINT STUDIO.
    allowed_categories = set(PRICE_DISCOUNT_UI_CATEGORIES)
    unexpected_categories = [c for c in categories if c not in allowed_categories]
    if unexpected_categories:
        messagebox.showerror(
            "Категория не разрешена",
            "Скидки разрешено менять только для категорий:\\n"
            + ", ".join(PRICE_DISCOUNT_UI_CATEGORIES)
            + "\\n\\nПосторонние категории: " + ", ".join(unexpected_categories)
            + "\\nФайл не изменён."
        )
        log("Цены и скидки: остановлено — категория вне разрешённого списка ❌")
        return
    label_categories = ", ".join(categories) if len(categories) <= 3 else f"{len(categories)} категорий"
    try:
        template_path = globals().get("selected_price_template_path") or ""
        if not template_path or not os.path.isfile(template_path):
            messagebox.showwarning(
                "Сначала выбери Excel",
                "Нажми «ВЫБРАТЬ EXCEL-ФАЙЛ С КОМПЬЮТЕРА» и выбери исходный шаблон WB."
            )
            log(f"Цены и скидки — {label_categories}: сначала выбери исходный Excel ❗")
            return

        log("Цены и скидки: открываю исходный Excel…")
        wb = load_workbook(template_path, data_only=False)
        ws = wb.active
        expected_headers = {
            2: "Категория", 9: "Текущая цена", 10: "Новая цена, RUB",
            11: "Текущая скидка", 12: "Новая скидка", 13: "Цена со скидкой",
        }
        actual_headers = {col: str(ws.cell(1, col).value or "").strip()
                          for col in expected_headers}
        if any(actual_headers[col] != header for col, header in expected_headers.items()):
            wb.close()
            wb = None
            messagebox.showerror(
                "Неверный файл",
                "Выбранный файл не похож на шаблон WB «Цены и скидки».\n\n"
                "Проверены заголовки B, I, J, K, L и M. Ничего не изменено."
            )
            log(f"Цены и скидки — {label_categories}: неверный шаблон ❌")
            return

        category_keys = {c.casefold(): c for c in categories}
        if isinstance(discount_percent, dict):
            discounts_by_category = {}
            for category in categories:
                raw_percent = discount_percent.get(category)
                if raw_percent is None:
                    discounts_by_category[category] = None
                elif isinstance(raw_percent, int) and 0 <= raw_percent <= 95:
                    discounts_by_category[category] = raw_percent
                else:
                    raise ValueError(f"Для категории «{category}» укажи целый процент от 0 до 95 или оставь поле пустым.")
        else:
            if not isinstance(discount_percent, int) or not 0 <= discount_percent <= 95:
                raise ValueError("Скидка должна быть целым числом от 0 до 95.")
            discounts_by_category = {category: discount_percent for category in categories}
        explicit_discounts = sorted({value for value in discounts_by_category.values() if value is not None})
        has_excel_defaults = any(value is None for value in discounts_by_category.values())
        if has_excel_defaults and explicit_discounts:
            discount_label = "скидки из Excel и ручные"
        elif has_excel_defaults:
            discount_label = "текущие скидки из Excel"
        elif len(explicit_discounts) == 1:
            discount_label = f"{explicit_discounts[0]}%"
        else:
            discount_label = "разные скидки"
        target_rows = []
        out_of_scope_rows = []
        original = {}

        sticker_category = "Наклейки на авто"
        sticker_selected = sticker_category.casefold() in category_keys

        def selected_category_for_row(row):
            raw_category = str(ws.cell(row, 2).value or "").strip()
            seller_article = str(ws.cell(row, 4).value or "").strip().upper()

            # Для наклеек используем именно артикул продавца NA- в колонке D.
            # Это исключает другие виды наклеек из той же широкой категории WB.
            if sticker_selected and seller_article.startswith("NA-"):
                return sticker_category
            # Строки из общей категории наклеек без артикула NA- не включаем.
            if raw_category.casefold() == sticker_category.casefold():
                return None

            return category_keys.get(raw_category.casefold())

        selected_category_by_row = {}
        for row in range(2, ws.max_row + 1):
            original[row] = tuple(ws.cell(row, col).value for col in range(1, 15))
            selected_category = selected_category_for_row(row)
            if selected_category is not None:
                target_rows.append(row)
                selected_category_by_row[row] = selected_category
            else:
                out_of_scope_rows.append(row)

        found_categories = set(selected_category_by_row.values())
        missing_categories = [c for c in categories if c not in found_categories]
        if not target_rows:
            wb.close()
            wb = None
            messagebox.showwarning(
                "Категории не найдены",
                "В выбранном шаблоне не найдены категории:\n" + "\n".join(categories) +
                "\n\nФайл не создавался и данные не менялись."
            )
            log(f"Цены и скидки — {label_categories}: категории не найдены ⚠️")
            return

        # Самопроверка выполняется для КАЖДОГО товара отдельно. Общие суммы
        # намеренно не рассчитываем: они не помогают проверить конкретную цену.
        money = Decimal("0.01")
        missing_price_rows = []
        validation_errors = []
        item_results = []
        category_counts = {c: 0 for c in categories}

        def parse_decimal(value):
            return Decimal(str(value).strip().replace(" ", "").replace(",", "."))

        log(f"Цены и скидки: проверяю {len(target_rows)} строк товаров…")
        for row in target_rows:
            canonical_category = selected_category_by_row[row]
            category_counts[canonical_category] += 1
            raw_new = ws.cell(row, 10).value
            raw_current = ws.cell(row, 9).value
            raw_price = raw_new if raw_new not in (None, "") else raw_current
            seller_article = str(ws.cell(row, 4).value or "").strip()
            wb_article = str(ws.cell(row, 3).value or "").strip()
            manual_discount = discounts_by_category[canonical_category]
            if manual_discount is None:
                try:
                    row_discount = int(parse_decimal(ws.cell(row, 11).value or 0))
                except (InvalidOperation, ValueError, TypeError):
                    row_discount = 0
                if not 0 <= row_discount <= 95:
                    raise ValueError(
                        f"Строка {row}: текущая скидка в K должна быть от 0 до 95%, "
                        "либо укажи ручную скидку для этой категории."
                    )
            else:
                row_discount = manual_discount
            try:
                price = parse_decimal(raw_price)
                if not price.is_finite() or price <= 0:
                    raise InvalidOperation
            except (InvalidOperation, ValueError, TypeError):
                missing_price_rows.append((row, canonical_category, wb_article, seller_article))
                continue

            # Точная логика формулы из шаблона WB в столбце M:
            # =IF(J="",ROUND(I*(1-IF(ISBLANK(L),K,L)/100),2),
            #             ROUND(J*(1-IF(ISBLANK(L),K,L)/100),2))
            # price уже выбран как J, если J заполнен, иначе I;
            # row_discount — L при ручной скидке, иначе K.
            after = (price * (Decimal(100 - row_discount) / Decimal(100))).quantize(
                money, rounding=ROUND_HALF_UP
            )
            row_errors = []
            # Повторяем ограничения шаблона WB из колонки N до сохранения файла.
            if raw_new not in (None, ""):
                try:
                    new_price_check = parse_decimal(raw_new)
                    if (new_price_check != new_price_check.to_integral_value()
                            or new_price_check < 50 or new_price_check > 20000000):
                        row_errors.append("Новая цена в J должна быть целым числом от 50 до 20000000")
                except (InvalidOperation, ValueError, TypeError):
                    row_errors.append("Новая цена в J не является числом")
            if after < Decimal("25") or after > Decimal("20000000"):
                row_errors.append("Цена после скидки должна быть от 25 до 20000000 ₽")
            try:
                current_price_for_rule = parse_decimal(raw_current) if raw_current not in (None, "") else Decimal("0")
            except (InvalidOperation, ValueError, TypeError):
                current_price_for_rule = Decimal("0")
            try:
                current_discount_for_rule = parse_decimal(ws.cell(row, 11).value) if ws.cell(row, 11).value not in (None, "") else Decimal("0")
            except (InvalidOperation, ValueError, TypeError):
                current_discount_for_rule = Decimal("0")
            previous_discounted_price = (
                current_price_for_rule * (Decimal("100") - current_discount_for_rule) / Decimal("100")
            ).quantize(money, rounding=ROUND_HALF_UP)
            if current_price_for_rule > 0 and after * Decimal("2") <= previous_discounted_price:
                row_errors.append("Цена после скидки снижена более чем в 2 раза относительно текущей цены со скидкой")
            if raw_new not in (None, "") and current_price_for_rule == 0 and (
                    parse_decimal(raw_new) < Decimal("523") or after < Decimal("523")):
                row_errors.append("Шаблон WB просит проверить низкую цену для товара без текущей цены")

            item_results.append({
                "row": row, "category": canonical_category,
                "wb_article": wb_article, "seller_article": seller_article,
                "base_price": price, "discount": row_discount,
                "after_price": after, "errors": row_errors,
            })
            for error in row_errors:
                validation_errors.append(
                    f"Строка {row} | {canonical_category} | артикул {seller_article or wb_article}: {error}"
                )

        if missing_price_rows:
            details = "\n".join(
                f"Строка {r} | {cat} | артикул {seller or wb or 'не указан'}: нет корректной цены в I/J"
                for r, cat, wb, seller in missing_price_rows[:15]
            )
            raise RuntimeError(
                f"Самопроверка остановлена: у {len(missing_price_rows)} товаров отсутствует корректная цена. "
                "Файл не сохранён.\n\n" + details
            )
        if validation_errors:
            raise RuntimeError(
                f"Самопроверка остановлена: найдено {len(validation_errors)} предупреждений по отдельным товарам. "
                "Файл не сохранён, чтобы не загружать цены с риском ошибки.\n\n" +
                "\n".join(validation_errors[:15])
            )

        effective_discounts_by_row = {result["row"]: result["discount"] for result in item_results}

        # Убираем устаревшие значения "Новая скидка" из всех остальных категорий.
        # Это защищает, если пользователь случайно выбрал файл, который уже обрабатывался ранее.
        # Текущая скидка K не меняется, поэтому WB продолжит использовать её.
        for row in out_of_scope_rows:
            ws.cell(row, 12).value = None

        for row in target_rows:
            row_discount = effective_discounts_by_row.get(row)
            if row_discount is None:
                raise RuntimeError(f"Не удалось определить скидку для строки {row}.")
            row_category_key = selected_category_by_row[row]
            manual_discount = discounts_by_category[row_category_key]
            ws.cell(row, 12).value = manual_discount  # L: пусто => формула WB возьмёт K
            # M и N не переписываем: сохраняем оригинальные формулы исходного шаблона WB.
            for col in (13, 14):
                formula = ws.cell(row, col).value
                if not (isinstance(formula, str) and formula.startswith("=")):
                    raise RuntimeError(
                        f"В шаблоне отсутствует формула в {ws.cell(row, col).coordinate}. "
                        "Файл не будет сохранён."
                    )

        target_set = set(target_rows)
        for row in range(2, ws.max_row + 1):
            before = original[row]
            after = tuple(ws.cell(row, col).value for col in range(1, 15))
            for col in range(1, 15):
                if col == 12:
                    if row in target_set:
                        row_category = selected_category_by_row[row]
                        expected_discount = discounts_by_category[row_category]
                    else:
                        expected_discount = None
                    if after[col - 1] != expected_discount:
                        scope_label = "разрешённой категории" if row in target_set else "категории вне списка FU/SB/SHO/WP/NA"
                        raise RuntimeError(
                            f"Самопроверка: неверное значение L{row} для {scope_label}. "
                            "Вне пяти разрешённых категорий новая скидка должна быть пустой."
                        )
                    continue
                if before[col - 1] != after[col - 1]:
                    raise RuntimeError(
                        f"Самопроверка остановлена: неожиданное изменение ячейки "
                        f"{ws.cell(row, col).coordinate}. Файл не будет сохранён."
                    )

        source = Path(template_path)
        # Постоянное и понятное имя готового файла для загрузки на Wildberries.
        output_path = source.with_name("ЦЕНЫ ГОТОВЫ.xlsx")

        try:
            wb.calculation.fullCalcOnLoad = True
            wb.calculation.forceFullCalc = True
            wb.calculation.calcMode = "auto"
        except Exception:
            pass
        log("Цены и скидки: сохраняю готовую копию Excel…")
        wb.save(output_path)
        wb.close()
        wb = None
        global latest_price_output_path
        latest_price_output_path = str(output_path)
        try:
            info_panel_history.config(
                text=f"Цены и скидки\\nИсходный Excel: {os.path.basename(template_path)}"
                     f"\\nГотовый файл: {os.path.basename(output_path)}"
            )
        except Exception:
            pass

        total_count = len(target_rows)
        category_text = ", ".join(f"{c}: {category_counts[c]}" for c in categories if category_counts[c])
        per_category_discounts_parts = []
        for category in categories:
            category_values = sorted({
                result["discount"] for result in item_results
                if result["category"] == category
            })
            if not category_values:
                continue
            if discounts_by_category[category] is None:
                shown = "из Excel: " + ", ".join(f"{value}%" for value in category_values)
            else:
                shown = f"{category_values[0]}%"
            per_category_discounts_parts.append(f"{category}: {shown}")
        per_category_discounts = ", ".join(per_category_discounts_parts)

        summary = (
            f"Файл подготовлен: {total_count} товаров\\n"
            f"Категории: {category_text if category_text else '—'}\\n"
            f"Проценты по категориям: {per_category_discounts if per_category_discounts else '—'}"
        )
        price_summary_var.set(summary)
        log(f"Цены и скидки — файл сохранён: {output_path.name} ✅")
        messagebox.showinfo(
            "Готово",
            f"Категории: {label_categories}\\n"
            f"Проценты по категориям: {per_category_discounts if per_category_discounts else '—'}\\n"
            f"Товаров подготовлено: {total_count}\\n\\n"
            f"Файл для загрузки на Wildberries:\\n{output_path}"
        )
    except Exception as e:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass
        log(f"Цены и скидки — {label_categories}: ошибка обработки Excel: {e} ❌")
        messagebox.showerror("Ошибка обработки Excel", f"Файл не следует загружать в WB.\n\n{e}")



# Подготовка большого WB Excel выполняется в фоне, чтобы окно и журнал не зависали.
_price_prepare_lock = threading.Lock()
_price_prepare_running = False

def apply_categories_discount(category_names, discount_percent=PRICE_DISCOUNT_PERCENT):
    global _price_prepare_running
    with _price_prepare_lock:
        if _price_prepare_running:
            messagebox.showinfo(
                "Подготовка уже выполняется",
                "Файл Excel уже обрабатывается. Дождись сообщения о завершении.",
                parent=root,
            )
            return
        _price_prepare_running = True

    categories_copy = list(category_names)
    if not categories_copy:
        with _price_prepare_lock:
            _price_prepare_running = False
        return

    log("Цены и скидки: подготовка Excel запущена в фоновом режиме…")
    try:
        status_bar.config(text="Цены и скидки: подготовка Excel… окно можно использовать")
    except Exception:
        pass

    def worker():
        global _price_prepare_running
        try:
            _apply_categories_discount_sync(categories_copy, discount_percent)
        except Exception as exc:
            # Защитный обработчик на случай ошибки вне внутреннего try исходной функции.
            try:
                root.after(
                    0,
                    lambda error=str(exc): messagebox.showerror(
                        "Ошибка подготовки Excel",
                        f"Не удалось подготовить файл:\n\n{error}",
                        parent=root,
                    ),
                )
            except Exception:
                pass
            try:
                log(f"Цены и скидки: фоновая обработка завершилась ошибкой: {exc} ❌")
            except Exception:
                pass
        finally:
            with _price_prepare_lock:
                _price_prepare_running = False
            try:
                root.after(0, lambda: status_bar.config(text="Готово"))
            except Exception:
                pass

    threading.Thread(
        target=worker,
        name="WB-Excel-Price-Prepare",
        daemon=True,
    ).start()


def apply_category_discount(category_name, discount_percent=""):
    raw = str(discount_percent).strip().replace(",", ".")
    if raw == "":
        percent = None
    else:
        try:
            value = float(raw)
            if not value.is_integer() or not 0 <= value <= 95:
                raise ValueError
            percent = int(value)
        except (ValueError, TypeError):
            messagebox.showerror("Неверная скидка", "Укажи целый процент от 0 до 95 или очисти поле, чтобы взять скидку из Excel.")
            return
    apply_categories_discount([category_name], {category_name: percent})


def apply_all_categories_discount(discount_percent=None):
    """Первая кнопка: применяет редактируемый единый процент ко всем категориям."""
    try:
        raw_value = all_discount_var.get().strip() if discount_percent is None else str(discount_percent).strip()
        percent = int(raw_value)
    except (ValueError, AttributeError):
        messagebox.showerror("Неверная скидка", "Укажи целый общий процент от 0 до 95.")
        return
    if not 0 <= percent <= 95:
        messagebox.showerror("Неверная скидка", "Общая скидка должна быть от 0 до 95%.")
        return
    save_price_discount_settings()
    confirmed = messagebox.askyesno(
        f"Поставить {percent}% всем товарам?",
        f"Будет создан отдельный Excel-файл с единой скидкой {percent}% для ВСЕХ {len(PRICE_CATEGORIES)} категорий.\n\n"
        "Исходный файл останется без изменений. Продолжить?"
    )
    if confirmed:
        apply_categories_discount(PRICE_CATEGORIES, percent)


def apply_all_categories_custom_discounts():
    """Вторая кнопка: применяет отдельный процент из поля каждой категории."""
    try:
        discounts = {category: int(variable.get().strip())
                     for category, variable in price_discount_vars.items()}
    except (ValueError, AttributeError):
        messagebox.showerror("Неверная скидка", "Во всех полях укажи целый процент от 0 до 95.")
        return
    invalid = [(category, value) for category, value in discounts.items() if not 0 <= value <= 95]
    if invalid:
        messagebox.showerror(
            "Неверная скидка",
            "Допустимая скидка для каждой категории — от 0 до 95%.\n" +
            "\n".join(f"{category}: {value}%" for category, value in invalid)
        )
        return
    preview = "\n".join(f"{category}: {discounts[category]}%" for category in PRICE_CATEGORIES)
    confirmed = messagebox.askyesno(
        "Поставить указанные скидки?",
        "Будут применены именно проценты из полей напротив каждой категории:\n\n"
        f"{preview}\n\nИсходный файл останется без изменений. Продолжить?"
    )
    if confirmed:
        apply_categories_discount(PRICE_DISCOUNT_UI_CATEGORIES, discounts)

# Общий процент оставлен как внутреннее значение для совместимости со старыми настройками.
all_discount_var = tk.StringVar(value="0")

PRICE_CATEGORY_DISPLAY_NAMES = {
    "Футболки": "👕 ФУТБОЛКИ",
    "Сумки-шопперы": "🛍 СУМКИ-ШОППЕРЫ",
    "Трусы": "🩲 ТРУСЫ",
    "Мешки для обуви": "МЕШКИ ДЛЯ ОБУВИ",
    "Наклейки на авто": "🏷 НАКЛЕЙКИ (NA-)",
    "Декор для одежды": "ДЕКОР ДЛЯ ОДЕЖДЫ",
    "Органайзеры для хранения": "ОРГАНАЙЗЕРЫ ДЛЯ ХРАНЕНИЯ",
    "Флаконы косметические": "ФЛАКОНЫ КОСМЕТИЧЕСКИЕ",
    "Клей": "КЛЕЙ",
    "Аксессуары для рукоделия": "АКСЕССУАРЫ ДЛЯ РУКОДЕЛИЯ",
    "Балаклавы": "БАЛАКЛАВЫ",
    "Бейсболки": "БЕЙСБОЛКИ",
    "Панамы": "ПАНАМЫ",
    "Банданы": "БАНДАНЫ",
    "Конструкторы": "КОНСТРУКТОРЫ",
    "Термокружки": "ТЕРМОКРУЖКИ",
}

# Ручные скидки: пустое поле = использовать текущую скидку из столбца K исходного Excel.
price_discount_vars = {}
price_live_display_vars = {}
price_promo_display_vars = {}
price_category_controls = tk.Frame(history_frame, bg=PANEL)
price_category_controls.pack(fill="x", padx=4, pady=6)

tk.Label(
    price_category_controls,
    text="КАТЕГОРИЯ / ВЕЩЬ",
    bg=PANEL, fg=WHITE, font=("Segoe UI", 9, "bold"), anchor="w",
).grid(row=0, column=0, padx=(4, 8), pady=(2, 5), sticky="ew")
tk.Label(
    price_category_controls,
    text="СКИДКА %",
    bg=PANEL, fg=WHITE, font=("Segoe UI", 9, "bold"), anchor="center",
).grid(row=0, column=1, padx=4, pady=(2, 5))
tk.Label(
    price_category_controls,
    text="ЦЕНА ПОСЛЕ СКИДКИ",
    bg=PANEL, fg=WHITE, font=("Segoe UI", 9, "bold"), anchor="w",
).grid(row=0, column=3, padx=(14, 4), pady=(2, 5), sticky="w")
tk.Label(
    price_category_controls,
    text="ЦЕНА ДЛЯ УЧАСТИЯ В АКЦИИ WB",
    bg=PANEL, fg="#A9E6B5", font=("Segoe UI", 9, "bold"), anchor="w",
).grid(row=0, column=4, padx=(14, 4), pady=(2, 5), sticky="w")

for index, category in enumerate(PRICE_DISCOUNT_UI_CATEGORIES, start=1):
    saved_categories = price_discount_settings.get("categories", {})
    saved_value = saved_categories.get(category, "") if isinstance(saved_categories, dict) else ""
    discount_var = tk.StringVar(value=str(saved_value))
    price_discount_vars[category] = discount_var
    discount_var.trace_add("write", save_price_discount_settings)

    tk.Label(
        price_category_controls,
        text=PRICE_CATEGORY_DISPLAY_NAMES.get(category, category.upper()),
        anchor="w", bg="#8B2EFF", fg="white", padx=10, pady=6,
        font=("Segoe UI", 9),
    ).grid(row=index, column=0, padx=(4, 8), pady=2, sticky="ew")

    tk.Spinbox(
        price_category_controls, from_=0, to=95, increment=1, width=6,
        textvariable=discount_var, justify="center", font=("Segoe UI", 10),
        bg=PANEL_2, fg=WHITE, insertbackground=WHITE, buttonbackground=PANEL_2,
    ).grid(row=index, column=1, padx=4, pady=2)

    tk.Label(
        price_category_controls, text="%", bg=PANEL, fg=WHITE
    ).grid(row=index, column=2, padx=(0, 4), pady=2, sticky="w")

    price_after_var = tk.StringVar(value="Выбери Excel")
    price_live_display_vars[category] = price_after_var
    tk.Label(
        price_category_controls,
        textvariable=price_after_var,
        bg=PANEL, fg="#B8C7E8", font=("Segoe UI", 9),
        anchor="w",
    ).grid(row=index, column=3, padx=(14, 4), pady=2, sticky="w")

    promo_var = tk.StringVar(value="Не синхронизировано")
    price_promo_display_vars[category] = promo_var
    tk.Label(
        price_category_controls,
        textvariable=promo_var,
        bg=PANEL, fg="#A9E6B5", font=("Segoe UI", 9, "bold"),
        anchor="w",
    ).grid(row=index, column=4, padx=(14, 4), pady=2, sticky="w")

price_category_controls.grid_columnconfigure(0, weight=1)
price_category_controls.grid_columnconfigure(1, weight=0)
price_category_controls.grid_columnconfigure(3, weight=1)
price_category_controls.grid_columnconfigure(4, weight=1)

# Компактный расчёт: вместо большой таблицы показываем диапазон итоговых цен
# по каждой категории прямо напротив поля скидки.
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

price_live_rows = []

def _live_decimal(value):
    if value is None or str(value).strip() == "":
        return None
    try:
        return Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, ValueError, TypeError):
        return None

def load_live_price_rows(path):
    from openpyxl import load_workbook
    loaded = []
    book = load_workbook(path, data_only=False, read_only=True)
    try:
        sheet = book.active
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if len(row) < 13:
                continue
            category = str(row[1] or "").strip()
            if category not in PRICE_DISCOUNT_UI_CATEGORIES:
                continue
            current_price = _live_decimal(row[8])
            new_price = _live_decimal(row[9])
            current_discount = _live_decimal(row[10])
            if current_discount is None:
                current_discount = Decimal("0")
            base_price = new_price if new_price is not None else current_price
            if base_price is None or base_price <= 0:
                continue
            loaded.append({
                "category": category,
                "wb_article": str(row[2] or ""),
                "seller_article": str(row[3] or ""),
                "base_price": base_price,
                "current_price": current_price,
                "current_discount": current_discount,
            })
    finally:
        book.close()
    return loaded

def _format_live_money(value):
    return f'{value:,.2f} ₽'.replace(",", " ")

def refresh_live_price_calculator(*_args):
    money = Decimal("0.01")
    for category in PRICE_DISCOUNT_UI_CATEGORIES:
        display_var = price_live_display_vars.get(category)
        if display_var is None:
            continue
        manual_raw = price_discount_vars.get(category).get().strip().replace(",", ".")
        manual_discount = None
        if manual_raw:
            try:
                value = Decimal(manual_raw)
                if value != value.to_integral_value() or not 0 <= value <= 95:
                    display_var.set("Некорректная скидка")
                    continue
                manual_discount = value
            except (InvalidOperation, ValueError, TypeError):
                display_var.set("Некорректная скидка")
                continue

        category_rows = [r for r in price_live_rows if r["category"] == category]
        if not category_rows:
            display_var.set("Нет товаров в Excel")
            continue

        resulting_prices = []
        for item in category_rows:
            discount = manual_discount if manual_discount is not None else item["current_discount"]
            after_price = (
                item["base_price"] * (Decimal("100") - discount) / Decimal("100")
            ).quantize(money, rounding=ROUND_HALF_UP)
            resulting_prices.append(after_price)

        low_price = min(resulting_prices)
        high_price = max(resulting_prices)
        if low_price == high_price:
            display_var.set(_format_live_money(low_price))
        else:
            display_var.set(
                f"{_format_live_money(low_price)} — {_format_live_money(high_price)}"
            )

for _category_var in price_discount_vars.values():
    _category_var.trace_add("write", refresh_live_price_calculator)


# Promotion prices are read from the real WB seller table, not estimated from discounts.
PRICE_PROMO_SEARCH_PREFIXES = {
    "Футболки": "FU-",
    "Сумки-шопперы": "SHO-",
    "Мешки для обуви": "SB-",
    "Трусы": "WP-",
    "Наклейки на авто": "NA-",
}
price_promo_last_sync = ""


def _wb_promo_parse_range(text):
    import re
    from decimal import Decimal, InvalidOperation
    raw = str(text or "").replace("\u00a0", " ").replace("\u202f", " ")
    match = re.search(
        r"(?:до\s*)?([\d\s]+(?:[,.]\d{1,2})?)\s*[–—-]\s*([\d\s]+(?:[,.]\d{1,2})?)\s*₽?",
        raw, re.I,
    )
    if match:
        try:
            values = [Decimal(part.replace(" ", "").replace(",", ".")) for part in match.groups()]
            return min(values), max(values)
        except (InvalidOperation, ValueError):
            return None
    match = re.search(r"(?:до\s*)?([\d\s]+(?:[,.]\d{1,2})?)\s*₽", raw, re.I)
    if match:
        try:
            value = Decimal(match.group(1).replace(" ", "").replace(",", "."))
            return value, value
        except (InvalidOperation, ValueError):
            return None
    return None


def _wb_promo_format_range(low, high):
    def fmt(value):
        return f"{int(value):,}".replace(",", " ") if value == value.to_integral_value() else f"{value:,.2f}".replace(",", " ")
    if low == high:
        return f"до {fmt(low)} ₽"
    return f"до {fmt(low)}–{fmt(high)} ₽"


def sync_wb_promo_prices():
    """Для каждой категории читает цену акции только у первого товара в таблице WB."""
    import threading
    if globals().get("_wb_promo_sync_running", False):
        return
    globals()["_wb_promo_sync_running"] = True
    for variable in price_promo_display_vars.values():
        variable.set("Загрузка…")
    log("Цены и скидки: считываю цену акции у первого товара каждой категории…")

    def worker():
        import asyncio
        result = {}
        error = None

        async def run():
            async with async_playwright() as playwright:
                browser = await playwright.chromium.connect_over_cdp(CHROME_URL)
                page = None
                for context in browser.contexts:
                    for candidate in context.pages:
                        if "seller.wildberries.ru" in candidate.url:
                            page = candidate
                            break
                    if page:
                        break
                if page is None:
                    raise RuntimeError(
                        "Не найден кабинет Wildberries в специальном Chrome. "
                        "Запусти Chrome и войди в кабинет продавца."
                    )

                base_url = "https://seller.wildberries.ru/discount-and-prices/main-table"
                for category, prefix in PRICE_PROMO_SEARCH_PREFIXES.items():
                    await page.goto(
                        f"{base_url}?search={prefix}",
                        wait_until="domcontentloaded", timeout=45000
                    )

                    # Читаем только первый видимый ценовой span из колонки акции.
                    # Остальные карточки не обходим и диапазоны не агрегируем.
                    promo_text = ""
                    for _ in range(30):
                        promo_text = await page.evaluate(r'''() => {
                            const nodes = [...document.querySelectorAll('span[class~="-FI7eGaR-b"]')];
                            for (const node of nodes) {
                                const rect = node.getBoundingClientRect();
                                const style = window.getComputedStyle(node);
                                if (!rect.width || !rect.height ||
                                    style.visibility === 'hidden' ||
                                    style.display === 'none') continue;
                                const value = (node.innerText || node.textContent || '')
                                    .replace(/[\u00a0\u202f]/g, ' ')
                                    .replace(/\\s+/g, ' ')
                                    .trim();
                                if (/до\s*[\d\s]+(?:[,.]\d{1,2})?\s*[–—-]\s*[\d\s]+(?:[,.]\d{1,2})?\s*(?:₽|руб)/i.test(value) ||
                                    /до\s*[\d\s]+(?:[,.]\d{1,2})?\s*(?:₽|руб)/i.test(value)) {
                                    return value;
                                }
                            }
                            return '';
                        }''')
                        if promo_text:
                            break
                        await page.wait_for_timeout(500)

                    if promo_text:
                        result[category] = promo_text
                        log(f"Цены участия WB: {category} — первый товар: {promo_text}")
                    else:
                        result[category] = None
                        log(
                            f"Цены участия WB: у первого товара категории {category} "
                            f"не найден span -FI7eGaR-b ({prefix})"
                        )
                return result

        try:
            result = asyncio.run(run())
        except Exception as exc:
            error = f"{type(exc).__name__}: {exc}"

        def finish():
            globals()["_wb_promo_sync_running"] = False
            if error:
                for variable in price_promo_display_vars.values():
                    if variable.get() == "Загрузка…":
                        variable.set("Ошибка чтения")
                log("Цены участия WB: чтение не завершено — " + error)
                messagebox.showerror("Цены участия WB", error, parent=history_frame)
                return

            from datetime import datetime
            globals()["price_promo_last_sync"] = datetime.now().strftime("%d.%m.%Y %H:%M")
            updated = 0
            for category, variable in price_promo_display_vars.items():
                value = result.get(category)
                if not value:
                    variable.set("Нет значения у первого товара")
                    continue
                # Показываем исходный текст WB без расчётов и агрегации.
                variable.set(value)
                updated += 1

            log(
                f"Цены участия WB: прочитаны первые товары · категорий с данными: "
                f"{updated}/{len(PRICE_PROMO_SEARCH_PREFIXES)} · {price_promo_last_sync}"
            )
            if updated == 0:
                messagebox.showwarning(
                    "Цены участия в акциях",
                    "Не удалось прочитать цену из span -FI7eGaR-b. "
                    "Проверь, что в кабинете WB отображается таблица с товарами.",
                    parent=history_frame,
                )

        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()


def prepare_wb_prices_file():
    """Записывает сохранённые проценты каждой категории в копию исходного WB Excel."""
    discounts = {}
    try:
        for category, variable in price_discount_vars.items():
            raw = variable.get().strip().replace(",", ".")
            if raw == "":
                discounts[category] = None
                continue
            value = float(raw)
            if not value.is_integer() or not 0 <= value <= 95:
                raise ValueError(f"{category}: укажи целый процент от 0 до 95 или оставь поле пустым.")
            discounts[category] = int(value)
    except (ValueError, TypeError) as exc:
        messagebox.showerror("Проверь скидки", str(exc))
        return

    summary = "\n".join(
        f"{category}: {'из Excel (столбец K)' if discounts.get(category) is None else str(discounts[category]) + '%'}"
        for category in PRICE_DISCOUNT_UI_CATEGORIES
    )
    if not messagebox.askyesno(
        "Подготовить Excel для Wildberries",
        "В исходном файле ничего не изменится. Будет создана отдельная копия, "
        "где скидка каждой категории будет записана в колонку L.\n\n"
        + summary + "\n\nПродолжить?"
    ):
        return
    save_price_discount_settings()
    apply_categories_discount(PRICE_DISCOUNT_UI_CATEGORIES, discounts)



tk.Button(
    price_category_controls,
    text="ПОДГОТОВИТЬ EXCEL ДЛЯ WB",
    command=prepare_wb_prices_file,
    bg="#8B2EFF", fg="white",
    activebackground="#7625D8", activeforeground="white",
    font=("Segoe UI", 9, "bold"),
).grid(row=len(PRICE_DISCOUNT_UI_CATEGORIES) + 1, column=0, columnspan=4,
       sticky="e", padx=4, pady=(8, 3), ipadx=8, ipady=4)


# ===== STOCK BLOCK =====
stock_info_var = tk.StringVar(
    value="STOCK\nExcel: не выбран\nСтрок: 0\nОстаток: 111"
)

stock_info = tk.Label(
    stock_frame,
    textvariable=stock_info_var,
    justify="left"
)
stock_info.pack(pady=10, anchor="w")

stock_status = tk.Label(
    stock_frame,
    text="STOCK: ожидание",
    justify="left"
)
stock_status.pack(pady=5, anchor="w")


def update_stock_info(text):
    try:
        stock_info_var.set(text)
    except:
        pass


stock_import_button = tk.Button(
    stock_frame,
    text="📂 ВЫБРАТЬ EXCEL С БАРКОДАМИ",
    width=0,
    command=choose_stock_excel
)
stock_import_button.pack(fill="x", padx=8, pady=5)
_wb_fit_button_to_parent(stock_import_button, stock_frame, side_padding=40)

stock_file_label = tk.Label(stock_frame, text="Файл не выбран")
stock_file_label.pack()

stock_qty_frame = tk.Frame(stock_frame)
stock_qty_frame.pack(pady=5)

tk.Label(stock_qty_frame, text="Количество остатков:").pack(side="left")
stock_qty_var = tk.StringVar(value="111")
tk.Entry(
    stock_qty_frame,
    textvariable=stock_qty_var,
    width=8
).pack(side="left", padx=5)

stock_actions_frame = tk.Frame(stock_frame, bg=PANEL)
stock_actions_frame.pack(fill="x", pady=6)

tk.Button(
    stock_actions_frame,
    text="📄 СОЗДАТЬ STOCK",
    width=35,
    command=create_stock_file
).pack(pady=5)

tk.Button(
    stock_actions_frame,
    text="⬆ ЗАГРУЗИТЬ STOCK НА WB",
    width=35,
    command=upload_stock_to_wb
).pack(pady=5)

# Статус Chrome показывается только в верхнем индикаторе
chrome_status = chrome_top_status

# ===== TELEGRAM BOT: безопасное хранение настроек и тестовое сообщение =====
TELEGRAM_CREDENTIAL_SERVICE = "WB_Loader_Telegram"
TELEGRAM_TOKEN_KEY = "bot_token"
TELEGRAM_CHAT_KEY = "chat_id"

telegram_token_var = tk.StringVar(value="")
telegram_chat_var = tk.StringVar(value="")
telegram_status_var = tk.StringVar(value="Настройте токен бота и Chat ID")

def _telegram_keyring():
    try:
        import keyring
        return keyring
    except Exception as exc:
        raise RuntimeError(
            "Для безопасного хранения токена установите keyring:\\n"
            f"{sys.executable} -m pip install keyring"
        ) from exc

def _telegram_saved_values():
    kr = _telegram_keyring()
    return (
        kr.get_password(TELEGRAM_CREDENTIAL_SERVICE, TELEGRAM_TOKEN_KEY) or "",
        kr.get_password(TELEGRAM_CREDENTIAL_SERVICE, TELEGRAM_CHAT_KEY) or "",
    )

def telegram_save_settings():
    token = telegram_token_var.get().strip()
    chat_id = telegram_chat_var.get().strip()
    if not token or not chat_id:
        messagebox.showwarning("Бот Telegram", "Укажи токен бота и Chat ID.", parent=telegram_frame)
        return
    try:
        kr = _telegram_keyring()
        kr.set_password(TELEGRAM_CREDENTIAL_SERVICE, TELEGRAM_TOKEN_KEY, token)
        kr.set_password(TELEGRAM_CREDENTIAL_SERVICE, TELEGRAM_CHAT_KEY, chat_id)
        telegram_token_var.set("")
        telegram_status_var.set("Настройки сохранены в системном хранилище Windows")
        log("Telegram: настройки бота сохранены в системном хранилище.")
        messagebox.showinfo(
            "Бот Telegram",
            "Настройки сохранены безопасно. Токен очищен из поля ввода.",
            parent=telegram_frame,
        )
    except Exception as exc:
        messagebox.showerror("Бот Telegram", str(exc), parent=telegram_frame)

def telegram_send_test():
    try:
        token, chat_id = _telegram_saved_values()
        if not token or not chat_id:
            raise RuntimeError("Сначала сохрани токен бота и Chat ID.")
    except Exception as exc:
        messagebox.showwarning("Бот Telegram", str(exc), parent=telegram_frame)
        return

    telegram_status_var.set("Отправляю тестовое сообщение…")

    def worker():
        result = None
        error = None
        try:
            import urllib.request
            payload = json.dumps({
                "chat_id": chat_id,
                "text": "✅ Бот WB Loader подключён. Тестовое сообщение успешно отправлено."
            }).encode("utf-8")
            request = urllib.request.Request(
                f"https://api.telegram.org/bot{token}/sendMessage",
                data=payload,
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(request, timeout=20) as response:
                result = json.loads(response.read().decode("utf-8"))
            if not result.get("ok"):
                raise RuntimeError(str(result))
        except Exception as exc:
            error = str(exc)

        def finish():
            if error:
                telegram_status_var.set("Ошибка отправки теста")
                log(f"Telegram: ошибка тестового сообщения: {error}")
                messagebox.showerror("Бот Telegram", error, parent=telegram_frame)
            else:
                telegram_status_var.set("Подключение проверено — тест доставлен")
                log("Telegram: тестовое сообщение успешно отправлено.")
                messagebox.showinfo("Бот Telegram", "Тестовое сообщение отправлено.", parent=telegram_frame)
        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()

telegram_intro = tk.Label(
    telegram_frame,
    text=("Подключи Telegram-бота: он сможет отправлять уведомления о заказах. "
          "Токен хранится в системном хранилище Windows, а не в файле программы."),
    justify="left", anchor="w", wraplength=760, bg=PANEL, fg=GRAY,
)
telegram_intro.pack(fill="x", pady=(4, 12))

tk.Label(telegram_frame, text="Токен бота (получи у @BotFather):", bg=PANEL, fg=WHITE).pack(anchor="w")
tk.Entry(
    telegram_frame, textvariable=telegram_token_var, show="•",
    bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat"
).pack(fill="x", pady=(3, 10), ipady=6)

tk.Label(telegram_frame, text="Chat ID (куда присылать уведомления):", bg=PANEL, fg=WHITE).pack(anchor="w")
tk.Entry(
    telegram_frame, textvariable=telegram_chat_var,
    bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat"
).pack(fill="x", pady=(3, 10), ipady=6)

telegram_actions = tk.Frame(telegram_frame, bg=PANEL)
telegram_actions.pack(fill="x", pady=4)
tk.Button(
    telegram_actions, text="💾 СОХРАНИТЬ НАСТРОЙКИ",
    command=telegram_save_settings, padx=12, pady=7,
).pack(side="left", padx=(0, 8))
tk.Button(
    telegram_actions, text="✉ ОТПРАВИТЬ ТЕСТ",
    command=telegram_send_test, padx=12, pady=7,
).pack(side="left")

tk.Label(
    telegram_frame, textvariable=telegram_status_var,
    bg=PANEL, fg=GREEN, anchor="w", justify="left",
).pack(fill="x", pady=(10, 4))

tk.Label(
    telegram_frame,
    text=("Здесь собраны настройки Telegram и управление заказами типографии в одном месте."),
    bg=PANEL, fg=GRAY, anchor="w", justify="left", wraplength=760,
).pack(fill="x", pady=(6, 4))

# Если настройки уже сохранены, показываем только факт наличия — сам токен не раскрываем.
try:
    _saved_tg_token, _saved_tg_chat = _telegram_saved_values()
    if _saved_tg_token and _saved_tg_chat:
        telegram_status_var.set("Ранее сохранённые настройки найдены · токен скрыт")
except Exception:
    pass


# ===== ОТДЕЛЬНЫЙ API WILDBERRIES: УПРАВЛЕНИЕ НАЗВАНИЯМИ КАРТОЧЕК =====
# Используется персональный токен категории «Контент». Токен хранится только
# в Windows Credential Manager (keyring), не в JSON и не в журнале программы.
WB_CONTENT_API_BASE = "https://content-api.wildberries.ru"
WB_API_CREDENTIAL_SERVICE = "WB_Loader_Wildberries_Content"
WB_API_CREDENTIAL_USER = "personal_content_token"
WB_API_CREDENTIAL_USER_2 = "personal_content_token_ip2"
WB_ACCOUNT_1 = "ИП 1 (Мальгин)"
WB_ACCOUNT_2 = "ИП 2 (Митрофанова)"
WB_ACCOUNT_VALUES = (WB_ACCOUNT_1, WB_ACCOUNT_2)

def _wb_api_account_settings_path():
    base = os.environ.get("APPDATA") or str(Path.home())
    folder = Path(base) / "WBLoader" / "settings"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "active_wb_account.json"

def _wb_api_saved_account():
    try:
        data = json.loads(_wb_api_account_settings_path().read_text(encoding="utf-8"))
        return data.get("account") if data.get("account") in WB_ACCOUNT_VALUES else WB_ACCOUNT_1
    except Exception:
        return WB_ACCOUNT_1

wb_api_account_var = tk.StringVar(value=_wb_api_saved_account())
wb_api_token2_var = tk.StringVar(value="")
_wb_api_cards = {}          # nmID -> полный исходный объект карточки
_wb_api_running = False
_wb_photo_stop_event = threading.Event()
_wb_photo_worker_thread = None

wb_api_frame = section_frame("  🟣  API WB — фото и значения")
wb_api_token_var = tk.StringVar(value="")
wb_api_status_var = tk.StringVar(value="Токен не подключён")
wb_api_filter_var = tk.StringVar(value="")
wb_api_count_var = tk.StringVar(value="Карточек не загружено")
wb_api_prefix_var = tk.StringVar(value="Все артикулы")
wb_api_color_var = tk.StringVar(value="Все цвета")  # /WH = white, /BL = black
_wb_api_sort_state = {"column": "vendorCode", "reverse": False}
_wb_api_progress_var = tk.StringVar(value="Ожидание загрузки")


def _wb_api_keyring():
    try:
        import keyring
        return keyring
    except Exception as exc:
        raise RuntimeError(
            "Для безопасного хранения токена установите keyring:\n"
            f"{sys.executable} -m pip install keyring"
        ) from exc


def _wb_api_get_token(account=None):
    """Return the WB token for the currently selected seller account (IP)."""
    kr = _wb_api_keyring()
    selected = account or wb_api_account_var.get()
    username = WB_API_CREDENTIAL_USER_2 if str(selected).startswith("ИП 2") else WB_API_CREDENTIAL_USER
    token = kr.get_password(WB_API_CREDENTIAL_SERVICE, username)
    # Legacy token migration applies only to the first account; never copy it
    # into account 2, otherwise requests could go to the wrong seller cabinet.
    if not token and username == WB_API_CREDENTIAL_USER:
        token = kr.get_password(WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER)
        if token:
            kr.set_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER, token)
            try:
                kr.delete_password(WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER)
            except Exception:
                pass
    if not token:
        raise RuntimeError(f"Для {selected} токен WB ещё не сохранён. Откройте «Общие настройки» и добавьте токен этого ИП.")
    return token


def wb_api_update_token_indicator():
    """Show presence of both saved tokens; this does not validate them with WB."""
    try:
        kr = _wb_api_keyring()
        first = bool(kr.get_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER) or kr.get_password(WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER))
        second = bool(kr.get_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER_2))
    except Exception:
        first = second = False
    text = f"Мальгин: {'подключён' if first else 'нет токена'}  ·  Митрофанова: {'подключён' if second else 'нет токена'}"
    wb_api_token_indicator.config(text=text, fg=GREEN if first or second else RED)


def wb_api_save_token():
    token = wb_api_token_var.get().strip()
    if not token:
        messagebox.showwarning("Токен WB", "Вставьте токен Wildberries.", parent=settings_frame)
        return
    try:
        kr = _wb_api_keyring()
        kr.set_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER, token)
        # Единственный WB-токен хранится в одном месте. Удаляем старую копию FBS.
        try:
            kr.delete_password(WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER)
        except Exception:
            pass
        wb_api_token_var.set("")
        wb_api_status_var.set("Единый токен сохранён для всех модулей Wildberries")
        wb_api_update_token_indicator()
        try:
            _wb_fbs_update_indicator()
        except Exception:
            pass
        log("WB API: единый токен сохранён в Windows Credential Manager (значение скрыто)")
        messagebox.showinfo("Токен WB", "Единый токен сохранён в системном хранилище Windows. Его значение не записано в файлы. Все WB-модули используют эту запись.", parent=settings_frame)
    except Exception as exc:
        messagebox.showerror("Токен WB", f"Не удалось безопасно сохранить токен:\n{exc}", parent=settings_frame)


def wb_api_save_token2():
    token = wb_api_token2_var.get().strip()
    if not token:
        messagebox.showwarning("Токен WB · Митрофанова", "Вставьте токен второго ИП.", parent=settings_frame)
        return
    try:
        _wb_api_keyring().set_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER_2, token)
        wb_api_token2_var.set("")
        wb_api_status_var.set("Токен второго ИП сохранён в системном хранилище Windows")
        wb_api_update_token_indicator()
        log("WB API: токен ИП 2 сохранён в Windows Credential Manager (значение скрыто)")
        messagebox.showinfo("Токен WB · Митрофанова", "Токен второго ИП сохранён защищённо. Он не записывается в файлы программы.", parent=settings_frame)
    except Exception as exc:
        messagebox.showerror("Токен WB · ИП 2", f"Не удалось сохранить токен:\n{exc}", parent=settings_frame)


def wb_api_delete_token2():
    try:
        try:
            _wb_api_keyring().delete_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER_2)
        except Exception:
            pass
        wb_api_status_var.set("Токен ИП 2 удалён или ранее не был сохранён")
        wb_api_update_token_indicator()
        log("WB API: токен ИП 2 удалён из Windows Credential Manager")
        messagebox.showinfo("Токен WB · ИП 2", "Токен второго ИП удалён из системного хранилища Windows.", parent=settings_frame)
    except Exception as exc:
        messagebox.showerror("Токен WB · ИП 2", str(exc), parent=settings_frame)


def wb_api_delete_token():
    try:
        kr = _wb_api_keyring()
        for service, username in (
            (WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER),
            (WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER),  # очистка старой копии
        ):
            try:
                kr.delete_password(service, username)
            except Exception:
                pass
        try:
            _wb_fbs_update_indicator()
        except Exception:
            pass
        wb_api_status_var.set("Токен удалён или ранее не был сохранён")
        wb_api_update_token_indicator()
        log("WB API: сохранённый токен удалён из Windows Credential Manager")
        messagebox.showinfo("Токен WB", "Сохранённый токен удалён из системного хранилища Windows.", parent=settings_frame)
    except Exception as exc:
        messagebox.showerror("Токен WB", str(exc), parent=settings_frame)


def _wb_api_request(method, path, token, payload=None, timeout=60):
    import urllib.request
    import urllib.error
    url = WB_CONTENT_API_BASE + path
    body = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    headers = {"Authorization": token, "Accept": "application/json"}
    if body is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read().decode("utf-8-sig", errors="replace")
            return json.loads(raw) if raw.strip() else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:2500]
        if exc.code == 401:
            hint = "Проверьте токен: он неверен, отозван или истёк."
        elif exc.code == 403:
            hint = "У токена нет нужных прав. Проверьте категории «Контент», «Маркетплейс» и «Цены и скидки» и доступ «Чтение и запись»."
        elif exc.code == 429:
            hint = "WB ограничил частоту запросов."
        else:
            hint = f"HTTP {exc.code}."
        rate_headers = []
        if exc.code == 429:
            for header_name in ("X-Ratelimit-Retry", "X-Ratelimit-Reset", "Retry-After", "X-Ratelimit-Limit"):
                header_value = exc.headers.get(header_name) if exc.headers else None
                if header_value:
                    rate_headers.append(f"{header_name}={header_value}")
        suffix = ("\\nЛимиты WB: " + "; ".join(rate_headers)) if rate_headers else ""
        raise RuntimeError(f"{hint}\nОтвет WB: {detail}{suffix}") from exc
    except Exception as exc:
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError(f"Ошибка соединения с WB API: {exc}") from exc


def _wb_api_fetch_all_cards(
    token,
    progress_callback=None,
    vendor_prefix="",
    start_cursor=None,
    return_cursor=False,
):
    """Fetch full or incremental cards using WB's documented updatedAt/nmID cursor."""
    prefix = str(vendor_prefix or "").strip().upper()

    if start_cursor is not None:
        if (
            not isinstance(start_cursor, dict)
            or not start_cursor.get("updatedAt")
            or start_cursor.get("nmID") is None
        ):
            raise RuntimeError("Локальный курсор WB повреждён. Выполните полную синхронизацию каталога.")
        if prefix:
            raise RuntimeError("Инкрементальная синхронизация поддерживается только для полного каталога.")

    def fetch_pages(use_text_search):
        cards_by_nm = {}
        cursor = {"limit": 100}
        if start_cursor:
            cursor.update({
                "updatedAt": start_cursor["updatedAt"],
                "nmID": start_cursor["nmID"],
            })
        pages = 0
        seen_cursors = set()
        if start_cursor:
            seen_cursors.add((str(start_cursor["updatedAt"]), str(start_cursor["nmID"])))
        last_cursor = (
            {"updatedAt": start_cursor["updatedAt"], "nmID": start_cursor["nmID"]}
            if start_cursor else None
        )

        for _ in range(1000):
            api_filter = {"withPhoto": -1}
            settings = {
                "sort": {"ascending": True},
                "filter": api_filter,
                "cursor": dict(cursor),
            }
            if prefix and use_text_search:
                settings["vendorCode"] = prefix

            payload = {"settings": settings}
            answer = None
            page_number = pages + 1
            cursor_description = (
                f"updatedAt={cursor.get('updatedAt')}, nmID={cursor.get('nmID')}"
                if cursor.get("updatedAt") or cursor.get("nmID") is not None
                else "первая страница"
            )
            retry_delays = (2, 5, 10)
            for attempt in range(1, len(retry_delays) + 2):
                try:
                    answer = _wb_api_request(
                        "POST", "/content/v2/get/cards/list", token, payload, timeout=60
                    )
                    break
                except Exception as exc:
                    match = re.search(r"\bHTTP\s+(500|502|503|504)\b", str(exc), re.IGNORECASE)
                    if not match:
                        raise
                    status_code = match.group(1)
                    if attempt > len(retry_delays):
                        log(
                            f"WB API cards/list: окончательная ошибка сервера · "
                            f"HTTP {status_code} · страница {page_number} · "
                            f"попыток {attempt} · {cursor_description} · {exc}"
                        )
                        raise RuntimeError(
                            f"Wildberries вернул HTTP {status_code} при загрузке каталога.\n"
                            f"Страница: {page_number}. Выполнено попыток: {attempt}.\n"
                            f"Курсор: {cursor_description}.\n\n"
                            "Это внутренняя ошибка Content API WB. Частичный каталог не сохранён.\n"
                            f"Последний ответ: {exc}"
                        ) from exc
                    delay = retry_delays[attempt - 1]
                    log(
                        f"WB API cards/list: временная ошибка HTTP {status_code} · "
                        f"страница {page_number} · попытка {attempt}/{len(retry_delays)+1} · "
                        f"повтор через {delay} сек. · {cursor_description}"
                    )
                    if progress_callback:
                        try:
                            progress_callback(
                                len(cards_by_nm), page_number, 0,
                                f"HTTP {status_code} · повтор {attempt}/{len(retry_delays)+1} через {delay} сек."
                            )
                        except Exception:
                            pass
                    time.sleep(delay)

            if not isinstance(answer, dict):
                raise RuntimeError("WB API вернул неожиданный формат списка карточек.")
            if answer.get("error") is True:
                raise RuntimeError(
                    "WB Content API вернул ошибку в JSON-ответе: "
                    + str(answer.get("errorText") or answer.get("additionalErrors") or answer)
                )

            batch = answer.get("cards", [])
            if not isinstance(batch, list):
                raise RuntimeError("WB API вернул неожиданный формат списка карточек.")

            raw_count = len(batch)
            page_cursor = answer.get("cursor") or {}
            page_total = int(page_cursor.get("total") or raw_count)

            for item in batch:
                if not isinstance(item, dict) or item.get("nmID") is None:
                    continue
                vendor = str(item.get("vendorCode", "")).strip().upper()
                if prefix and not vendor.startswith(prefix):
                    continue
                # Assignment by nmID intentionally replaces an earlier copy if
                # WB returns the same listing again after its updatedAt changes.
                cards_by_nm[str(item["nmID"])] = item

            pages += 1
            phase = (
                "инкрементальная синхронизация" if start_cursor else
                ("поиск WB по vendorCode" if use_text_search else
                 ("полный каталог с локальным фильтром " + prefix if prefix else "полный каталог"))
            )
            if progress_callback:
                try:
                    progress_callback(len(cards_by_nm), pages, raw_count, phase)
                except TypeError:
                    progress_callback(len(cards_by_nm), pages, raw_count)

            if raw_count:
                updated_at = page_cursor.get("updatedAt")
                nm_id = page_cursor.get("nmID")
                if not updated_at or nm_id is None:
                    if return_cursor:
                        raise RuntimeError(
                            "WB вернул карточки без cursor.updatedAt/cursor.nmID. "
                            "Курсор синхронизации не сохранён, чтобы не потерять изменения."
                        )
                else:
                    cursor_key = (str(updated_at), str(nm_id))
                    if cursor_key in seen_cursors:
                        raise RuntimeError(
                            "WB повторил курсор на непустой странице. "
                            "Синхронизация остановлена, предыдущий локальный каталог сохранён."
                        )
                    seen_cursors.add(cursor_key)
                    last_cursor = {"updatedAt": updated_at, "nmID": nm_id}

            # WB documents cursor.total as the count in this page, not the
            # catalogue total. Continue while the page is full.
            if raw_count < 100 or page_total < 100 or not batch:
                break

            if not last_cursor:
                raise RuntimeError(
                    "WB не вернул курсор следующей страницы. "
                    "Загрузка остановлена, чтобы не показать неполный каталог как полный."
                )

            next_cursor = {
                "limit": 100,
                "updatedAt": last_cursor["updatedAt"],
                "nmID": last_cursor["nmID"],
            }
            cursor = next_cursor
            time.sleep(0.65)
        else:
            raise RuntimeError("Достигнут защитный предел в 1000 страниц WB API.")

        return list(cards_by_nm.values()), pages, last_cursor

    if not prefix:
        cards, _pages, last = fetch_pages(False)
        return (cards, last) if return_cursor else cards

    cards, _pages, last = fetch_pages(True)
    return (cards, last) if return_cursor else cards


def _wb_api_merge_incremental_cards(existing_cards, changed_cards):
    """Upsert WB changes by nmID while retaining local, not-yet-sent editor state."""
    merged = {
        str(card.get("nmID")): dict(card)
        for card in existing_cards
        if isinstance(card, dict) and card.get("nmID") is not None
    }
    for incoming in changed_cards:
        if not isinstance(incoming, dict) or incoming.get("nmID") is None:
            continue
        key = str(incoming["nmID"])
        updated = dict(incoming)
        previous = merged.get(key, {})
        for local_key, local_value in previous.items():
            if str(local_key).startswith("_wb_loader_"):
                updated[local_key] = local_value
        merged[key] = updated
    return list(merged.values())


def _wb_api_refresh_tree():
    query = wb_api_filter_var.get().strip().casefold()
    prefix_filter = wb_api_prefix_var.get()
    color_filter = wb_api_color_var.get()
    # Полный список семейств артикулов, которые должны быть доступны
    # в фильтре каталога WB. NA- — наклейки, KLEY- — отдельная линейка.
    prefixes = ("FU-", "WP-", "SB-", "SHO-", "NA-", "KLEY-")
    wanted_prefix = prefix_filter if prefix_filter in prefixes else None
    for item in wb_api_tree.get_children():
        wb_api_tree.delete(item)
    rows = []
    for nm_id, card in _wb_api_cards.items():
        vendor = str(card.get("vendorCode", ""))
        title = str(card.get("title", ""))
        subject = str(card.get("subjectName", ""))
        pending = str(card.get("_wb_loader_new_title", title))
        haystack = f"{nm_id} {vendor} {title} {pending} {subject}".casefold()
        if query and query not in haystack:
            continue
        upper_vendor = vendor.strip().upper()
        if wanted_prefix and not upper_vendor.startswith(wanted_prefix):
            continue
        if prefix_filter == "Другие" and any(upper_vendor.startswith(p) for p in prefixes):
            continue
        if color_filter in ("/WH", "/BL"):
            if not re.search(r"/" + re.escape(color_filter[1:]) + r"(?:$|[^A-Z0-9])", upper_vendor):
                continue
        rows.append((nm_id, vendor, title, pending, "Изменено" if (pending != title or card.get("_wb_loader_pending_fields")) else ""))
    col = _wb_api_sort_state["column"]
    index = {"nmID": 0, "vendorCode": 1, "title": 2, "new_title": 3, "status": 4}.get(col, 1)
    rows.sort(key=lambda row: str(row[index]).casefold(), reverse=_wb_api_sort_state["reverse"])
    for nm_id, vendor, title, pending, status in rows:
        wb_api_tree.insert("", "end", iid=str(nm_id), values=(nm_id, vendor, title, pending, status))
    changed_count = sum(1 for c in _wb_api_cards.values()
                        if c.get("_wb_loader_pending_fields") or
                        c.get("_wb_loader_new_title", c.get("title", "")) != c.get("title", ""))
    wb_api_count_var.set(f"Показано: {len(rows)} из {len(_wb_api_cards)} · изменено: {changed_count}")


def _wb_api_sort_by(column):
    if _wb_api_sort_state["column"] == column:
        _wb_api_sort_state["reverse"] = not _wb_api_sort_state["reverse"]
    else:
        _wb_api_sort_state["column"] = column
        _wb_api_sort_state["reverse"] = False
    _wb_api_refresh_tree()


def wb_api_export_selected_table():
    """Export selected catalogue cards with user-selected columns to one XLSX."""
    selected = list(_wb_api_selected_nm_ids())
    if not selected:
        messagebox.showwarning(
            "Скачать таблицу со значениями",
            "Сначала выделите товары в таблице.\nМожно выбрать несколько через Ctrl или диапазон через Shift.",
            parent=wb_api_frame,
        )
        return

    active_cards = _wb_api_active_cards()
    selected_cards = [(str(nm_id), active_cards.get(str(nm_id))) for nm_id in selected]
    selected_cards = [(nm_id, card) for nm_id, card in selected_cards if isinstance(card, dict)]
    if not selected_cards:
        messagebox.showwarning("Экспорт товаров", "Не удалось найти выбранные карточки в каталоге.", parent=wb_api_frame)
        return

    dialog = tk.Toplevel(root)
    dialog.title("Скачать таблицу со значениями")
    dialog.configure(bg=PANEL)
    dialog.transient(root)
    dialog.grab_set()
    dialog.resizable(False, False)
    tk.Label(dialog, text="Какие данные включить в Excel?", bg=PANEL, fg=WHITE,
             font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=18, pady=(16, 5))
    tk.Label(dialog, text=f"Выбрано карточек: {len(selected_cards)} · размерные позиции будут отдельными строками",
             bg=PANEL, fg=GRAY, font=("Segoe UI", 9)).pack(anchor="w", padx=18, pady=(0, 12))

    fields = [
        ("vendor", "Артикул продавца", True),
        ("color", "Цвет", True),
        ("barcode", "Баркод", True),
        ("size", "Размер", True),
        ("russian_size", "Российский размер", True),
        ("nmID", "Артикул WB (nmID)", False),
        ("title", "Название товара", False),
    ]
    choices = {}
    grid = tk.Frame(dialog, bg=PANEL)
    grid.pack(fill="x", padx=18)
    for index, (key, label, default) in enumerate(fields):
        var = tk.BooleanVar(value=default)
        choices[key] = var
        tk.Checkbutton(
            grid, text=label, variable=var, bg=PANEL, fg=WHITE,
            activebackground=PANEL, activeforeground=WHITE,
            selectcolor=PANEL_3, font=("Segoe UI", 10), anchor="w"
        ).grid(row=index // 2, column=index % 2, sticky="w", padx=(0, 22), pady=4)
    for col in range(2):
        grid.grid_columnconfigure(col, weight=1)

    button_row = tk.Frame(dialog, bg=PANEL)
    button_row.pack(fill="x", padx=18, pady=16)

    def export_now():
        chosen = [key for key, _, _ in fields if choices[key].get()]
        if not chosen:
            messagebox.showwarning("Экспорт", "Отметьте хотя бы одно поле.", parent=dialog)
            return
        dest = filedialog.asksaveasfilename(
            parent=dialog, title="Сохранить таблицу товаров",
            initialfile="WB_selected_values.xlsx", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not dest:
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter

            def values_as_text(value):
                if value is None:
                    return []
                if isinstance(value, (str, int, float)):
                    value = [value]
                if not isinstance(value, (list, tuple, set)):
                    return []
                result = []
                for item in value:
                    if isinstance(item, dict):
                        item = item.get("name") or item.get("value") or item.get("Наименование")
                    if isinstance(item, (list, tuple, set)):
                        result.extend(values_as_text(item))
                    elif item is not None and str(item).strip():
                        result.append(str(item).strip())
                return result

            headers_by_key = {key: label for key, label, _ in fields}
            book = Workbook()
            sheet = book.active
            sheet.title = "Данные товаров"
            sheet.append([headers_by_key[key] for key in chosen])
            exported_rows = 0
            barcode_count = 0
            missing_barcodes = []

            for nm_id, card in selected_cards:
                vendor = str(card.get("vendorCode", "")).strip()
                title = str(card.get("title", "")).strip()
                color_values = values_as_text(card.get("colors"))
                if not color_values:
                    for characteristic in card.get("characteristics", []) or []:
                        if not isinstance(characteristic, dict):
                            continue
                        char_name = str(characteristic.get("name", "")).strip().casefold().replace("ё", "е")
                        if "цвет" in char_name:
                            color_values = values_as_text(characteristic.get("value"))
                            if color_values:
                                break
                color = ", ".join(dict.fromkeys(color_values))
                if not color:
                    suffix = vendor.rsplit("/", 1)[-1].strip().upper() if "/" in vendor else ""
                    color = {"BL": "черный", "WH": "белый"}.get(suffix, "")

                variants = []
                for size_obj in card.get("sizes") or []:
                    if not isinstance(size_obj, dict):
                        continue
                    seller_size = str(size_obj.get("techSize") or "").strip()
                    russian_size = str(size_obj.get("wbSize") or "").strip()
                    skus = size_obj.get("skus") or []
                    if isinstance(skus, (str, int, float)):
                        skus = [skus]
                    valid_skus = [str(sku).strip() for sku in skus if sku is not None and str(sku).strip()]
                    if valid_skus:
                        for barcode in valid_skus:
                            variants.append({"barcode": barcode, "size": seller_size, "russian_size": russian_size})
                    else:
                        variants.append({"barcode": "", "size": seller_size, "russian_size": russian_size})

                # Product-only export remains possible for cards with no size variants.
                if not variants:
                    variants = [{"barcode": "", "size": "", "russian_size": ""}]
                if not any(v["barcode"] for v in variants):
                    missing_barcodes.append(vendor or nm_id)

                for variant in variants:
                    values = {
                        "vendor": vendor,
                        "color": color,
                        "barcode": variant["barcode"],
                        "size": variant["size"],
                        "russian_size": variant["russian_size"],
                        "nmID": nm_id,
                        "title": title,
                    }
                    sheet.append([values[key] for key in chosen])
                    exported_rows += 1
                    if variant["barcode"]:
                        barcode_count += 1

            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    cell.number_format = "@"
                    cell.alignment = Alignment(vertical="top")
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="6424C8")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            width_map = {"vendor": 26, "color": 18, "barcode": 20, "size": 16,
                         "russian_size": 20, "nmID": 20, "title": 62}
            for index, key in enumerate(chosen, 1):
                sheet.column_dimensions[get_column_letter(index)].width = width_map.get(key, 18)
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            book.save(dest)
            book.close()
            summary = f"Экспортировано строк: {exported_rows}\nКарточек выбрано: {len(selected_cards)}\nБаркодов: {barcode_count}"
            if missing_barcodes:
                summary += f"\nКарточек без баркодов: {len(missing_barcodes)}"
            dialog.destroy()
            messagebox.showinfo("Экспорт завершён", summary + f"\n\nФайл сохранён:\n{dest}", parent=wb_api_frame)
            log(f"WB API: экспорт таблицы; карточек={len(selected_cards)}; строк={exported_rows}; файл={dest}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", f"Не удалось создать Excel-файл:\n{exc}", parent=dialog)

    tk.Button(button_row, text="Скачать Excel", command=export_now, bg=PURPLE, fg=WHITE,
              relief="flat", padx=18, pady=8).pack(side="right")
    tk.Button(button_row, text="Отмена", command=dialog.destroy, bg=PANEL_3, fg=WHITE,
              relief="flat", padx=16, pady=8).pack(side="right", padx=(0, 8))
    dialog.update_idletasks()
    dialog.geometry(f"560x310+{max(0, root.winfo_rootx() + (root.winfo_width()-560)//2)}+{max(0, root.winfo_rooty() + (root.winfo_height()-310)//2)}")



# ===== WB API: загрузка фотографий по артикулу продавца =====
_WB_PHOTO_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif"}


def _wb_photo_match_vendor_code(vendor_code):
    """Разбирает распространённые артикулы WB, не привязываясь к mugr.

    Поддерживает старые коды вида Sb-mugr1/bl, а также семейства FU/WP/SB/SHO/NA
    из раздела «Поставка фото». Возвращает словарь с кодом, цветом и числовым
    окончанием; если формат неизвестен, сам код всё равно используется для
    точного поиска файла.
    """
    raw = str(vendor_code or "").strip()
    normalized = re.sub(r"\s+", "", raw).upper()
    match = re.search(r"/([A-ZА-Я]+)$", normalized)
    color = match.group(1) if match else ""
    base = normalized[:match.start()] if match else normalized
    number_match = re.search(r"(\d+)$", base)
    number = int(number_match.group(1)) if number_match else None
    prefix_match = re.match(r"^(FU|WP|SB|SHO|NA|KLEY)-(.+)$", base)
    short_code = prefix_match.group(2) if prefix_match else base
    return {"raw": raw, "normalized": normalized, "base": base,
            "color": color, "number": number, "short_code": short_code,
            "family": prefix_match.group(1) if prefix_match else ""}


def _wb_photo_find_local_file(folder, vendor_code):
    """Find a photo using the naming conventions already used by «Поставка фото».

    First tries exact vendor-code names, then family-specific legacy conventions:
    NA-<...N> -> 1 (N).png; colored FU/WP/SB/SHO -> COLOR (N).png.
    Also accepts the code without its family prefix (e.g. SB-NGPR -> NGPR.png).
    Ambiguous matches are rejected instead of uploading the wrong image.
    """
    info = _wb_photo_match_vendor_code(vendor_code)
    folder_path = Path(folder)
    try:
        files = [p for p in folder_path.iterdir()
                 if p.is_file() and p.suffix.casefold() in _WB_PHOTO_EXTENSIONS]
    except Exception as exc:
        return None, f"Не удалось прочитать папку с фото: {exc}"

    stems = []
    def add_stem(value):
        value = str(value or "").strip().casefold()
        if value and value not in stems:
            stems.append(value)

    # Точное имя артикула — самый приоритетный вариант.
    add_stem(info["normalized"])
    add_stem(info["base"])
    add_stem(info["short_code"])

    # Привязки из существующего раздела «Поставка фото».
    number, color, family = info["number"], info["color"], info["family"]
    if family == "NA" and number is not None:
        add_stem(f"1 ({number})")
        add_stem(f"1({number})")
    if color and number is not None:
        add_stem(f"{color} ({number})")
        add_stem(f"{color}({number})")
        add_stem(f"{info['short_code']} {color}")
        add_stem(f"{info['short_code']}_{color}")
    if number is not None:
        add_stem(f"{info['short_code']} ({number})")
        add_stem(f"{info['short_code']}({number})")

    by_stem = {}
    for file_path in files:
        by_stem.setdefault(file_path.stem.casefold(), []).append(file_path)

    for expected in stems:
        matches = by_stem.get(expected, [])
        if len(matches) == 1:
            return matches[0], f"Найдено по шаблону «{expected}»"
        if len(matches) > 1:
            return None, f"Несколько файлов с одинаковым именем «{expected}»"

    # Диагностика: сообщаем ожидаемые варианты, а не общий отказ по mugr.
    return None, "Файл не найден. Проверены имена: " + ", ".join(stems[:12])


def _wb_photo_diagnostic_log_path():
    """Persistent diagnostics; separate from the transient GUI log."""
    base = os.environ.get("APPDATA") or str(Path.home())
    folder = Path(base) / "WBLoader" / "logs"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "wb_photo_upload_diagnostics.log"


def _wb_photo_diag(message):
    stamp = time.strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{stamp}] {message}"
    try:
        with _wb_photo_diagnostic_log_path().open("a", encoding="utf-8") as stream:
            stream.write(line + "\n")
            stream.flush()
    except Exception as exc:
        try:
            log(f"WB PHOTO DIAG: не удалось записать диагностический лог: {exc}")
        except Exception:
            pass


def _wb_api_upload_media_file(token, nm_id, photo_number, file_path, timeout=12, stop_event=None):
    """Upload one image and return a structured, checked WB response."""
    import urllib.request
    import urllib.error
    path = Path(file_path)
    filename = path.name
    boundary = "----WBLoaderBoundary" + str(int(time.time() * 1000000))
    content_type = {
        ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
        ".webp": "image/webp", ".bmp": "image/bmp", ".gif": "image/gif",
    }.get(path.suffix.casefold(), "application/octet-stream")
    with path.open("rb") as stream:
        file_bytes = stream.read()
    if not file_bytes:
        raise RuntimeError(f"Файл пустой: {filename}")
    if len(file_bytes) > 32 * 1024 * 1024:
        raise RuntimeError(f"Файл больше 32 МБ: {filename} ({len(file_bytes)} байт)")
    safe_name = filename.replace('"', "_").replace("\r", "_").replace("\n", "_")
    body = (f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="uploadfile"; filename="{safe_name}"\r\n'
            f"Content-Type: {content_type}\r\n\r\n").encode("utf-8") + file_bytes + f"\r\n--{boundary}--\r\n".encode("ascii")
    url = WB_CONTENT_API_BASE + "/content/v3/media/file"
    headers = {
        "Authorization": token,
        "Accept": "application/json",
        "Content-Type": f"multipart/form-data; boundary={boundary}",
        "X-Nm-Id": str(nm_id),
        "X-Photo-Number": str(photo_number),
    }
    request = urllib.request.Request(url, data=body, headers=headers, method="POST")
    _wb_photo_diag(f"START nmID={nm_id} photoNo={photo_number} file={filename} bytes={len(file_bytes)} mime={content_type}")
    last_error = None
    for attempt in range(1, 7):
        if stop_event is not None and stop_event.is_set():
            raise InterruptedError("Остановлено пользователем до отправки запроса")
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                status_code = getattr(response, "status", response.getcode())
                raw = response.read().decode("utf-8-sig", errors="replace")
                try:
                    answer = json.loads(raw) if raw.strip() else {}
                except Exception:
                    raise RuntimeError(f"HTTP {status_code}, но WB вернул не JSON: {raw[:1500]!r}")
                if not isinstance(answer, dict):
                    raise RuntimeError(f"Неожиданный ответ WB (HTTP {status_code}): {str(answer)[:1500]}")
                if answer.get("error") is True or answer.get("errorText"):
                    details = json.dumps(answer, ensure_ascii=False)[:2000]
                    raise RuntimeError(f"WB вернул ошибку (HTTP {status_code}): {details}")
                remaining = response.headers.get("X-Ratelimit-Remaining") if getattr(response, "headers", None) else None
                _wb_photo_diag(f"SUCCESS HTTP={status_code} nmID={nm_id} photoNo={photo_number} file={filename} rate_remaining={remaining!r} response={json.dumps(answer, ensure_ascii=False)[:1200]}")
                return {"http_status": status_code, "response": answer, "rate_remaining": remaining}
        except urllib.error.HTTPError as exc:
            raw_detail = exc.read().decode("utf-8", errors="replace")[:2500]
            try:
                parsed = json.loads(raw_detail) if raw_detail.strip() else {}
                detail = json.dumps(parsed, ensure_ascii=False)[:2000]
            except Exception:
                detail = raw_detail
            headers = exc.headers
            retry_header = headers.get("X-Ratelimit-Retry") if headers else None
            reset_header = headers.get("X-Ratelimit-Reset") if headers else None
            retry_after = headers.get("Retry-After") if headers else None
            rate_limit = headers.get("X-Ratelimit-Limit") if headers else None
            _wb_photo_diag(
                f"HTTP_ERROR status={exc.code} attempt={attempt}/6 nmID={nm_id} photoNo={photo_number} "
                f"file={filename} rate_retry={retry_header!r} rate_reset={reset_header!r} "
                f"rate_limit={rate_limit!r} retry_after={retry_after!r} body={detail!r}"
            )
            if exc.code == 429 and attempt < 6:
                # WB explicitly documents X-Ratelimit-Retry as the safe retry delay.
                # Retry-After is only a fallback; X-Ratelimit-Reset is the next best hint.
                delay_source = "X-Ratelimit-Retry"
                raw_delay = retry_header
                if raw_delay in (None, ""):
                    raw_delay = reset_header
                    delay_source = "X-Ratelimit-Reset"
                if raw_delay in (None, ""):
                    raw_delay = retry_after
                    delay_source = "Retry-After"
                try:
                    delay = max(1.0, float(raw_delay)) if raw_delay not in (None, "") else min(60.0, 2.0 ** attempt)
                    if raw_delay in (None, ""):
                        delay_source = "exponential-fallback"
                except (TypeError, ValueError):
                    delay = min(60.0, 2.0 ** attempt)
                    delay_source = "exponential-fallback-invalid-header"
                _wb_photo_diag(f"RETRY 429 after={delay:g}s source={delay_source} file={filename}")
                if stop_event is not None and stop_event.wait(delay):
                    raise InterruptedError("Остановлено пользователем во время ожидания повтора")
                if stop_event is None:
                    time.sleep(delay)
                last_error = f"HTTP 429: {detail}"
                continue
            # A 5xx response can be ambiguous for a non-idempotent upload. Do not resend it.
            raise RuntimeError(
                f"WB ответил HTTP {exc.code} при загрузке {filename}. "
                f"Результат отправки считаем неопределённым; автоматический повтор запрещён. Ответ: {detail}"
            ) from exc
        except (TimeoutError, OSError) as exc:
            # The server may have accepted the file even if the client timed out.
            # Retrying this POST can create a second copy, so leave recovery to the state journal.
            _wb_photo_diag(f"UPLOAD_RESULT_UNKNOWN nmID={nm_id} file={filename} error={type(exc).__name__}: {exc}")
            raise RuntimeError(
                f"Не удалось получить ответ WB для {filename}. Возможно, файл уже принят. "
                "Автоматический повтор запрещён во избежание дубликата; проверьте галерею."
            ) from exc
    raise RuntimeError(f"Не удалось загрузить {filename}: {last_error or 'неизвестная ошибка'}")

def _wb_api_save_media_order(token, nm_id, ordered_urls):
    """Replace card media order with the supplied complete list of existing WB URLs."""
    if not ordered_urls or not all(isinstance(url, str) and url.startswith(("https://", "http://")) for url in ordered_urls):
        raise RuntimeError("Не удалось безопасно сформировать полный список URL фотографий для изменения порядка.")
    answer = _wb_api_request("POST", "/content/v3/media/save", token,
                             {"nmId": int(nm_id), "data": ordered_urls}, timeout=120)
    if isinstance(answer, dict) and answer.get("error"):
        raise RuntimeError(str(answer.get("errorText") or answer))
    return answer


def _wb_api_photo_url(photo):
    """Return a stable, directly usable WB media URL from a card photo object."""
    if isinstance(photo, str) and photo.startswith(("https://", "http://")):
        return photo
    if not isinstance(photo, dict):
        return None
    for key in ("big", "c516x688", "c246x328", "square", "tm", "url"):
        value = photo.get(key)
        if isinstance(value, str) and value.startswith(("https://", "http://")):
            return value
    return None


def _wb_api_photo_identity(url):
    """Compare WB renditions of the same image (big, c246x328, etc.) by media identity."""
    if not isinstance(url, str) or not url.startswith(("https://", "http://")):
        return None
    try:
        from urllib.parse import urlsplit
        parsed = urlsplit(url)
        path = parsed.path
        marker = "/images/"
        pos = path.find(marker)
        if pos >= 0:
            tail = path[pos + len(marker):].split("/")
            if len(tail) >= 2:
                return (parsed.netloc.lower(), path[:pos] + marker + tail[-1])
        return (parsed.netloc.lower(), path)
    except Exception:
        return url


def _wb_api_get_fresh_card(token, nm_id, vendor_code, request_delay=0.75):
    """Read one live card using the supported settings.filter.textSearch selector."""
    if request_delay and request_delay > 0:
        time.sleep(request_delay)
    vendor = str(vendor_code or "").strip()
    expected_nm = str(nm_id)
    payload = {"settings": {
        "sort": {"ascending": True},
        "filter": {"withPhoto": -1, "textSearch": vendor},
        "cursor": {"limit": 100},
    }}
    started = time.monotonic()
    _wb_photo_diag(f"FRESH_CARD_REQUEST_BEGIN nmID={nm_id} vendor={vendor!r} selector=textSearch")
    answer = _wb_api_request("POST", "/content/v2/get/cards/list", token, payload, timeout=25)
    cards = answer.get("cards", []) if isinstance(answer, dict) else []
    if not isinstance(cards, list):
        raise RuntimeError("WB вернул некорректный список карточек при поиске по артикулу.")
    card = None
    for candidate in cards:
        if not isinstance(candidate, dict):
            continue
        if str(candidate.get("nmID")) == expected_nm:
            card = candidate
            break
    _wb_photo_diag(
        f"FRESH_CARD_REQUEST_END nmID={nm_id} selector=textSearch cards={len(cards)} "
        f"found={bool(card)} elapsed={time.monotonic()-started:.2f}s"
    )
    if card:
        return card
    raise RuntimeError(
        f"WB не вернул нужную карточку nmID={nm_id}, артикул {vendor_code}. "
        "Весь каталог не скачивался; фотографии не изменялись. Проверьте доступ Content API."
    )


_WB_PHOTO_STATE_LOCK = threading.Lock()


def _wb_photo_state_path():
    base = os.environ.get("APPDATA") or str(Path.home())
    folder = Path(base) / "WBLoader" / "logs"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "wb_photo_upload_state.json"


def _wb_photo_file_sha256(file_path):
    import hashlib
    digest = hashlib.sha256()
    with Path(file_path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _wb_photo_state_key(nm_id, file_sha256):
    return f"{int(nm_id)}:{file_sha256}"


def _wb_photo_state_read():
    path = _wb_photo_state_path()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except FileNotFoundError:
        return {}
    except Exception as exc:
        _wb_photo_diag(f"STATE_READ_WARNING {type(exc).__name__}: {exc}")
        return {}


def _wb_photo_state_write(key, record):
    path = _wb_photo_state_path()
    with _WB_PHOTO_STATE_LOCK:
        data = _wb_photo_state_read()
        data[key] = dict(record)
        temp = path.with_suffix(path.suffix + ".tmp")
        temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(str(temp), str(path))


def _wb_photo_state_delete(key):
    path = _wb_photo_state_path()
    with _WB_PHOTO_STATE_LOCK:
        data = _wb_photo_state_read()
        if key in data:
            del data[key]
            temp = path.with_suffix(path.suffix + ".tmp")
            temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(str(temp), str(path))


def _wb_photo_image_pixels(raw_bytes):
    """Normalize an image to a small white-backed RGB raster for safe matching."""
    from io import BytesIO
    from PIL import Image, ImageOps
    resampling = getattr(Image, "Resampling", Image)
    lanczos = getattr(resampling, "LANCZOS", getattr(Image, "LANCZOS", 1))
    with Image.open(BytesIO(raw_bytes)) as source:
        source.load()
        rgba = source.convert("RGBA")
        background = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        background.alpha_composite(rgba)
        rgb = background.convert("RGB")
        # Fit to a fixed grid: small aspect-ratio differences between the local
        # original and WB's 246x328 preview must not create artificial hash shifts.
        normalized = ImageOps.fit(rgb, (48, 48), method=lanczos, centering=(0.5, 0.5))
        return normalized.tobytes()


def _wb_photo_visual_distance(left_bytes, right_bytes):
    """Return RGB mean absolute error and dHash distance (lower is closer)."""
    from PIL import Image
    resampling = getattr(Image, "Resampling", Image)
    lanczos = getattr(resampling, "LANCZOS", getattr(Image, "LANCZOS", 1))
    left = Image.frombytes("RGB", (48, 48), _wb_photo_image_pixels(left_bytes))
    right = Image.frombytes("RGB", (48, 48), _wb_photo_image_pixels(right_bytes))
    a = list(left.tobytes())
    b = list(right.tobytes())
    mae = sum(abs(x - y) for x, y in zip(a, b)) / max(1, len(a))

    def dhash(image):
        gray = image.convert("L").resize((17, 16), lanczos)
        pixels = list(gray.getdata())
        bits = []
        for y in range(16):
            row = y * 17
            for x in range(16):
                bits.append(pixels[row + x] > pixels[row + x + 1])
        return bits

    ha, hb = dhash(left), dhash(right)
    hamming = sum(x != y for x, y in zip(ha, hb))
    return mae, hamming


def _wb_photo_find_matching_existing_file(file_path, photos, nm_id, vendor_code):
    """Find the same local image already present in the WB gallery; never infer by filename."""
    import urllib.request
    local_bytes = Path(file_path).read_bytes()
    # The 246x328 preview is sufficient for visual identity and much lighter than big.webp.
    candidates = []
    failures = []
    for photo in photos:
        if isinstance(photo, str) and photo.startswith(("https://", "http://")):
            candidates.append(photo)
            continue
        if not isinstance(photo, dict):
            failures.append("gallery item has no readable image URL")
            continue
        url = None
        for key in ("c246x328", "square", "big", "c516x688", "tm", "url"):
            value = photo.get(key)
            if isinstance(value, str) and value.startswith(("https://", "http://")):
                url = value
                break
        if url:
            candidates.append(url)
        else:
            failures.append("gallery photo has no direct image URL")
    for url in candidates:
        try:
            request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 WBLoader/1.0"})
            with urllib.request.urlopen(request, timeout=12) as response:
                remote_bytes = response.read(8 * 1024 * 1024 + 1)
            if len(remote_bytes) > 8 * 1024 * 1024:
                failures.append("remote image too large")
                continue
            mae, hamming = _wb_photo_visual_distance(local_bytes, remote_bytes)
            _wb_photo_diag(
                f"DUPLICATE_CHECK nmID={nm_id} vendor={vendor_code} "
                f"mae={mae:.2f} dhash={hamming}/256 url={url[:150]!r}"
            )
            # Tight dual threshold: avoid treating merely similar product shots as identical.
            if mae <= 8.0 and hamming <= 20:
                _wb_photo_diag(f"EXISTING_IMAGE_MATCH nmID={nm_id} vendor={vendor_code} url={url[:180]}")
                return url, failures
        except Exception as exc:
            failures.append(f"{url[:100]}: {type(exc).__name__}: {exc}")
            _wb_photo_diag(f"DUPLICATE_CHECK_FETCH_ERROR nmID={nm_id} url={url[:120]!r} error={type(exc).__name__}: {exc}")
    return None, failures


def _wb_api_make_uploaded_photo_main(token, nm_id, vendor_code, previous_count=None, previous_urls=None, target_url=None, video_url=None):
    """Wait only until the new CDN image is fetchable, then set it as main."""
    import urllib.request
    import urllib.error

    previous_urls = [u for u in (previous_urls or []) if isinstance(u, str) and u.startswith(("https://", "http://"))]
    if not previous_urls:
        raise RuntimeError("Нет URL существующих фотографий, чтобы безопасно сформировать порядок галереи.")

    # WB appends uploads itself. No extra operation is needed to append the image.
    photo_number = int(previous_count or len(previous_urls)) + 1
    template_url = previous_urls[0]
    match = re.search(r"^(https?://[^/]+/.*/images/(?:big|c516x688|c246x328|square|tm)/)\d+\.webp(?:\?.*)?$", template_url)
    if not match:
        raise RuntimeError(
            "Не удалось определить шаблон URL фотографии WB. "
            "Фото уже отправлено; повторная загрузка запрещена."
        )
    new_photo_url = f"{match.group(1)}{photo_number}.webp"

    # Fast readiness check against the CDN itself; no repeated card-list API calls.
    # A 404/403 immediately after upload is normal while WB processes the image.
    delays = (0.2, 0.35, 0.55, 1.1, 1.5, 2.0, 2.5)
    cdn_ready = False
    last_cdn_status = None
    for attempt, delay in enumerate(delays, 1):
        request = urllib.request.Request(
            new_photo_url,
            headers={
                "User-Agent": "Mozilla/5.0 WBLoader/1.0",
                "Accept": "image/avif,image/webp,image/*,*/*;q=0.8",
                "Range": "bytes=0-0",
                "Cache-Control": "no-cache",
            },
            method="GET",
        )
        try:
            with urllib.request.urlopen(request, timeout=4) as response:
                last_cdn_status = getattr(response, "status", response.getcode())
                if last_cdn_status in (200, 206):
                    cdn_ready = True
                    _wb_photo_diag(
                        f"NEW_IMAGE_CDN_READY nmID={nm_id} vendor={vendor_code} "
                        f"attempt={attempt}/{len(delays)} http={last_cdn_status} url={new_photo_url[:180]}"
                    )
                    break
        except urllib.error.HTTPError as exc:
            last_cdn_status = exc.code
            if exc.code not in (403, 404, 408, 425, 429, 500, 502, 503, 504):
                raise RuntimeError(
                    f"WB добавил фото, но CDN вернул HTTP {exc.code} для нового изображения. "
                    "Повторная загрузка запрещена."
                ) from exc
        except (TimeoutError, OSError) as exc:
            last_cdn_status = f"{type(exc).__name__}: {exc}"
        if attempt < len(delays):
            _wb_photo_diag(
                f"NEW_IMAGE_CDN_WAIT nmID={nm_id} vendor={vendor_code} "
                f"attempt={attempt}/{len(delays)} status={last_cdn_status!r} next_wait={delay}s"
            )
            time.sleep(delay)

    if not cdn_ready:
        raise RuntimeError(
            f"Фото уже отправлено WB, но CDN пока не отдаёт его "
            f"(последний ответ: {last_cdn_status!r}). "
            "Повторная загрузка не выполнялась; порядок галереи не менялся."
        )

    # Keep the full existing gallery and place the newly appended photo first.
    ordered_urls = [new_photo_url] + previous_urls
    if isinstance(video_url, str) and video_url.startswith(("https://", "http://")):
        ordered_urls.append(video_url)
    if len(ordered_urls) > 31:
        raise RuntimeError("Превышен лимит фотографий WB; порядок галереи не менялся.")

    # /media/save is idempotent for the same complete URL order. Retry only this
    # ordering request on transient 409 while retaining the already uploaded file.
    for save_attempt in range(1, 4):
        try:
            _wb_photo_diag(
                f"MAIN_PHOTO_SET_BEGIN nmID={nm_id} vendor={vendor_code} "
                f"photo_count={len(ordered_urls)} save_attempt={save_attempt}/3 "
                f"new_url={new_photo_url[:180]}"
            )
            save_answer = _wb_api_save_media_order(token, nm_id, ordered_urls)
            _wb_photo_diag(
                f"MAIN_PHOTO_SET_ACCEPTED nmID={nm_id} "
                f"response={json.dumps(save_answer, ensure_ascii=False)[:1200]}"
            )
            return new_photo_url
        except Exception as exc:
            is_409 = "409" in str(exc)
            if not is_409 or save_attempt >= 3:
                raise
            wait_seconds = 0.8 * save_attempt
            _wb_photo_diag(
                f"MAIN_PHOTO_SET_RETRY_409 nmID={nm_id} vendor={vendor_code} "
                f"attempt={save_attempt}/3 wait={wait_seconds}s error={str(exc)[:500]!r}"
            )
            time.sleep(wait_seconds)

    raise RuntimeError("WB не подтвердил изменение порядка фотографий.")


def _wb_photo_open_diagnostic_log():
    path = _wb_photo_diagnostic_log_path()
    try:
        if not path.exists():
            path.write_text("Диагностика загрузки фото появится здесь после первой попытки.\n", encoding="utf-8")
        if hasattr(os, "startfile"):
            os.startfile(str(path))
        else:
            messagebox.showinfo("Диагностика фото WB", f"Файл журнала: {path}", parent=wb_api_frame)
    except Exception as exc:
        messagebox.showerror("Диагностика фото WB", f"Не удалось открыть журнал:\n{path}\n\n{exc}", parent=wb_api_frame)


def wb_api_stop_photo_upload():
    """Stop the photo queue; an in-flight HTTP request exits on response or timeout."""
    if not _wb_api_running:
        _wb_photo_diag("STOP_CLICK ignored: no active WB API task")
        wb_api_status_var.set("Нет активной загрузки фотографий")
        return
    _wb_photo_stop_event.set()
    _wb_photo_diag("STOP_REQUESTED by user; pending queue cancelled")
    wb_api_status_var.set("Остановка запрошена — завершаю текущий запрос WB…")
    _wb_api_progress_var.set("СТОП: новые фотографии больше не отправляются")
    try:
        # Keep the control enabled so the user can press it even while the
        # current request is winding down. The event is thread-safe/idempotent.
        wb_api_stop_photos_button.config(state="normal", text="⏳ ОСТАНОВКА…",
                                         bg="#6F2630", activebackground="#6F2630")
    except Exception:
        pass
    log("WB PHOTO: STOP requested; pending queue cancelled; current request will be bounded by timeout")


def wb_api_add_selected_main_photos():
    """Upload selected local photos with stage-by-stage diagnostics; never refresh catalogue."""
    global _wb_api_running, _wb_photo_worker_thread
    _wb_photo_diag("=" * 72)
    _wb_photo_diag("UI_CLICK wb_api_add_selected_main_photos")
    log("WB PHOTO: нажата кнопка добавления фото")
    if _wb_api_running:
        _wb_photo_diag("ABORT: another WB API operation is already running")
        messagebox.showinfo("Фото WB", "Дождитесь завершения текущей операции WB API.", parent=wb_api_frame)
        return
    try:
        selected = wb_api_tree.selection()
        _wb_photo_diag(f"SELECTION count={len(selected)} ids={list(selected)[:120]}")
        if not selected:
            _wb_photo_diag("ABORT: no rows selected in catalogue tree")
            messagebox.showinfo("Фото WB", "Выделите одну или несколько карточек в таблице (Ctrl/Shift для нескольких).", parent=wb_api_frame)
            return
        folder = filedialog.askdirectory(title="Выберите папку с фотографиями")
        if not folder:
            _wb_photo_diag("CANCEL: folder dialog closed by user")
            return
        _wb_photo_diag(f"FOLDER selected={folder}")
        plan = []
        lines = []
        missing_cards = []
        for nm_id in selected:
            card = _wb_api_cards.get(str(nm_id))
            if not card:
                missing_cards.append(str(nm_id))
                _wb_photo_diag(f"CARD_NOT_IN_LOCAL_CACHE tree_iid={nm_id}")
                continue
            vendor = str(card.get("vendorCode", ""))
            path, status = _wb_photo_find_local_file(folder, vendor)
            plan.append({"nmID": int(nm_id), "vendorCode": vendor, "path": path, "status": status})
            lines.append(f"{vendor}  →  {path.name if path else status}")
        _wb_photo_diag(f"MATCH_SUMMARY selected={len(selected)} cards_found={len(plan)} files_found={sum(1 for x in plan if x['path'])} missing_cards={len(missing_cards)}")
        ready = [item for item in plan if item["path"]]
        if not ready:
            _wb_photo_diag("ABORT: no matching local image files; " + "; ".join(lines[:40]))
            messagebox.showwarning("Фото WB", "Для выбранных карточек не найдено ни одного однозначного файла.\n\n" + "\n".join(lines[:30]), parent=wb_api_frame)
            return
        preview = (f"Выбрано карточек: {len(selected)}\nКарточки найдены в локальном каталоге: {len(plan)}\nФайлы найдены: {len(ready)}\nНе найдены карточки: {len(missing_cards)}\nНе найдены фото: {len(plan)-len(ready)}\n\n"
                   + "\n".join(lines[:35]))
        if len(lines) > 35:
            preview += f"\n… и ещё {len(lines)-35}"
        preview += "\n\nПосле загрузки программа попробует поставить новое фото первым (главным) и проверит результат."
        _wb_photo_diag("PREVIEW_SHOWN; waiting for user confirmation")
        if not messagebox.askyesno("Предпросмотр загрузки фотографий", preview + "\n\nНачать загрузку?", parent=wb_api_frame):
            _wb_photo_diag("CANCEL: user declined upload confirmation")
            return
        selected_account = wb_api_account_var.get()
        token = _wb_api_get_token(selected_account)
        _wb_photo_diag(f"TOKEN_OK account={selected_account}; token value is not logged")
    except Exception as exc:
        import traceback
        _wb_photo_diag(f"PRE_START_ERROR {type(exc).__name__}: {exc}\n{traceback.format_exc()}")
        messagebox.showerror("Фото WB — ошибка запуска", f"Не удалось подготовить загрузку:\n{type(exc).__name__}: {exc}\n\nЖурнал: {_wb_photo_diagnostic_log_path()}", parent=wb_api_frame)
        return

    # Mark the task active and expose STOP before touching optional UI widgets.
    # In the previous build a Tcl/Tk error during progressbar.start() could
    # leave _wb_api_running=True while the worker was never created.
    _wb_photo_diag("POST_TOKEN_PREP_BEGIN")
    _wb_photo_stop_event.clear()
    _wb_api_running = True
    try:
        wb_api_stop_photos_button.config(state="normal", text="⛔ СТОП")
        _wb_photo_diag("STOP_BUTTON_ENABLED")
    except Exception as ui_exc:
        _wb_photo_diag(f"STOP_BUTTON_ENABLE_ERROR {type(ui_exc).__name__}: {ui_exc}")
    try:
        wb_api_add_photos_button.config(state="disabled")
    except Exception as ui_exc:
        _wb_photo_diag(f"UPLOAD_BUTTON_DISABLE_ERROR {type(ui_exc).__name__}: {ui_exc}")
    try:
        wb_api_status_var.set(f"Загрузка фотографий: 0/{len(ready)}")
        _wb_api_progress_var.set("Очередь подготовлена — запускаю фоновую загрузку…")
        _wb_photo_diag("UI_STATUS_UPDATED")
    except Exception as ui_exc:
        _wb_photo_diag(f"UI_STATUS_ERROR {type(ui_exc).__name__}: {ui_exc}")
    # Do not run an indeterminate Tk animation here: upload progress is shown
    # as text, and the worker must start even if a themed progressbar fails.
    try:
        wb_api_progressbar.stop()
    except Exception as ui_exc:
        _wb_photo_diag(f"PROGRESSBAR_STOP_ERROR {type(ui_exc).__name__}: {ui_exc}")
    _wb_photo_diag(f"BATCH_START account={selected_account} selected={len(selected)} matched={len(ready)}")

    def worker():
        uploaded, main_set, errors, skipped = [], [], [], []
        stopped_by_user = False
        try:
            for index, item in enumerate(ready, start=1):
                if _wb_photo_stop_event.is_set():
                    stopped_by_user = True
                    _wb_photo_diag(f"STOPPED before item {index}/{len(ready)}")
                    break
                current = _wb_api_cards.get(str(item["nmID"]), {})
                existing_photos = current.get("photos") or []
                if not isinstance(existing_photos, list):
                    errors.append(f"{item['vendorCode']}: в локальном каталоге некорректный список photos")
                    _wb_photo_diag(f"SKIP invalid_cached_photos nmID={item['nmID']} vendor={item['vendorCode']}")
                    continue
                if len(existing_photos) >= 30:
                    skipped.append(f"{item['vendorCode']}: уже 30 фотографий")
                    _wb_photo_diag(f"SKIP photo_limit nmID={item['nmID']} vendor={item['vendorCode']} cached_photos={len(existing_photos)}")
                    continue
                try:
                    # Read the live WB gallery before upload. The local catalogue is
                    # intentionally not refreshed automatically and may be stale.
                    # Show the current stage so the UI never looks frozen during API I/O.
                    try:
                        root.after(0, lambda n=index, total=len(ready), v=item["vendorCode"]: (
                            wb_api_status_var.set(f"Проверяю карточку WB {n}/{total} · {v}"),
                            _wb_api_progress_var.set("Запрашиваю актуальную галерею WB…")
                        ))
                    except Exception as gui_exc:
                        _wb_photo_diag(f"GUI_STAGE_ERROR {type(gui_exc).__name__}: {gui_exc}")
                    live_card = _wb_api_get_fresh_card(token, item["nmID"], item["vendorCode"])
                    live_photos = live_card.get("photos") or []
                    if not isinstance(live_photos, list):
                        raise RuntimeError("WB вернул некорректный список фотографий карточки.")
                    previous_urls = [_wb_api_photo_url(photo) for photo in live_photos]
                    previous_urls = [url for url in previous_urls if url]
                    file_sha = _wb_photo_file_sha256(item["path"])
                    state_key = _wb_photo_state_key(item["nmID"], file_sha)
                    state = _wb_photo_state_read().get(state_key)
                    _wb_photo_diag(
                        f"QUEUE {index}/{len(ready)} nmID={item['nmID']} vendor={item['vendorCode']} "
                        f"live_count={len(live_photos)} cached_count={len(existing_photos)} "
                        f"file={item['path']} sha256={file_sha[:16]} state={state.get('status') if isinstance(state, dict) else 'none'}"
                    )

                    # SIMPLE MODE: no visual duplicate matching and no stale-state blocking.
                    # Upload this selected file as the next (last) photo, then reorder the
                    # complete live gallery so this newly uploaded photo becomes first/main.
                    photo_number = len(live_photos) + 1
                    if photo_number > 30:
                        skipped.append(f"{item['vendorCode']}: уже 30 фотографий")
                        _wb_photo_diag(f"SKIP photo_limit_after_live_check nmID={item['nmID']} count={len(live_photos)}")
                        continue
                    if _wb_photo_stop_event.is_set():
                        stopped_by_user = True
                        _wb_photo_diag(f"STOPPED immediately before HTTP request {index}/{len(ready)}")
                        break

                    # Overwrite any old journal status for this exact file. The journal
                    # remains diagnostic only; it no longer blocks the user's explicit upload.
                    _wb_photo_state_write(state_key, {
                        "nmID": int(item["nmID"]), "vendorCode": item["vendorCode"],
                        "file": str(item["path"]), "sha256": file_sha,
                        "status": "upload_pending", "photo_number": photo_number,
                        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                        "mode": "simple_upload_then_main"
                    })
                    remaining_cards = len(ready) - index
                    root.after(0, lambda n=index, total=len(ready), v=item["vendorCode"], pn=photo_number, rem=remaining_cards: (
                        wb_api_status_var.set(f"Карточка {n}/{total} · {v} · фото №{pn}"),
                        _wb_api_progress_var.set(
                            f"Загрузка фото №{pn} · осталось карточек: {rem} · "
                            f"успешно: {len(main_set)} · ошибок: {len(errors)}"
                        )
                    ))
                    _wb_photo_diag(
                        f"SIMPLE_UPLOAD_BEGIN {index}/{len(ready)} nmID={item['nmID']} "
                        f"vendor={item['vendorCode']} photoNo={photo_number}; duplicate matching disabled"
                    )
                    try:
                        response = _wb_api_upload_media_file(
                            token, item["nmID"], photo_number, item["path"],
                            timeout=12, stop_event=_wb_photo_stop_event
                        )
                    except InterruptedError:
                        _wb_photo_state_delete(state_key)
                        raise
                    except Exception as upload_exc:
                        upload_error_text = str(upload_exc)
                        if re.match(r"HTTP (400|401|403|409|422|429) при загрузке", upload_error_text):
                            _wb_photo_state_delete(state_key)
                            _wb_photo_diag(
                                f"UPLOAD_STATE_CLEARED_DEFINITE_REJECTION nmID={item['nmID']} "
                                f"error={upload_error_text[:300]!r}"
                            )
                        raise

                    uploaded.append(item)
                    task_id = (response.get("response") or {}).get("data", {}).get("taskId")
                    _wb_photo_state_write(state_key, {
                        "nmID": int(item["nmID"]), "vendorCode": item["vendorCode"],
                        "file": str(item["path"]), "sha256": file_sha,
                        "status": "upload_accepted", "task_id": task_id,
                        "photo_number": photo_number,
                        "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                        "mode": "simple_upload_then_main"
                    })
                    _wb_photo_diag(
                        f"UPLOAD_ACCEPTED {index}/{len(ready)} nmID={item['nmID']} "
                        f"vendor={item['vendorCode']} http={response.get('http_status')} "
                        f"taskId={task_id!r}; WB appends automatically, requesting main-photo order immediately"
                    )

                    # WB appends the uploaded photo automatically. Do not wait/poll for it;
                    # derive its next media URL and submit the main-photo order immediately.
                    photo_url = _wb_api_make_uploaded_photo_main(
                        token, item["nmID"], item["vendorCode"],
                        len(live_photos), previous_urls,
                        video_url=live_card.get("video")
                    )
                    _wb_photo_state_write(state_key, {
                        "nmID": int(item["nmID"]), "vendorCode": item["vendorCode"],
                        "file": str(item["path"]), "sha256": file_sha,
                        "status": "completed", "photo_url": photo_url,
                        "task_id": task_id, "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                        "mode": "simple_upload_then_main"
                    })
                    main_set.append(item)
                    _wb_photo_diag(
                        f"ITEM_DONE {index}/{len(ready)} nmID={item['nmID']} "
                        f"vendor={item['vendorCode']} uploaded_by_wb_at_next_slot=True "
                        f"set_as_main=True taskId={task_id!r}"
                    )
                except InterruptedError as exc:
                    stopped_by_user = True
                    _wb_photo_diag(f"ITEM_CANCELLED {item['vendorCode']}: {exc}")
                    break
                except Exception as exc:
                    uploaded_already = any(x.get("nmID") == item.get("nmID") for x in uploaded)
                    stage = "Фото загружено, но не удалось сделать его главным" if uploaded_already else "Ошибка загрузки фото"
                    error_text = f"{item['vendorCode']} (nmID {item['nmID']}, файл {item['path'].name}) — {stage}: {type(exc).__name__}: {exc}"
                    errors.append(error_text)
                    _wb_photo_diag("ITEM_FAILED " + error_text)
                try:
                    remaining_cards = len(ready) - index
                    root.after(0, lambda n=index, total=len(ready), rem=remaining_cards: (
                        wb_api_status_var.set(
                            f"Обработано: {n}/{total} · успешно: {len(main_set)} · "
                            f"ошибок: {len(errors)} · пропущено: {len(skipped)}"
                        ),
                        _wb_api_progress_var.set(
                            f"Осталось карточек: {rem} · успешно главных фото: {len(main_set)} · "
                            f"ошибок: {len(errors)} · пропущено: {len(skipped)}"
                        )
                    ))
                except Exception as gui_exc:
                    _wb_photo_diag(f"GUI_PROGRESS_ERROR {type(gui_exc).__name__}: {gui_exc}")
                if index < len(ready) and not _wb_photo_stop_event.is_set():
                    if _wb_photo_stop_event.wait(0.25):
                        stopped_by_user = True
                        break
        except Exception as exc:
            import traceback
            errors.append(f"Общая ошибка: {type(exc).__name__}: {exc}")
            _wb_photo_diag(f"BATCH_FATAL {type(exc).__name__}: {exc}\n{traceback.format_exc()}")

        _wb_photo_diag(f"BATCH_FINISH uploaded={len(uploaded)} main_set={len(main_set)} failed={len(errors)} skipped={len(skipped)} total={len(ready)} stopped={stopped_by_user or _wb_photo_stop_event.is_set()}")
        def finish():
            global _wb_api_running
            _wb_api_running = False
            wb_api_progressbar.stop()
            try:
                wb_api_add_photos_button.config(state="normal")
                wb_api_stop_photos_button.config(state="disabled", text="⛔ СТОП")
            except Exception:
                pass
            was_stopped = stopped_by_user or _wb_photo_stop_event.is_set()
            wb_api_status_var.set(f"Фото: обработано {len(uploaded)} · главных {len(main_set)} · ошибок {len(errors)} · пропущено {len(skipped)}" + (" · ОСТАНОВЛЕНО" if was_stopped else ""))
            log_path = _wb_photo_diagnostic_log_path()
            _wb_api_progress_var.set(f"{'Остановлено' if was_stopped else 'Готово'} · диагностика: {log_path}")
            summary = (f"Обработано фото (включая уже загруженные): {len(uploaded)} из {len(ready)}\n"
                       f"Пропущено по ограничениям: {len(skipped)}\nОшибок: {len(errors)}\n"
                       f"Остановлено пользователем: {'да' if was_stopped else 'нет'}\n\n"
                       f"Подробный журнал: {log_path}\n\n"
                       "Каталог карточек не обновлялся автоматически. Для успешных карточек новое фото установлено первым.")
            details = errors + skipped
            if details:
                summary += "\n\n" + "\n".join(details[:15])
            if was_stopped:
                _wb_photo_diag("FINISH: stopped; no modal result dialog shown")
            elif details:
                messagebox.showwarning("Результат загрузки фото", summary, parent=wb_api_frame)
            else:
                messagebox.showinfo("Результат загрузки фото", summary, parent=wb_api_frame)
        try:
            root.after(0, finish)
        except Exception as exc:
            _wb_photo_diag(f"GUI_FINISH_ERROR {type(exc).__name__}: {exc}")

    try:
        _wb_photo_diag("THREAD_CREATE_BEGIN")
        _wb_photo_worker_thread = threading.Thread(target=worker, name="WBPhotoUploadWorker", daemon=True)
        _wb_photo_diag("THREAD_START_CALL")
        _wb_photo_worker_thread.start()
        _wb_photo_diag(f"WORKER_STARTED alive={_wb_photo_worker_thread.is_alive()}")
    except Exception as exc:
        import traceback
        _wb_api_running = False
        wb_api_progressbar.stop()
        wb_api_add_photos_button.config(state="normal")
        wb_api_stop_photos_button.config(state="disabled")
        _wb_photo_diag(f"THREAD_START_ERROR {type(exc).__name__}: {exc}\n{traceback.format_exc()}")
        messagebox.showerror("Фото WB", f"Не удалось запустить поток загрузки:\n{exc}\n\nЖурнал: {_wb_photo_diagnostic_log_path()}", parent=wb_api_frame)


def _wb_api_catalog_cache_path(account=None):
    """Separate persistent catalogue cache for each seller account."""
    base = os.environ.get("APPDATA") or str(Path.home())
    folder = Path(base) / "WBLoader" / "cache"
    folder.mkdir(parents=True, exist_ok=True)
    selected = account or wb_api_account_var.get()
    suffix = "ip2" if str(selected).startswith("ИП 2") else "ip1"
    return folder / f"wb_catalog_cache_{suffix}.json"


def _wb_api_read_catalog_cache(account=None):
    path = _wb_api_catalog_cache_path(account)
    # One-time migration: the previous unsegmented cache belongs to ИП 1 only.
    if not path.exists() and not str(account or wb_api_account_var.get()).startswith("ИП 2"):
        legacy = path.with_name("wb_catalog_cache.json")
        if legacy.exists():
            try:
                legacy.replace(path)
            except Exception:
                pass
    if not path.exists():
        return None
    with path.open("r", encoding="utf-8") as stream:
        data = json.load(stream)
    if not isinstance(data, dict) or not isinstance(data.get("cards"), list):
        raise ValueError("Локальный кэш каталога повреждён. Нажмите «Обновить каталог WB».")
    cards = [item for item in data["cards"] if isinstance(item, dict) and item.get("nmID") is not None]
    return cards, data.get("saved_at", "")


def _wb_api_read_catalog_sync_cursor(account=None):
    """Read the last successfully processed WB cards/list cursor for this account."""
    path = _wb_api_catalog_cache_path(account)
    if not path.exists():
        return None
    try:
        with path.open("r", encoding="utf-8") as stream:
            data = json.load(stream)
        cursor = data.get("sync_cursor") if isinstance(data, dict) else None
        if (
            isinstance(cursor, dict)
            and cursor.get("updatedAt")
            and cursor.get("nmID") is not None
        ):
            return {
                "updatedAt": cursor["updatedAt"],
                "nmID": cursor["nmID"],
            }
    except Exception as exc:
        log(f"WB API: не удалось прочитать курсор локальной синхронизации: {exc}")
    return None


def _wb_api_catalog_age_text(saved_at):
    """Return a compact local-cache age for the visible refresh button."""
    if not saved_at:
        return " · НЕТ КЭША"
    try:
        from datetime import datetime
        stamp = datetime.strptime(str(saved_at), "%Y-%m-%d %H:%M:%S")
        elapsed_seconds = max(0, (datetime.now() - stamp).total_seconds())
        days = int(elapsed_seconds // 86400)
        if days == 0:
            return " · СЕГОДНЯ"
        return f" · {days} ДН."
    except Exception:
        return " · ДАТА ?"


def _wb_api_update_refresh_button(saved_at=None):
    button = globals().get("wb_api_refresh_button")
    if button is None:
        return
    age = _wb_api_catalog_age_text(saved_at)
    button.configure(
        text="↻ ОБНОВИТЬ КАТАЛОГ" + age,
        font=("Segoe UI", 8, "bold"),
        padx=7,
        pady=6,
        justify="center",
    )


def _wb_api_write_catalog_cache(cards, account=None, sync_cursor=None):
    path = _wb_api_catalog_cache_path(account)
    temp = path.with_suffix(".json.tmp")

    # Preserve the last successful cursor when a separate editor operation
    # (rename, GTIN, blocked-card edit, etc.) rewrites the same local cache.
    if sync_cursor is None and path.exists():
        try:
            with path.open("r", encoding="utf-8") as stream:
                previous_data = json.load(stream)
            if isinstance(previous_data, dict):
                sync_cursor = previous_data.get("sync_cursor")
        except Exception:
            sync_cursor = None

    payload = {
        "account": account or wb_api_account_var.get(),
        "saved_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "cards": cards,
    }
    if (
        isinstance(sync_cursor, dict)
        and sync_cursor.get("updatedAt")
        and sync_cursor.get("nmID") is not None
    ):
        payload["sync_cursor"] = {
            "updatedAt": sync_cursor["updatedAt"],
            "nmID": sync_cursor["nmID"],
        }

    with temp.open("w", encoding="utf-8") as stream:
        json.dump(payload, stream, ensure_ascii=False, separators=(",", ":"))
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(temp, path)


def wb_api_on_account_changed(_event=None):
    """Persist the active seller and immediately isolate the in-memory catalogue."""
    global _wb_api_cards, _wb_api_blocked_rows, _wb_api_blocked_card_map
    global _wb_api_blocked_edit_cards, _wb_api_blocked_view_active, _wb_api_blocked_account
    selected = wb_api_account_var.get()
    previous_blocked_account = globals().get("_wb_api_blocked_account")
    previous_full_cache = globals().get("_wb_api_blocked_card_map", {})
    previous_blocked_edits = globals().get("_wb_api_blocked_edit_cards", {})
    pending_previous_edits = [
        card for card in previous_blocked_edits.values()
        if card.get("_wb_loader_pending_fields")
        or str(card.get("_wb_loader_new_title", card.get("title", ""))).strip()
           != str(card.get("title", "")).strip()
    ]
    if previous_blocked_account and previous_full_cache and pending_previous_edits:
        previous_full_cache.update(previous_blocked_edits)
        try:
            _wb_api_write_catalog_cache(list(previous_full_cache.values()), previous_blocked_account)
        except Exception as exc:
            log(f"WB API: не удалось сохранить правки перед переключением кабинета: {exc}")
    try:
        _wb_api_account_settings_path().write_text(
            json.dumps({"account": selected}, ensure_ascii=False), encoding="utf-8"
        )
    except Exception as exc:
        log(f"WB API: не удалось сохранить активный ИП: {exc}")
    # Never leave the previous seller's cards visible after switching accounts.
    _wb_api_cards = {}
    if "_wb_api_blocked_rows" in globals():
        _wb_api_blocked_rows = []
        _wb_api_blocked_card_map = {}
        _wb_api_blocked_edit_cards = {}
        _wb_api_blocked_account = None
        _wb_api_blocked_view_active = False
        try:
            _wb_api_blocked_show_catalog()
        except Exception:
            pass
    try:
        cached = _wb_api_read_catalog_cache(selected)
        if cached:
            cards, saved_at = cached
            _wb_api_cards = {str(c["nmID"]): c for c in cards if c.get("nmID") is not None}
            _wb_api_update_refresh_button(saved_at)
            _wb_api_progress_var.set(f"Локальный каталог {selected}: {len(_wb_api_cards)} карточек · {saved_at}")
            wb_api_status_var.set(f"Активен {selected} · показан его отдельный каталог")
        else:
            _wb_api_update_refresh_button(None)
            _wb_api_progress_var.set(f"Для {selected} локальный каталог ещё не загружен")
            wb_api_status_var.set(f"Активен {selected} · нажмите «Загрузить карточки WB»")
    except Exception as exc:
        _wb_api_progress_var.set("Не удалось прочитать локальный каталог")
        wb_api_status_var.set(str(exc))
    _wb_api_refresh_tree()
    _wb_api_update_continue_button()
    wb_api_update_token_indicator()


def wb_api_load_cards(force_refresh=False):
    global _wb_api_running, _wb_api_cards
    if _wb_api_running:
        return
    selected_account = wb_api_account_var.get()
    token = None
    if force_refresh:
        try:
            token = _wb_api_get_token(selected_account)
        except Exception as exc:
            messagebox.showwarning("WB API", str(exc), parent=wb_api_frame)
            return
    _wb_api_running = True
    wb_api_status_var.set("Загружаю карточки из Wildberries…")
    _wb_api_progress_var.set("Подключение к WB…")
    wb_api_progressbar.start(12)
    wb_api_load_button.config(state="disabled")
    log("WB API: начата загрузка списка карточек (только чтение)")

    def worker():
        try:
            def report_progress(done, page, batch_size, phase=""):
                def _update_progress(d=done, p=page, ph=phase):
                    suffix = f" · {ph}" if ph else ""
                    _wb_api_progress_var.set(
                        f"Получено карточек: {d:,} · страница: {p}{suffix}".replace(",", " ")
                    )
                    wb_api_status_var.set(f"Синхронизация карточек WB… получено {d}")
                root.after(0, _update_progress)

            selected_prefix = wb_api_load_prefix_var.get().strip()
            prefix = "" if selected_prefix == "Все артикулы" else selected_prefix.strip().upper()
            cached = _wb_api_read_catalog_cache(selected_account)

            if cached is not None and not force_refresh:
                all_cards, saved_at = cached
                root.after(0, lambda stamp=saved_at: _wb_api_update_refresh_button(stamp))
                report_progress(
                    len(all_cards), 0, len(all_cards),
                    "локальный каталог" + (f" от {saved_at}" if saved_at else ""),
                )

            elif force_refresh:
                if cached is not None:
                    all_cards, _saved_at = cached
                    saved_cursor = _wb_api_read_catalog_sync_cursor(selected_account)
                else:
                    all_cards = []
                    saved_cursor = None

                if saved_cursor:
                    base_count = len(all_cards)

                    def report_incremental(done, page, batch_size, phase=""):
                        report_progress(
                            base_count + done,
                            page,
                            batch_size,
                            "инкрементально · " + (phase or "получение изменений"),
                        )

                    changed_cards, latest_cursor = _wb_api_fetch_all_cards(
                        token,
                        progress_callback=report_incremental,
                        vendor_prefix="",
                        start_cursor=saved_cursor,
                        return_cursor=True,
                    )
                    all_cards = _wb_api_merge_incremental_cards(all_cards, changed_cards)
                    _wb_api_write_catalog_cache(
                        all_cards,
                        selected_account,
                        sync_cursor=latest_cursor,
                    )
                    log(
                        f"WB API: инкрементальная синхронизация завершена · "
                        f"account={selected_account} · изменено/добавлено={len(changed_cards)} · "
                        f"в локальном каталоге={len(all_cards)} · "
                        f"cursor={latest_cursor}"
                    )
                    report_progress(
                        len(all_cards), 0, len(changed_cards),
                        f"локальный каталог + {len(changed_cards)} новых/изменённых карточек",
                    )
                else:
                    # Existing v182 and older caches do not contain a WB cursor.
                    # Perform one full pass to establish a trustworthy cursor.
                    all_cards, latest_cursor = _wb_api_fetch_all_cards(
                        token,
                        progress_callback=report_progress,
                        vendor_prefix="",
                        return_cursor=True,
                    )
                    _wb_api_write_catalog_cache(
                        all_cards,
                        selected_account,
                        sync_cursor=latest_cursor,
                    )
                    log(
                        f"WB API: первичная полная синхронизация завершена · "
                        f"account={selected_account} · cards={len(all_cards)} · "
                        f"cursor={latest_cursor}"
                    )
                    report_progress(
                        len(all_cards), 0, len(all_cards),
                        "полная синхронизация завершена · курсор сохранён",
                    )

                root.after(
                    0,
                    lambda: _wb_api_update_refresh_button(time.strftime("%Y-%m-%d %H:%M:%S")),
                )

            else:
                raise RuntimeError(
                    "Локальный каталог для этого ИП ещё не сохранён. "
                    "Нажмите «ОБНОВИТЬ КАТАЛОГ» — первое обновление загрузит все карточки "
                    "и сохранит курсор для последующих быстрых синхронизаций."
                )

            if prefix:
                cards = [
                    c for c in all_cards
                    if str(c.get("vendorCode", "")).strip().upper().startswith(prefix)
                ]
            else:
                cards = all_cards
            result = {str(c["nmID"]): c for c in cards}
            error = None
        except Exception as exc:
            result, error = None, str(exc)
        def finish():
            global _wb_api_running, _wb_api_cards
            _wb_api_running = False
            wb_api_load_button.config(state="normal")
            wb_api_progressbar.stop()
            if error:
                wb_api_status_var.set("Ошибка загрузки карточек")
                _wb_api_progress_var.set("Загрузка прервана — см. сообщение об ошибке")
                log("WB API: ошибка загрузки: " + error)
                messagebox.showerror("WB API — загрузка карточек", error, parent=wb_api_frame)
                return
            if wb_api_account_var.get() != selected_account:
                log(f"WB API: результат загрузки {selected_account} не показан — активный ИП уже переключён на {wb_api_account_var.get()}")
                return
            _wb_api_cards = result
            loaded_prefix = wb_api_load_prefix_var.get().strip()
            wb_api_status_var.set("Карточки загружены · режим чтения")
            _wb_api_progress_var.set(
                f"Готово · показано: {len(result)}" +
                (f" · фильтр {loaded_prefix}" if loaded_prefix != "Все артикулы" else " · весь каталог") +
                " · каталог сохранён локально"
            )
            _wb_api_refresh_tree()
            _wb_api_update_continue_button()
            service_labels["wb"].config(text="● каталог готов", fg=GREEN)
            current_stage_value.config(text="Каталог WB готов")
            current_mode_badge.config(text="ГОТОВО", fg=GREEN)
            log(f"WB API: загружено карточек — {len(result)}")
        try:
            root.after(0, finish)
        except tk.TclError:
            # Application is closing; there is no UI left to update.
            pass
    threading.Thread(target=worker, daemon=True).start()


def wb_api_edit_selected_title(event=None):
    selected = _wb_api_selected_nm_ids()
    if not selected:
        messagebox.showinfo("Название карточки", "Сначала выберите карточку в таблице.", parent=wb_api_frame)
        return
    nm_id = selected[0]
    card = _wb_api_active_cards().get(nm_id)
    if not card:
        return
    current = str(card.get("_wb_loader_new_title", card.get("title", "")))
    win = tk.Toplevel(root)
    win.title(f"Новое название — nmID {nm_id}")
    win.configure(bg=PANEL)
    win.transient(root)
    win.grab_set()
    tk.Label(win, text=f"Артикул продавца: {card.get('vendorCode','')}\nТекущее название: {card.get('title','')}", bg=PANEL, fg=WHITE, justify="left", wraplength=560).pack(fill="x", padx=16, pady=(16, 8))
    value = tk.StringVar(value=current)
    entry = tk.Entry(win, textvariable=value, width=78, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat")
    entry.pack(fill="x", padx=16, pady=8, ipady=8)
    entry.focus_set()
    entry.selection_range(0, "end")
    # Ensure clipboard shortcuts also work in the modal title editor.
    for _paste_sequence in ("<Control-v>", "<Control-V>", "<Shift-Insert>"):
        entry.bind(_paste_sequence, _wb_clipboard_paste, add="+")
    def save():
        new_title = value.get().strip()
        if not new_title:
            messagebox.showwarning("Название", "Название не должно быть пустым.", parent=win)
            return
        if len(new_title) > 60:
            messagebox.showwarning("Название", "Название длиннее 60 символов. Проверьте ограничение WB.", parent=win)
            return
        card["_wb_loader_new_title"] = new_title
        _wb_api_refresh_active_tree()
        _wb_api_update_continue_button()
        win.destroy()
    buttons = tk.Frame(win, bg=PANEL)
    buttons.pack(fill="x", padx=16, pady=(8, 16))
    tk.Button(buttons, text="Сохранить новое название", command=save, bg=PURPLE, fg=WHITE, relief="flat", padx=12, pady=7).pack(side="left")
    tk.Button(buttons, text="Отмена", command=win.destroy, bg=PANEL_3, fg=WHITE, relief="flat", padx=12, pady=7).pack(side="left", padx=8)
    entry.bind("<Return>", lambda _e: save())




def wb_api_open_card_details():
    """Показывает полный ответ WB и даёт редактировать поддерживаемые поля карточки."""
    selected = wb_api_tree.selection()
    if not selected:
        messagebox.showinfo("Карточка WB", "Сначала выберите карточку в таблице.", parent=wb_api_frame)
        return
    card = _wb_api_cards.get(selected[0])
    if not card:
        return

    # Полный объект показываем отдельно, включая системные поля и вложенные данные.
    full_snapshot = {k: v for k, v in card.items() if not str(k).startswith("_wb_loader_")}
    editable_keys = ("vendorCode", "brand", "title", "description", "dimensions", "characteristics", "sizes")
    editable = {k: card[k] for k in editable_keys if k in card}
    if "title" not in editable:
        editable["title"] = str(card.get("title", ""))
    pending = card.get("_wb_loader_pending_fields", {})
    if isinstance(pending, dict):
        editable.update(pending)
    if "_wb_loader_new_title" in card:
        editable["title"] = card["_wb_loader_new_title"]

    win = tk.Toplevel(root)
    win.title(f"Полная карточка WB — nmID {card.get('nmID', '')}")
    win.configure(bg=PANEL)
    win.transient(root)
    win.geometry("1050x780")
    win.minsize(780, 560)
    outer = tk.Frame(win, bg=PANEL)
    outer.pack(fill="both", expand=True, padx=14, pady=12)
    tk.Label(outer, text=f"{card.get('vendorCode', '')} · nmID {card.get('nmID', '')}",
             bg=PANEL, fg=WHITE, font=("Segoe UI", 13, "bold")).pack(anchor="w")
    tk.Label(outer, text="Полные данные карточки, полученные от WB (только просмотр):",
             bg=PANEL, fg=GRAY).pack(anchor="w", pady=(8, 3))
    raw = tk.Text(outer, height=12, bg="#090C15", fg="#D9DEEA", insertbackground=WHITE,
                  relief="flat", wrap="none", font=("Consolas", 9))
    raw.pack(fill="both", expand=True)
    raw.insert("1.0", json.dumps(full_snapshot, ensure_ascii=False, indent=2))
    raw.configure(state="disabled")

    tk.Label(outer, text="Редактируемые поля (JSON). Можно менять описание, бренд, габариты, характеристики и размеры.",
             bg=PANEL, fg=WHITE, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(12, 4))
    tk.Label(outer, text="Не удаляйте обязательные поля. Структуру characteristics и sizes сохраняйте в формате JSON.",
             bg=PANEL, fg=GRAY, wraplength=980, justify="left").pack(anchor="w", pady=(0, 5))
    editor = tk.Text(outer, height=14, bg=PANEL_2, fg=WHITE, insertbackground=WHITE,
                    relief="flat", wrap="none", font=("Consolas", 9))
    editor.pack(fill="both", expand=True)
    editor.insert("1.0", json.dumps(editable, ensure_ascii=False, indent=2))

    def save_pending():
        try:
            data = json.loads(editor.get("1.0", "end-1c"))
            if not isinstance(data, dict):
                raise ValueError("Нужно указать JSON-объект {...}.")
            unknown = sorted(set(data) - set(editable_keys))
            if unknown:
                raise ValueError("Нельзя редактировать эти поля в этом редакторе: " + ", ".join(unknown))
            if not str(data.get("vendorCode", card.get("vendorCode", ""))).strip():
                raise ValueError("Артикул продавца vendorCode не может быть пустым.")
            if not str(data.get("title", card.get("title", ""))).strip():
                raise ValueError("Название title не может быть пустым.")
            if len(str(data.get("title", card.get("title", "")))) > 60:
                raise ValueError("Название длиннее 60 символов. Проверьте ограничение WB.")
            for key in ("dimensions", "characteristics", "sizes"):
                if key in data and not isinstance(data[key], (dict, list)):
                    raise ValueError(f"Поле {key} должно быть JSON-объектом или массивом.")
        except Exception as exc:
            messagebox.showerror("Проверка карточки", str(exc), parent=win)
            return

        original = {k: card[k] for k in editable_keys if k in card}
        merged = dict(original)
        merged.update(data)
        changes = {k: v for k, v in merged.items() if original.get(k) != v or (k in data and k not in original)}
        if not changes:
            messagebox.showinfo("Карточка WB", "Изменений нет.", parent=win)
            return
        card["_wb_loader_pending_fields"] = changes
        if "title" in changes:
            card["_wb_loader_new_title"] = str(changes["title"])
        _wb_api_refresh_tree()
        wb_api_status_var.set(f"Подготовлены изменения полей карточки {card.get('vendorCode', '')}")
        messagebox.showinfo("Карточка WB", f"Подготовлено изменённых полей: {len(changes)}. В WB пока ничего не отправлено.", parent=win)
        win.destroy()

    buttons = tk.Frame(outer, bg=PANEL)
    buttons.pack(fill="x", pady=(10, 0))
    tk.Button(buttons, text="Сохранить правки карточки", command=save_pending,
              bg=PURPLE, fg=WHITE, relief="flat", padx=14, pady=8).pack(side="left")
    tk.Button(buttons, text="Закрыть", command=win.destroy,
              bg=PANEL_3, fg=WHITE, relief="flat", padx=14, pady=8).pack(side="left", padx=8)


def wb_api_bulk_edit_titles():
    """Set one common title for every card whose seller article contains a fragment."""
    active_cards = _wb_api_active_cards()
    if not active_cards:
        messagebox.showinfo("Массовое редактирование", "Сначала загрузите карточки WB.", parent=wb_api_frame)
        return

    win = tk.Toplevel(root)
    win.title("Массовое изменение названий")
    win.configure(bg=PANEL)
    win.transient(root)
    win.grab_set()
    win.geometry("700x390")
    win.minsize(620, 350)

    tk.Label(
        win, text="Массовое изменение названий карточек",
        bg=PANEL, fg=WHITE, font=("Segoe UI", 14, "bold")
    ).pack(anchor="w", padx=18, pady=(16, 6))
    tk.Label(
        win,
        text=("Укажи часть артикула продавца — например 1SRST или OKPR2. "
              "Программа найдёт все карточки, в артикуле которых встречается этот фрагмент, "
              "и подготовит для них одно новое название. В WB ничего не отправляется до отдельного подтверждения."),
        bg=PANEL, fg=GRAY, wraplength=650, justify="left"
    ).pack(anchor="w", padx=18, pady=(0, 12))

    tk.Label(win, text="Часть артикула продавца:", bg=PANEL, fg=WHITE).pack(anchor="w", padx=18)
    fragment_var = tk.StringVar()
    fragment_entry = tk.Entry(win, textvariable=fragment_var, bg=PANEL_2, fg=WHITE,
                              insertbackground=WHITE, relief="flat")
    fragment_entry.pack(fill="x", padx=18, pady=(4, 10), ipady=7)

    tk.Label(win, text="Новое название для найденных карточек:", bg=PANEL, fg=WHITE).pack(anchor="w", padx=18)
    title_var = tk.StringVar()
    title_entry = tk.Entry(win, textvariable=title_var, bg=PANEL_2, fg=WHITE,
                           insertbackground=WHITE, relief="flat")
    title_entry.pack(fill="x", padx=18, pady=(4, 8), ipady=7)

    preview_var = tk.StringVar(value="Совпадений: введите часть артикула.")
    tk.Label(win, textvariable=preview_var, bg=PANEL, fg=BLUE, anchor="w").pack(fill="x", padx=18, pady=(2, 8))

    preview_box = tk.Text(win, height=6, bg=PANEL_2, fg=WHITE, insertbackground=WHITE,
                          relief="flat", wrap="word")
    preview_box.pack(fill="both", expand=True, padx=18, pady=(0, 10))
    preview_box.configure(state="disabled")

    def find_matches():
        fragment = fragment_var.get().strip().casefold()
        if not fragment:
            return []
        return [
            c for c in active_cards.values()
            if fragment in str(c.get("vendorCode", "")).casefold()
        ]

    def refresh_preview(*_):
        matches = find_matches()
        fragment = fragment_var.get().strip()
        preview_var.set(f"Совпадений по артикулу «{fragment}»: {len(matches)}" if fragment else
                        "Совпадений: введите часть артикула.")
        lines = [
            f"{c.get('vendorCode', '')}  |  nmID {c.get('nmID', '')}  |  {c.get('title', '')}"
            for c in matches[:30]
        ]
        if len(matches) > 30:
            lines.append(f"… и ещё {len(matches) - 30} карточек")
        preview_box.configure(state="normal")
        preview_box.delete("1.0", "end")
        preview_box.insert("1.0", "\n".join(lines))
        preview_box.configure(state="disabled")

    fragment_var.trace_add("write", refresh_preview)

    def apply_bulk():
        fragment = fragment_var.get().strip()
        new_title = title_var.get().strip()
        if not fragment:
            messagebox.showwarning("Массовое редактирование", "Укажи часть артикула, например 1SRST или OKPR2.", parent=win)
            return
        if not new_title:
            messagebox.showwarning("Массовое редактирование", "Новое название не должно быть пустым.", parent=win)
            return
        if len(new_title) > 60:
            messagebox.showwarning("Массовое редактирование", "Название длиннее 60 символов. Проверь ограничение WB.", parent=win)
            return
        matches = find_matches()
        if not matches:
            messagebox.showinfo("Массовое редактирование", "По этому фрагменту артикулов ничего не найдено.", parent=win)
            return
        to_change = [c for c in matches
                     if str(c.get("_wb_loader_new_title", c.get("title", ""))).strip() != new_title]
        if not to_change:
            messagebox.showinfo("Массовое редактирование", "У найденных карточек уже указано такое название.", parent=win)
            return
        sample = "\n".join(str(c.get("vendorCode", "")) for c in to_change[:10])
        if not messagebox.askyesno(
            "Подтверждение массовой правки",
            f"Подготовить новое название для {len(to_change)} карточек?\n\n"
            f"Фрагмент артикула: {fragment}\nНовое название: {new_title}\n\n"
            f"Примеры артикулов:\n{sample}\n\n"
            "Это только подготовка правок. Для отправки в WB потребуется отдельно нажать "
            "«Отправить изменения в WB». Продолжить?",
            parent=win
        ):
            return
        for card in to_change:
            card["_wb_loader_new_title"] = new_title
        _wb_api_refresh_active_tree()
        _wb_api_update_continue_button()
        wb_api_status_var.set(f"Подготовлено массовое изменение: {len(to_change)} карточек")
        log(f"WB API: массово подготовлены названия для {len(to_change)} карточек по фрагменту артикула {fragment}")
        win.destroy()

    buttons = tk.Frame(win, bg=PANEL)
    buttons.pack(fill="x", padx=18, pady=(0, 16))
    tk.Button(buttons, text="Применить ко всем найденным", command=apply_bulk,
              bg=PURPLE, fg=WHITE, relief="flat", padx=12, pady=8).pack(side="left")
    tk.Button(buttons, text="Отмена", command=win.destroy,
              bg=PANEL_3, fg=WHITE, relief="flat", padx=12, pady=8).pack(side="left", padx=8)
    fragment_entry.focus_set()



def _wb_api_get_subject_characteristics(cards):
    """Load the official WB characteristic dictionary for every subject in cards."""
    result = {}
    subject_ids = sorted({int(c.get("subjectID")) for c in cards
                          if str(c.get("subjectID", "")).isdigit()})
    token = _wb_api_get_token()
    for subject_id in subject_ids:
        answer = _wb_api_request(
            "GET", f"/content/v2/object/charcs/{subject_id}?locale=ru",
            token, timeout=30
        )
        rows = answer.get("data", []) if isinstance(answer, dict) else []
        result[subject_id] = [x for x in rows if isinstance(x, dict)]
        # WB documents a 600 ms interval for Content directory methods.
        time.sleep(0.65)
    return result


def _wb_api_clean_documents(documents):
    """Keep only writable document properties returned by cards/list."""
    if not isinstance(documents, dict):
        return {"items": [], "excludeDocuments": False}
    allowed = ("id", "type", "number", "productNumber", "tradeName", "applicant",
               "startDate", "endDate", "isEndless")
    items = []
    for doc in documents.get("items", []) or []:
        if not isinstance(doc, dict):
            continue
        clean = {k: doc[k] for k in allowed if k in doc and doc[k] is not None}
        if clean.get("type") is not None:
            items.append(clean)
    return {
        "items": items,
        "excludeDocuments": bool(documents.get("excludeDocuments", False)),
    }


def wb_api_bulk_edit_fields(selected_only=False):
    """Prepare bulk edits using WB subject characteristic IDs and documents API.
    When selected_only=True, only the rows selected in the currently visible table are targeted.
    """
    active_cards = _wb_api_active_cards()
    selected_card_ids = set(_wb_api_selected_nm_ids()) if selected_only else set()
    selected_cards = [
        active_cards[nm_id] for nm_id in selected_card_ids if nm_id in active_cards
    ]
    if selected_only and not selected_cards:
        messagebox.showinfo(
            "Редактирование выделенных товаров",
            "Сначала выделите одну или несколько карточек в текущей таблице.",
            parent=wb_api_frame,
        )
        return
    if not active_cards:
        messagebox.showinfo("Массовое редактирование", "Сначала загрузите карточки WB.", parent=wb_api_frame)
        return

    win = tk.Toplevel(root)
    win.title("Редактирование выделенных товаров" if selected_only else "Массовое изменение полей")
    win.configure(bg=PANEL)
    win.transient(root)
    win.grab_set()
    win.geometry("820x740")
    win.minsize(760, 660)

    tk.Label(win, text=("Редактирование выделенных товаров" if selected_only else "Массовое изменение полей карточек"),
             bg=PANEL, fg=WHITE, font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(16, 6))
    tk.Label(win,
             text=("Справочник характеристик загружается из WB по предметам карточек. "
                   "Изменения сначала подготавливаются локально; отправка выполняется отдельной кнопкой."),
             bg=PANEL, fg=GRAY, wraplength=770, justify="left").pack(anchor="w", padx=18, pady=(0, 12))

    form = tk.Frame(win, bg=PANEL)
    form.pack(fill="x", padx=18)

    def field(label, widget, row):
        tk.Label(form, text=label, bg=PANEL, fg=WHITE).grid(row=row, column=0, sticky="w", pady=(7, 2))
        widget.grid(row=row + 1, column=0, sticky="ew", pady=(0, 3), ipady=4)

    form.columnconfigure(0, weight=1)
    if selected_only:
        tk.Label(
            win,
            text=f"РЕЖИМ ВЫДЕЛЕНИЯ: будут изменены только выбранные карточки ({len(selected_cards)} шт.). "
                 "Фильтры группы, цвета и размера не применяются.",
            bg=PANEL, fg="#C79BFF", wraplength=770, justify="left",
        ).pack(anchor="w", padx=18, pady=(0, 8))
    prefix_var = tk.StringVar(value="FU-")
    prefix_box = ttk.Combobox(form, textvariable=prefix_var, state="readonly",
                              values=("FU-", "WP-", "SB-", "SHO-", "NA-", "KLEY-"))
    field("Группа (начало артикула)", prefix_box, 0)

    # Color filter: follows the same /WH and /BL seller-article suffixes as the main WB catalogue.
    color_frame = tk.Frame(form, bg=PANEL)
    color_frame.grid(row=2, column=0, sticky="ew", pady=(5, 0))
    tk.Label(color_frame, text="Цвет", bg=PANEL, fg=WHITE).pack(side="left", padx=(0, 8))
    color_var = tk.StringVar(value="Все цвета")
    color_box = ttk.Combobox(
        color_frame, textvariable=color_var, state="readonly",
        values=("Все цвета", "/WH", "/BL"), width=14
    )
    color_box.pack(side="left", fill="x", expand=True)

    # Size range filter: applies to cards containing at least one size in range.
    SIZE_ORDER = ("4XS", "3XS", "2XS", "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL")
    size_frame = tk.Frame(form, bg=PANEL)
    size_frame.grid(row=3, column=0, sticky="ew", pady=(5, 0))
    size_frame.columnconfigure(1, weight=1)
    size_frame.columnconfigure(3, weight=1)
    tk.Label(size_frame, text="Размер от", bg=PANEL, fg=WHITE).grid(row=0, column=0, sticky="w", padx=(0, 6))
    size_from_var = tk.StringVar(value="4XS")
    size_from_box = ttk.Combobox(
        size_frame, textvariable=size_from_var, state="readonly",
        values=("Все",) + SIZE_ORDER, width=10
    )
    size_from_box.grid(row=0, column=1, sticky="ew", padx=(0, 12))
    tk.Label(size_frame, text="Размер до", bg=PANEL, fg=WHITE).grid(row=0, column=2, sticky="w", padx=(0, 6))
    size_to_var = tk.StringVar(value="2XL")
    size_to_box = ttk.Combobox(
        size_frame, textvariable=size_to_var, state="readonly",
        values=("Все",) + SIZE_ORDER, width=10
    )
    size_to_box.grid(row=0, column=3, sticky="ew")
    if selected_only:
        # Keep widgets constructed for shared dialog logic, but do not show irrelevant filters.
        try:
            # Rows 0-3 are reserved for the prefix, colour and size filters.
            for _child in form.winfo_children():
                info = _child.grid_info()
                if info and int(info.get("row", 0)) <= 3:
                    _child.grid_remove()
        except Exception:
            pass

    mode_var = tk.StringVar(value="Характеристика WB")
    mode_box = ttk.Combobox(form, textvariable=mode_var, state="readonly",
                            values=("Характеристика WB", "ОКПД2", "Дополнительный GTIN",
                                    "Сертификат", "Декларация", "СГР", "Описание"))
    field("Что меняем", mode_box, 4)

    char_frame = tk.Frame(form, bg=PANEL)
    char_frame.grid(row=7, column=0, sticky="ew")
    char_frame.columnconfigure(0, weight=1)
    tk.Label(char_frame, text="Характеристика из справочника WB", bg=PANEL, fg=WHITE).grid(row=0, column=0, sticky="w", pady=(7, 2))
    char_var = tk.StringVar()
    char_box = ttk.Combobox(char_frame, textvariable=char_var, state="readonly")
    char_box.grid(row=1, column=0, sticky="ew", ipady=4)
    okpd_tools = tk.Frame(char_frame, bg=PANEL)
    okpd_tools.grid(row=2, column=0, sticky="ew", pady=(5, 0))
    okpd_search_var = tk.StringVar()
    tk.Entry(okpd_tools, textvariable=okpd_search_var, bg=PANEL_2, fg=WHITE,
             insertbackground=WHITE, relief="flat").pack(side="left", fill="x", expand=True, ipady=5)
    okpd_code_var = tk.StringVar()
    # Editable: the seller may paste/type an exact WB code as well as choose a result.
    okpd_code_box = ttk.Combobox(okpd_tools, textvariable=okpd_code_var, state="normal", width=34)
    okpd_code_box.pack(side="left", padx=(6, 0), ipady=3)

    value_frame = tk.Frame(form, bg=PANEL)
    value_frame.grid(row=8, column=0, sticky="ew")
    value_frame.columnconfigure(0, weight=1)
    value_label = tk.Label(value_frame, text="Новое значение", bg=PANEL, fg=WHITE)
    value_label.grid(row=0, column=0, sticky="w", pady=(7, 2))
    value_box = tk.Text(value_frame, height=3, bg=PANEL_2, fg=WHITE,
                        insertbackground=WHITE, relief="flat", wrap="word")
    value_box.grid(row=1, column=0, sticky="ew", pady=(0, 3))

    gtin_frame = tk.Frame(form, bg=PANEL)
    gtin_frame.grid(row=8, column=0, sticky="ew")
    gtin_frame.columnconfigure(0, weight=1)
    tk.Label(
        gtin_frame, text="Дополнительный GTIN (только для продавцов РФ)",
        bg=PANEL, fg=WHITE
    ).grid(row=0, column=0, sticky="w", pady=(7, 2))
    gtin_var = tk.StringVar()
    gtin_entry = tk.Entry(
        gtin_frame, textvariable=gtin_var, bg=PANEL_2, fg=WHITE,
        insertbackground=WHITE, relief="flat"
    )
    gtin_entry.grid(row=1, column=0, sticky="ew", ipady=6)
    tk.Label(
        gtin_frame,
        text=("GTIN должен уже присутствовать в skus хотя бы одной другой карточки. "
              "Не заменяет баркоды размеров."),
        bg=PANEL, fg=GRAY, wraplength=760, justify="left"
    ).grid(row=2, column=0, sticky="w", pady=(4, 0))

    docs_frame = tk.Frame(form, bg=PANEL)
    docs_frame.grid(row=9, column=0, sticky="ew")
    docs_frame.columnconfigure(0, weight=1)
    docs_frame.columnconfigure(1, weight=1)
    doc_number_var = tk.StringVar()
    doc_start_var = tk.StringVar()
    doc_end_var = tk.StringVar()
    doc_trade_var = tk.StringVar()
    tk.Label(docs_frame, text="Номер документа", bg=PANEL, fg=WHITE).grid(row=0, column=0, sticky="w", pady=(7, 2))
    tk.Entry(docs_frame, textvariable=doc_number_var, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat").grid(row=1, column=0, sticky="ew", padx=(0, 8), ipady=6)
    tk.Label(docs_frame, text="Дата регистрации / начала (ГГГГ-ММ-ДД)", bg=PANEL, fg=WHITE).grid(row=0, column=1, sticky="w", pady=(7, 2))
    tk.Entry(docs_frame, textvariable=doc_start_var, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat").grid(row=1, column=1, sticky="ew", ipady=6)
    tk.Label(docs_frame, text="Дата окончания (ГГГГ-ММ-ДД)", bg=PANEL, fg=WHITE).grid(row=2, column=0, sticky="w", pady=(7, 2))
    tk.Entry(docs_frame, textvariable=doc_end_var, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat").grid(row=3, column=0, sticky="ew", padx=(0, 8), ipady=6)
    tk.Label(docs_frame, text="Торговое наименование (если нужно)", bg=PANEL, fg=WHITE).grid(row=2, column=1, sticky="w", pady=(7, 2))
    tk.Entry(docs_frame, textvariable=doc_trade_var, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat").grid(row=3, column=1, sticky="ew", ipady=6)
    tk.Label(docs_frame, text="Документы WB перезаписываются целиком: остальные документы карточки будут сохранены.",
             bg=PANEL, fg=GRAY, wraplength=760, justify="left").grid(row=4, column=0, columnspan=2, sticky="w", pady=(7, 0))

    status_var = tk.StringVar(value="Загружаю справочник характеристик WB…")
    tk.Label(win, textvariable=status_var, bg=PANEL, fg=BLUE, wraplength=780, justify="left").pack(anchor="w", padx=18, pady=8)
    preview = tk.Text(win, height=10, bg=PANEL_2, fg=WHITE, relief="flat", wrap="word")
    preview.pack(fill="both", expand=True, padx=18, pady=(0, 10))
    preview.configure(state="disabled")

    doc_types = {"Сертификат": 1, "Декларация": 2, "СГР": 3}
    dictionaries = {}
    dictionary_error = None
    okpd_code_subjects = {}

    def _wb_size_rank(value):
        normalized = re.sub(r"\s+", "", str(value or "").upper()).replace("Х", "X")
        try:
            return SIZE_ORDER.index(normalized)
        except ValueError:
            return None

    def _wb_card_has_size_in_range(card):
        start = size_from_var.get()
        end = size_to_var.get()
        if start == "Все" and end == "Все":
            return True
        start_rank = _wb_size_rank(start) if start != "Все" else 0
        end_rank = _wb_size_rank(end) if end != "Все" else len(SIZE_ORDER) - 1
        if start_rank is None or end_rank is None or start_rank > end_rank:
            return False
        sizes = card.get("sizes", [])
        if not isinstance(sizes, list):
            return False
        for size in sizes:
            if not isinstance(size, dict):
                continue
            candidates = (size.get("techSize"), size.get("wbSize"))
            for candidate in candidates:
                rank = _wb_size_rank(candidate)
                if rank is not None and start_rank <= rank <= end_rank:
                    return True
        return False

    def group_cards():
        # Explicit selection takes precedence over prefix/color/size filters.
        # This prevents accidentally changing similar but unselected products.
        if selected_only:
            return list(selected_cards)
        prefix = prefix_var.get().strip().upper()
        selected_color = color_var.get()
        cards = []
        for card in active_cards.values():
            vendor = str(card.get("vendorCode", "")).strip().upper()
            if not vendor.startswith(prefix):
                continue
            if selected_color in ("/WH", "/BL"):
                # Match the exact color suffix, not an arbitrary occurrence in the article.
                if not re.search(r"/" + re.escape(selected_color[1:]) + r"(?:$|[^A-Z0-9])", vendor):
                    continue
            cards.append(card)
        return [card for card in cards if _wb_card_has_size_in_range(card)]

    def load_dictionary():
        nonlocal dictionary_error
        cards = group_cards()
        try:
            dictionaries.clear()
            dictionaries.update(_wb_api_get_subject_characteristics(cards))
            dictionary_error = None
        except Exception as exc:
            dictionary_error = str(exc)

        # Merge official WB dictionaries across all subjects in this seller group.
        by_id = {}
        document_charc_ids = {15001135, 15001136, 15001137, 15001138,
                              62945173, 15000785, 15004302, 15001574,
                              15002355, 15002356, 15002357, 15003071,
                              15003939, 15003924, 15003925, 15003920,
                              15003921, 1897013, 15004284}
        for rows in dictionaries.values():
            for item in rows:
                cid = item.get("charcID")
                name = str(item.get("name", "")).strip()
                # WB marks fields such as title/brand/description as named
                # request properties. They must not be sent in characteristics[].
                if (cid is not None and name and int(cid) not in document_charc_ids
                        and item.get("existNamedField") is not True
                        and int(item.get("charcType", 1) or 0) != 0):
                    by_id[int(cid)] = item
        # Fallback to characteristics already returned with cards if a subject
        # dictionary is unavailable, without inventing IDs or names.
        if not by_id:
            for card in cards:
                for item in card.get("characteristics", []) or []:
                    if isinstance(item, dict) and item.get("id") is not None and item.get("name"):
                        by_id[int(item["id"])] = {"charcID": int(item["id"]), "name": str(item["name"])}
        ordered = sorted(by_id.values(), key=lambda x: str(x.get("name", "")).casefold())
        char_box["values"] = [f'{x["name"]}  [ID {x["charcID"]}]' for x in ordered]
        # Prefer OKPD2 if it is present in the WB subject dictionary.
        okpd = next((x for x in ordered if "окпд" in str(x.get("name", "")).casefold()), None)
        if okpd:
            char_var.set(f'{okpd["name"]}  [ID {okpd["charcID"]}]')
        elif ordered and not char_var.get():
            char_var.set(f'{ordered[0]["name"]}  [ID {ordered[0]["charcID"]}]')
        if dictionary_error:
            status_var.set("Не удалось получить справочник WB; показаны только характеристики, уже присутствующие в карточках. " + dictionary_error[:220])
        else:
            status_var.set(f"Справочник WB загружен · предметов: {len(dictionaries)} · характеристик: {len(ordered)}")

    def search_okpd_codes():
        # Official WB directory: result is scoped to each subjectId in the selected group.
        import urllib.parse
        fragment = okpd_search_var.get().strip()
        subjects = sorted({int(c.get("subjectID")) for c in group_cards()
                           if str(c.get("subjectID", "")).isdigit()})
        if not subjects:
            messagebox.showwarning("ОКПД2", "У карточек выбранной группы отсутствует subjectID.", parent=win)
            return
        try:
            token = _wb_api_get_token()
            combined = {}
            for subject_id in subjects:
                query = f"?subjectId={subject_id}&locale=ru"
                if fragment:
                    query += "&search=" + urllib.parse.quote(fragment, safe=".")
                answer = _wb_api_request("GET", "/api/content/v2/directory/okpd" + query,
                                         token, timeout=30)
                rows = answer.get("data", []) if isinstance(answer, dict) else []
                for row in rows:
                    code = str(row.get("okpd2", "")).strip()
                    if code:
                        combined.setdefault(code, {"description": str(row.get("description", "")), "subjects": set()})
                        combined[code]["subjects"].add(subject_id)
                time.sleep(0.12)
            okpd_code_subjects.clear()
            okpd_code_subjects.update(combined)
            values = [f'{code} — {data["description"]}' for code, data in sorted(combined.items())]
            okpd_code_box["values"] = values
            if values:
                okpd_code_var.set(values[0])
                status_var.set(f"Справочник ОКПД2 WB: найдено кодов {len(values)} для предметов {len(subjects)}")
            else:
                status_var.set("WB не вернул коды ОКПД2 по этому фрагменту. Попробуй сократить поиск.")
        except Exception as exc:
            messagebox.showerror("ОКПД2 — справочник WB", str(exc), parent=win)

    tk.Button(okpd_tools, text="Найти ОКПД2 в WB", command=search_okpd_codes,
              bg=PANEL_3, fg=WHITE, relief="flat", padx=8).pack(side="left", padx=(6, 0))
    okpd_code_box.bind("<Return>", lambda _event: search_okpd_codes())

    def refresh(*_):
        mode = mode_var.get()
        if mode == "Характеристика WB":
            char_frame.grid()
            okpd_tools.grid_remove()
            value_frame.grid()
            gtin_frame.grid_remove()
            docs_frame.grid_remove()
            value_label.configure(text="Новое значение характеристики")
        elif mode == "ОКПД2":
            char_frame.grid()
            value_frame.grid()
            gtin_frame.grid_remove()
            docs_frame.grid_remove()
            okpd_tools.grid()
            value_label.configure(text="Код ОКПД2 (выбери код из справочника WB ниже)")
        elif mode == "Дополнительный GTIN":
            char_frame.grid_remove()
            okpd_tools.grid_remove()
            value_frame.grid_remove()
            gtin_frame.grid()
            docs_frame.grid_remove()
            okpd = next((v for v in char_box["values"] if "окпд" in v.casefold()), None)
            if okpd:
                char_var.set(okpd)
            selected_code = okpd_code_var.get().split(" — ", 1)[0].strip()
            if selected_code and selected_code in okpd_code_subjects:
                value_box.delete("1.0", "end")
                value_box.insert("1.0", selected_code)
        elif mode in doc_types:
            char_frame.grid_remove()
            gtin_frame.grid_remove()
            value_frame.grid_remove()
            docs_frame.grid()
        else:
            char_frame.grid_remove()
            gtin_frame.grid_remove()
            docs_frame.grid_remove()
            value_frame.grid()
            value_label.configure(text="Новое описание")
        found = group_cards()
        preview.configure(state="normal")
        preview.delete("1.0", "end")
        lines = [f'{c.get("vendorCode", "")} | nmID {c.get("nmID", "")} | {c.get("title", "")}' for c in found[:35]]
        if len(found) > 35:
            lines.append(f"… ещё {len(found) - 35} карточек")
        preview.insert("1.0", "\n".join(lines) or "В выбранной группе карточки не найдены.")
        preview.configure(state="disabled")
        if not dictionary_error:
            status_var.set(
                f"Карточек: {len(found)} · цвет: {color_var.get()} · "
                f"размеры: {size_from_var.get()}–{size_to_var.get()} · "
                f"справочник WB: {sum(len(v) for v in dictionaries.values())} характеристик"
            )

    def on_prefix_change(*_):
        load_dictionary()
        refresh()

    prefix_var.trace_add("write", on_prefix_change)
    color_var.trace_add("write", on_prefix_change)
    size_from_var.trace_add("write", refresh)
    size_to_var.trace_add("write", refresh)
    mode_var.trace_add("write", refresh)
    def use_selected_okpd(*_):
        code = okpd_code_var.get().split(" — ", 1)[0].strip()
        if code:
            value_box.delete("1.0", "end")
            value_box.insert("1.0", code)
    okpd_code_var.trace_add("write", use_selected_okpd)
    load_dictionary()
    refresh()

    def parse_char_value(raw, metadata, current_value):
        # WB accepts arrays of strings or a number depending on charcType.
        charc_type = metadata.get("charcType")
        if charc_type == 4 or isinstance(current_value, (int, float)):
            try:
                return float(raw.replace(",", ".")) if "." in raw or "," in raw else int(raw)
            except ValueError:
                raise ValueError("Для этой характеристики WB ожидает число.")
        if charc_type == 0:
            raise ValueError("WB пометил эту характеристику как неиспользуемую.")
        return [x.strip() for x in raw.split(";") if x.strip()]

    def prepare():
        found = group_cards()
        mode = mode_var.get()
        raw_value = value_box.get("1.0", "end-1c").strip()
        if mode == "Дополнительный GTIN":
            raw_value = gtin_var.get().strip()
        if mode == "ОКПД2":
            # The editable result field also accepts a code pasted by the user.
            typed_code = okpd_code_var.get().strip()
            if typed_code:
                raw_value = typed_code.split(" — ", 1)[0].strip()
        if not found:
            messagebox.showinfo("Массовая правка", "По выбранной группе карточки не найдены.", parent=win)
            return
        if mode in ("Характеристика WB", "ОКПД2", "Описание", "Дополнительный GTIN") and not raw_value:
            messagebox.showwarning("Массовая правка", "Новое значение не должно быть пустым.", parent=win)
            return
        if mode == "Дополнительный GTIN":
            if not raw_value.isdigit() or len(raw_value) not in (8, 12, 13, 14):
                messagebox.showwarning(
                    "Дополнительный GTIN",
                    "Укажи GTIN только цифрами (8, 12, 13 или 14 знаков).",
                    parent=win
                )
                return
            known_skus = {
                str(sku).strip()
                for existing_card in active_cards.values()
                for existing_size in (existing_card.get("sizes", []) or [])
                if isinstance(existing_size, dict)
                for sku in (existing_size.get("skus", []) or [])
            }
            if raw_value not in known_skus:
                if not messagebox.askyesno(
                    "Проверка дополнительного GTIN",
                    "Этот GTIN не найден среди skus загруженных карточек. "
                    "WB указывает, что дополнительный GTIN можно ставить только если "
                    "тот же номер уже указан в skus одной из карточек. Продолжить подготовку?",
                    parent=win
                ):
                    return
        if mode == "Описание" and len(raw_value) > 5000:
            messagebox.showwarning("Описание", "Описание длиннее 5000 символов — проверь ограничение WB.", parent=win)
            return

        changed = []
        skipped = 0
        doc_type = doc_types.get(mode)
        selected_meta = None
        if mode in ("Характеристика WB", "ОКПД2"):
            selected = char_var.get().strip()
            try:
                selected_id = int(selected.rsplit("ID ", 1)[1].rstrip("]"))
            except Exception:
                messagebox.showwarning("Массовая правка", "Выбери характеристику из справочника WB.", parent=win)
                return
            for rows in dictionaries.values():
                selected_meta = next((x for x in rows if int(x.get("charcID", -1)) == selected_id), None)
                if selected_meta:
                    break
            if mode == "ОКПД2" and "окпд" not in str((selected_meta or {}).get("name", selected)).casefold():
                messagebox.showwarning("ОКПД2", "В справочнике WB не найдена характеристика ОКПД2 для выбранной группы. Выбери ОКПД2 в списке характеристик, если WB её предоставляет для этого предмета.", parent=win)
                return
            if mode == "ОКПД2" and raw_value not in okpd_code_subjects:
                # Validate manually entered code against WB's subject-scoped directory.
                # A code is accepted only if WB returns this exact code for at least
                # one subject in the selected seller group; cards of other subjects
                # are skipped below.
                import urllib.parse
                subjects_for_lookup = sorted({
                    int(c.get("subjectID")) for c in found
                    if str(c.get("subjectID", "")).isdigit()
                })
                token = _wb_api_get_token()
                verified_subjects = set()
                for subject_id in subjects_for_lookup:
                    query = ("?subjectId=" + str(subject_id) + "&search="
                             + urllib.parse.quote(raw_value, safe="." ) + "&locale=ru")
                    answer = _wb_api_request(
                        "GET", "/api/content/v2/directory/okpd" + query,
                        token, timeout=30
                    )
                    rows = answer.get("data", []) if isinstance(answer, dict) else []
                    if any(str(row.get("okpd2", "")).strip() == raw_value
                           for row in rows if isinstance(row, dict)):
                        verified_subjects.add(subject_id)
                    time.sleep(0.65)
                if not verified_subjects:
                    messagebox.showwarning(
                        "ОКПД2",
                        "WB не подтвердил этот код для предметов выбранной группы. "
                        "Введи начало кода в поле поиска слева и нажми «Найти ОКПД2 в WB», "
                        "либо выбери точный код из списка.", parent=win
                    )
                    return
                okpd_code_subjects[raw_value] = {
                    "description": "Код проверен через справочник WB",
                    "subjects": verified_subjects,
                }

        doc_start = doc_start_var.get().strip()
        doc_end = doc_end_var.get().strip()
        if doc_type:
            if not doc_number_var.get().strip():
                messagebox.showwarning("Документы", "Укажи номер документа.", parent=win)
                return
            for date_value in (doc_start, doc_end):
                if date_value:
                    try:
                        time.strptime(date_value, "%Y-%m-%d")
                    except ValueError:
                        messagebox.showwarning("Документы", "Даты указывай в формате ГГГГ-ММ-ДД.", parent=win)
                        return

        for card in found:
            changes = {}
            if mode == "Описание":
                changes["description"] = raw_value
            elif mode == "Дополнительный GTIN":
                changes["gtin"] = raw_value
            elif mode in ("Характеристика WB", "ОКПД2"):
                card_meta = None
                subject_id = card.get("subjectID")
                for item in dictionaries.get(int(subject_id), []) if str(subject_id).isdigit() else []:
                    if int(item.get("charcID", -1)) == selected_id:
                        card_meta = item
                        break
                if card_meta is None:
                    skipped += 1
                    continue
                if mode == "ОКПД2":
                    subject_id_int = int(subject_id) if str(subject_id).isdigit() else None
                    if subject_id_int not in okpd_code_subjects.get(raw_value, {}).get("subjects", set()):
                        skipped += 1
                        continue
                old_chars = card.get("characteristics", [])
                if not isinstance(old_chars, list):
                    skipped += 1
                    continue
                new_chars = []
                old_value = None
                for item in old_chars:
                    if not isinstance(item, dict) or item.get("id") is None:
                        continue
                    item_id = int(item.get("id"))
                    value = item.get("value")
                    if item_id == selected_id:
                        old_value = value
                    new_chars.append({"id": item_id, "value": value})
                try:
                    new_value = parse_char_value(raw_value, card_meta, old_value)
                except ValueError as exc:
                    messagebox.showwarning("Массовая правка", str(exc), parent=win)
                    return
                max_count = int(card_meta.get("maxCount", 0) or 0)
                if isinstance(new_value, list) and max_count > 0 and len(new_value) > max_count:
                    messagebox.showwarning(
                        "Массовая правка",
                        f'Для характеристики «{card_meta.get("name", "")}" WB допускает максимум {max_count} значений. Разделяй несколько значений точкой с запятой.',
                        parent=win,
                    )
                    return
                if any(x["id"] == selected_id for x in new_chars):
                    for item in new_chars:
                        if item["id"] == selected_id:
                            item["value"] = new_value
                else:
                    new_chars.append({"id": selected_id, "value": new_value})
                changes["characteristics"] = new_chars
            elif doc_type:
                docs = _wb_api_clean_documents(card.get("documents"))
                docs_items = docs["items"]
                existing = next((x for x in docs_items if int(x.get("type", 0)) == doc_type), None)
                doc = dict(existing) if existing else {"type": doc_type}
                doc["number"] = doc_number_var.get().strip()
                if doc_start:
                    doc["startDate"] = doc_start + "T00:00:00Z"
                if doc_end:
                    doc["endDate"] = doc_end + "T23:59:59Z"
                else:
                    doc.pop("endDate", None)
                trade_name = doc_trade_var.get().strip()
                if trade_name:
                    doc["tradeName"] = trade_name
                doc["isEndless"] = not bool(doc_end)
                if existing:
                    docs_items[docs_items.index(existing)] = doc
                else:
                    docs_items.append(doc)
                docs["items"] = docs_items
                docs["excludeDocuments"] = False
                changes["documents"] = docs

            delta = {k: v for k, v in changes.items() if card.get(k) != v}
            if delta:
                pending = card.get("_wb_loader_pending_fields", {})
                if not isinstance(pending, dict):
                    pending = {}
                pending.update(delta)
                card["_wb_loader_pending_fields"] = pending
                changed.append(card)
            else:
                skipped += 1

        if not changed:
            messagebox.showinfo("Массовая правка", "Изменений не подготовлено. Проверь значение и доступность поля у карточек.", parent=win)
            return
        if not messagebox.askyesno(
            "Подтверждение массовой правки",
            f"Подготовить изменения для {len(changed)} карточек?\nПропущено карточек: {skipped}.\n\n"
            "В WB пока ничего не отправляется. Для документов будут сохранены остальные документы карточек.",
            parent=win
        ):
            return
        _wb_api_refresh_active_tree()
        _wb_api_update_continue_button()
        wb_api_status_var.set(f"Подготовлены массовые изменения: {len(changed)} карточек")
        log(f"WB API: подготовлены массовые изменения {mode}, группа {prefix_var.get()}, карточек: {len(changed)}")
        win.destroy()

    buttons = tk.Frame(win, bg=PANEL)
    buttons.pack(fill="x", padx=18, pady=(0, 14))
    tk.Button(buttons, text="Подготовить изменения", command=prepare,
              bg=PURPLE, fg=WHITE, relief="flat", padx=14, pady=8).pack(side="left")
    tk.Button(buttons, text="Отмена", command=win.destroy,
              bg=PANEL_3, fg=WHITE, relief="flat", padx=14, pady=8).pack(side="left", padx=8)


def wb_api_reset_titles():
    for card in _wb_api_active_cards().values():
        card.pop("_wb_loader_new_title", None)
        card.pop("_wb_loader_pending_fields", None)
    _wb_api_refresh_active_tree()
    _wb_api_update_continue_button()


def _wb_api_pending_title_changes():
    """Return cards with unsent title/field edits still held in the local catalogue."""
    return [
        card for card in _wb_api_active_cards().values()
        if card.get("_wb_loader_pending_fields")
        or str(card.get("_wb_loader_new_title", card.get("title", ""))).strip()
           != str(card.get("title", "")).strip()
    ]


def _wb_api_update_continue_button():
    """Enable Continue only when there are unsent edits in the active local catalogue."""
    button = globals().get("wb_api_continue_button")
    if button is None:
        return
    try:
        button.configure(
            state="normal" if _wb_api_pending_title_changes() else "disabled"
        )
    except Exception:
        pass


def wb_api_continue_titles():
    """Resume by sending only edits that remain pending in the active catalogue."""
    pending = _wb_api_pending_title_changes()
    if not pending:
        _wb_api_update_continue_button()
        messagebox.showinfo(
            "WB API",
            "Нет неподтверждённых изменений для продолжения.",
            parent=wb_api_frame,
        )
        return
    log(f"WB API: ручное продолжение отправки — осталось карточек: {len(pending)}")
    wb_api_apply_titles()


def wb_api_apply_titles():
    global _wb_api_running
    active_cards = _wb_api_active_cards()
    send_from_blocked_view = bool(globals().get("_wb_api_blocked_view_active", False))
    if _wb_api_running:
        return
    changed = [c for c in active_cards.values()
               if c.get("_wb_loader_pending_fields") or
               str(c.get("_wb_loader_new_title", c.get("title", ""))).strip() != str(c.get("title", "")).strip()]
    if not changed:
        messagebox.showinfo("WB API", "Нет изменённых названий для отправки.", parent=wb_api_frame)
        return
    # Большие наборы автоматически разбиваются на пакеты по лимиту WB (3000 карточек).
    preview = "\n".join(f"{c.get('vendorCode','')} — {c.get('title','')} → {c.get('_wb_loader_new_title','')}" for c in changed[:8])
    if len(changed) > 8:
        preview += f"\n… и ещё {len(changed)-8} карточек"
    if not messagebox.askyesno(
        "Подтверждение изменения карточек",
        f"Будут отправлены изменения для {len(changed)} карточек.\n\n{preview}\n\n"
        "Будут переданы поддерживаемые поля карточек с сохранением остальных исходных значений. Продолжить?",
        parent=wb_api_frame,
    ):
        return
    selected_account_for_send = wb_api_account_var.get()
    try:
        token = _wb_api_get_token()
    except Exception as exc:
        messagebox.showerror("WB API", str(exc), parent=wb_api_frame)
        return
    # Не отправляем служебные поля WB Loader и не меняем фото/видео/теги.
    allowed = ("nmID", "vendorCode", "gtin", "kizMarked", "brand", "title", "description", "dimensions", "characteristics", "sizes", "documents")
    payload = []
    for card in changed:
        item = {key: card[key] for key in allowed if key in card}
        pending_fields = card.get("_wb_loader_pending_fields", {})
        if isinstance(pending_fields, dict):
            item.update(pending_fields)
        if "_wb_loader_new_title" in card:
            item["title"] = str(card["_wb_loader_new_title"]).strip()
        # GET cards/list returns display-only fields (e.g. characteristic names,
        # document verdicts and timestamps). Send only writable Content API fields.
        if isinstance(item.get("characteristics"), list):
            item["characteristics"] = [
                {"id": int(ch["id"]), "value": ch.get("value")}
                for ch in item["characteristics"]
                if isinstance(ch, dict) and ch.get("id") is not None and "value" in ch
            ]
        if "documents" in item:
            item["documents"] = _wb_api_clean_documents(item.get("documents"))
        if "nmID" not in item or "vendorCode" not in item:
            messagebox.showerror("WB API", "У одной из карточек отсутствует nmID или vendorCode. Ничего не отправлено.", parent=wb_api_frame)
            return
        payload.append(item)
    batch_size = 3000
    batches = [payload[i:i + batch_size] for i in range(0, len(payload), batch_size)]
    _wb_api_running = True
    wb_api_apply_button.config(state="disabled")
    wb_api_status_var.set(
        f"Отправляю {len(payload)} карточек пакетами по {batch_size} · всего пакетов: {len(batches)}…"
    )
    log(
        f"WB API: массовая отправка {len(payload)} карточек разделена на "
        f"{len(batches)} запрос(а/ов), максимум {batch_size} карточек в запросе"
    )

    def worker():
        successful_count = 0
        error = None
        failed_batch_number = None
        request_counter = 0
        accepted_nm_ids = set()
        missing_cards = []

        def send_batch_adaptive(batch, label):
            """Send a batch; retry HTTP 429 safely and isolate stale nmIDs."""
            nonlocal successful_count, request_counter
            rate_retry_count = 0

            while True:
                request_counter += 1
                current_request = request_counter
                root.after(
                    0,
                    lambda n=current_request, count=len(batch), name=label:
                    wb_api_status_var.set(
                        f"WB: запрос {n} · {count} карточек · часть {name}…"
                    )
                )
                log(
                    f"WB API: запрос {current_request}, часть {label} — "
                    f"отправка {len(batch)} карточек"
                )
                try:
                    answer = _wb_api_request(
                        "POST", "/content/v2/cards/update", token, batch, timeout=120
                    )
                    if isinstance(answer, dict) and answer.get("error"):
                        raise RuntimeError(
                            str(answer.get("errorText") or answer.get("additionalErrors") or answer)
                        )
                    break
                except Exception as exc:
                    error_text = str(exc)
                    is_rate_limited = (
                        "HTTP 429" in error_text
                        or "Too Many Requests" in error_text
                        or '"status": 429' in error_text
                        or '"status":429' in error_text
                    )
                    if is_rate_limited:
                        rate_retry_count += 1
                        if rate_retry_count > 30:
                            raise RuntimeError(
                                f"WB продолжает возвращать HTTP 429 для части {label} "
                                f"после 30 повторов. Этот пакет не подтверждён; ранее принятые "
                                f"карточки сохранены. Последняя ошибка: {error_text}"
                            ) from exc

                        # Prefer the explicit retry header. Reset is a fallback only:
                        # it may describe the whole limiter window and be longer.
                        retry_match = re.search(
                            r"(?i)X-Ratelimit-Retry\s*[=:]\s*['\\\"]?([0-9]+(?:\.[0-9]+)?)",
                            error_text,
                        )
                        if not retry_match:
                            retry_match = re.search(
                                r"(?i)Retry-After\s*[=:]\s*['\\\"]?([0-9]+(?:\.[0-9]+)?)",
                                error_text,
                            )
                        if not retry_match:
                            retry_match = re.search(
                                r"(?i)X-Ratelimit-Reset\s*[=:]\s*['\\\"]?([0-9]+(?:\.[0-9]+)?)",
                                error_text,
                            )
                        try:
                            wait_seconds = max(1, int(float(retry_match.group(1))) + 1) if retry_match else min(120, 5 * rate_retry_count)
                        except (TypeError, ValueError):
                            wait_seconds = min(120, 5 * rate_retry_count)

                        log(
                            f"WB API: HTTP 429 для части {label}. "
                            f"Жду {wait_seconds} сек. и повторяю только этот неподтверждённый пакет "
                            f"(попытка {rate_retry_count}/30)."
                        )
                        root.after(
                            0,
                            lambda wait=wait_seconds, name=label:
                            wb_api_status_var.set(
                                f"WB: лимит запросов · ожидание {wait} сек. · часть {name}"
                            )
                        )
                        time.sleep(wait_seconds)
                        continue

                    is_payload_too_large = (
                        "HTTP 413" in error_text
                        or "413 Request Entity Too Large" in error_text
                        or "Request Entity Too Large" in error_text
                    )
                    is_missing_nm = (
                        "can not be found" in error_text.casefold()
                        and "nm" in error_text.casefold()
                        and ("HTTP 400" in error_text or "400" in error_text)
                    )
                    if (is_payload_too_large or is_missing_nm) and len(batch) > 1:
                        middle = len(batch) // 2
                        left = batch[:middle]
                        right = batch[middle:]
                        reason = "HTTP 413" if is_payload_too_large else "HTTP 400: карточка не найдена"
                        log(
                            f"WB API: {reason} для пакета из {len(batch)} карточек. "
                            f"Проверяю отдельно: {len(left)} + {len(right)}."
                        )
                        send_batch_adaptive(left, f"{label}.1")
                        send_batch_adaptive(right, f"{label}.2")
                        return
                    if is_missing_nm and len(batch) == 1:
                        bad = batch[0]
                        missing_cards.append({
                            "nmID": str(bad.get("nmID", "")),
                            "vendorCode": str(bad.get("vendorCode", "")),
                            "error": error_text,
                        })
                        log(
                            f"WB API: пропускаю карточку, которую WB не нашёл: "
                            f"nmID={bad.get('nmID')} vendorCode={bad.get('vendorCode')}. "
                            "Остальные карточки продолжаю отправлять."
                        )
                        return
                    raise

            successful_count += len(batch)
            accepted_nm_ids.update(str(item.get("nmID", "")) for item in batch)
            log(
                f"WB API: часть {label} принята "
                f"({successful_count}/{len(payload)} карточек)"
            )

        try:
            for batch_number, batch in enumerate(batches, start=1):
                failed_batch_number = batch_number
                send_batch_adaptive(batch, str(batch_number))
        except Exception as exc:
            error = str(exc)

        def finish():
            global _wb_api_running
            _wb_api_running = False
            wb_api_apply_button.config(state="normal")

            # Отмечаем локально только карточки из пакетов, которые WB принял.
            accepted_cards = [
                card for card in changed
                if str(card.get("nmID", "")) in accepted_nm_ids
            ]
            for card in accepted_cards:
                pending_fields = card.pop("_wb_loader_pending_fields", {})
                if isinstance(pending_fields, dict):
                    card.update(pending_fields)
                if "_wb_loader_new_title" in card:
                    card["title"] = str(card.pop("_wb_loader_new_title")).strip()

            _wb_api_refresh_active_tree()

            # Persist the exact local card state: accepted edits are committed above,
            # while unconfirmed edits remain pending and can be resumed after restart.
            try:
                if wb_api_account_var.get() == selected_account_for_send:
                    if send_from_blocked_view:
                        # Keep the complete local catalogue; the blocked edit map is
                        # only a subset and must never overwrite the full cache.
                        full_cache = globals().get("_wb_api_blocked_card_map", {})
                        full_cache.update(active_cards)
                        cache_cards = list(full_cache.values())
                    else:
                        cache_cards = list(_wb_api_cards.values())
                    _wb_api_write_catalog_cache(cache_cards, selected_account_for_send)
            except Exception as cache_exc:
                log(f"WB API: не удалось сохранить состояние продолжения: {cache_exc}")
            _wb_api_update_continue_button()

            if error:
                remaining = len(payload) - successful_count
                wb_api_status_var.set(
                    f"Частичная отправка: WB принял {successful_count} из {len(payload)} карточек"
                )
                missing_preview = "\\n".join(
                    f"• {x['vendorCode']} (nmID {x['nmID']})" for x in missing_cards[:15]
                )
                if len(missing_cards) > 15:
                    missing_preview += f"\\n… и ещё {len(missing_cards) - 15}"
                if error:
                    log(
                        f"WB API: остановка на пакете {failed_batch_number}; "
                        f"принято {successful_count}, осталось {remaining}. Ошибка: {error}"
                    )
                    details = (
                        f"Отправка остановлена на пакете №{failed_batch_number}.\\n"
                        f"Ошибка: {error}\\n\\n"
                    )
                else:
                    log(
                        f"WB API: завершено с пропуском отсутствующих карточек; "
                        f"принято {successful_count}, не найдены WB: {len(missing_cards)}"
                    )
                    details = "Пакеты обработаны; карточки, которые WB не нашёл, пропущены.\\n\\n"
                messagebox.showwarning(
                    "WB API — отправка завершена частично",
                    f"WB принял изменения для {successful_count} из {len(payload)} карточек.\\n"
                    f"Не принято/не найдено: {remaining}.\\n"
                    f"Карточек с ответом «nm can not be found»: {len(missing_cards)}.\\n"
                    f"{missing_preview}\\n\\n"
                    f"{details}"
                    "Принятые карточки отмечены в программе. Изменения остальных карточек "
                    "сохранены как неподтверждённые — их можно отправить повторно после проверки.",
                    parent=wb_api_frame,
                )
                return

            wb_api_status_var.set(
                f"WB принял все запросы · {successful_count} карточек · запросов: {request_counter}"
            )
            log(
                f"WB API: WB принял все запросы ({request_counter}), "
                f"всего {successful_count} карточек; проверьте результат после синхронизации"
            )
            messagebox.showinfo(
                "WB API — запросы приняты",
                f"WB принял все изменения: {successful_count} карточек.\n"
                f"Количество запросов с учётом автоматического деления: {request_counter}.\n\n"
                "Каждый запрос содержал не более 3000 карточек. "
                "Обработка карточек на стороне WB может занять время; проверьте результат "
                "в личном кабинете после синхронизации.",
                parent=wb_api_frame,
            )

        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()


# UI отдельного раздела WB API
tk.Label(settings_frame, text="Wildberries: отдельные кабинеты и токены. Активный ИП определяется при запуске по сохранённому выбору; переключение меняет токен и отдельный каталог карточек. Токены хранятся в защищённом хранилище Windows.", bg=PANEL, fg=GRAY, wraplength=1000, justify="left", anchor="w").pack(fill="x", pady=(0, 10))
tk.Label(wb_api_frame, text="Подключение к Wildberries по официальному Content API", bg=PANEL, fg=WHITE, font=("Segoe UI", 15, "bold"), anchor="w").pack(fill="x", pady=(0, 6))
tk.Label(wb_api_frame, text="Для каталога и фото нужен токен с категорией «Контент»; для отчёта заблокированных карточек дополнительно нужна категория «Аналитика». Можно использовать один токен с обеими категориями. Токен хранится в Windows Credential Manager. Сначала загружаем данные в режиме чтения; отправка изменений выполняется только после отдельного подтверждения.", bg=PANEL, fg=GRAY, wraplength=1000, justify="left", anchor="w").pack(fill="x", pady=(0, 12))
wb_api_token_card = tk.Frame(settings_frame, bg=PANEL_2, padx=12, pady=10, highlightbackground=BORDER, highlightthickness=1)
wb_api_token_card.pack(fill="x", pady=(0, 12))
token_header = tk.Frame(wb_api_token_card, bg=PANEL_2)
token_header.pack(fill="x")
tk.Label(token_header, text="ТОКЕНЫ WILDBERRIES · ДВА ИП", bg=PANEL_2, fg=WHITE, font=("Segoe UI", 9, "bold")).pack(side="left")
wb_api_token_indicator = tk.Label(token_header, text="● ПРОВЕРКА ТОКЕНА…", bg=PANEL_2, fg=GRAY, font=("Segoe UI", 9, "bold"))
wb_api_token_indicator.pack(side="right")
account_row = tk.Frame(wb_api_token_card, bg=PANEL_2)
account_row.pack(fill="x", pady=(8, 2))
tk.Label(account_row, text="Активный кабинет:", bg=PANEL_2, fg=GRAY).pack(side="left", padx=(0, 8))
wb_api_account_combo = ttk.Combobox(account_row, textvariable=wb_api_account_var, values=WB_ACCOUNT_VALUES, state="readonly", width=24)
wb_api_account_combo.pack(side="left")
wb_api_account_combo.bind("<<ComboboxSelected>>", wb_api_on_account_changed)
tk.Label(account_row, text="Выбирай ИП перед загрузкой/изменением карточек и фото.", bg=PANEL_2, fg=GRAY).pack(side="left", padx=(10, 0))
tk.Label(wb_api_token_card, text="1 ИП — МАЛЬГИН · ТОКЕН WB", bg=PANEL_2, fg=WHITE, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(8, 0))
token_row = tk.Frame(wb_api_token_card, bg=PANEL_2)
token_row.pack(fill="x", pady=(8, 4))
wb_api_token_entry = tk.Entry(
    token_row, textvariable=wb_api_token_var, show="•", bg=PANEL_3,
    fg=WHITE, insertbackground=WHITE, relief="flat"
)
wb_api_token_entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 8))

token_actions_row = tk.Frame(wb_api_token_card, bg=PANEL_2)
token_actions_row.pack(fill="x", pady=(0, 4))


def wb_api_paste_token(event=None):
    """Paste the token explicitly from the OS clipboard into the protected token field."""
    try:
        value = root.clipboard_get()
    except Exception as exc:
        messagebox.showwarning(
            "Буфер обмена",
            f"Не удалось прочитать буфер обмена Windows.\n{exc}",
            parent=settings_frame,
        )
        return "break"
    value = str(value).strip()
    if not value:
        messagebox.showwarning("Буфер обмена", "В буфере обмена пусто.", parent=settings_frame)
        return "break"
    wb_api_token_var.set(value)
    wb_api_token_entry.focus_set()
    wb_api_token_entry.icursor("end")
    wb_api_status_var.set("Токен вставлен в поле — нажмите «Сохранить токен»")
    return "break"


def wb_api_token_context_menu(event):
    menu = tk.Menu(wb_api_token_entry, tearoff=0)
    menu.add_command(label="Вставить из буфера обмена", command=wb_api_paste_token)
    menu.add_command(label="Выделить всё", command=lambda: (wb_api_token_entry.focus_set(), wb_api_token_entry.selection_range(0, "end")))
    menu.add_command(label="Очистить поле", command=lambda: wb_api_token_var.set(""))
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        menu.grab_release()
    return "break"


# Explicit bindings are attached directly to this Entry as well as the app-wide
# shortcuts, so paste works even if a platform/theme intercepts Ctrl+V globally.
for _paste_sequence in ("<Control-v>", "<Control-V>", "<Shift-Insert>"):
    wb_api_token_entry.bind(_paste_sequence, wb_api_paste_token, add="+")
wb_api_token_entry.bind("<Button-3>", wb_api_token_context_menu, add="+")
wb_api_token_entry.bind("<Button-2>", wb_api_token_context_menu, add="+")
tk.Button(token_actions_row, text="Вставить", command=wb_api_paste_token, bg=BLUE, fg=WHITE, relief="flat", padx=12, pady=6).pack(side="left", padx=(0, 6))
tk.Button(token_actions_row, text="Сохранить токен · Мальгин", command=wb_api_save_token, bg=PURPLE, fg=WHITE, relief="flat", padx=12, pady=6).pack(side="left", padx=(0, 6))
tk.Button(token_actions_row, text="Удалить токен · Мальгин", command=wb_api_delete_token, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left")
tk.Label(wb_api_token_card, text="2 ИП — МИТРОФАНОВА · ТОКЕН WB", bg=PANEL_2, fg=WHITE, font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(12, 0))
token2_row = tk.Frame(wb_api_token_card, bg=PANEL_2)
token2_row.pack(fill="x", pady=(8, 4))
wb_api_token2_entry = tk.Entry(token2_row, textvariable=wb_api_token2_var, show="•", bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat")
wb_api_token2_entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 8))
token2_actions_row = tk.Frame(wb_api_token_card, bg=PANEL_2)
token2_actions_row.pack(fill="x", pady=(0, 4))


def wb_api_paste_token2():
    try:
        value = root.clipboard_get().strip()
        if not value:
            messagebox.showwarning("Буфер обмена", "В буфере обмена пусто.", parent=settings_frame)
            return
        wb_api_token2_var.set(value)
        wb_api_token2_entry.focus_set()
        wb_api_token2_entry.icursor("end")
        wb_api_status_var.set("Токен ИП 2 вставлен — нажмите «Сохранить токен ИП 2»")
    except Exception as exc:
        messagebox.showwarning("Буфер обмена", f"Не удалось прочитать буфер обмена Windows.\n{exc}", parent=settings_frame)


tk.Button(token2_actions_row, text="Вставить", command=wb_api_paste_token2, bg=BLUE, fg=WHITE, relief="flat", padx=12, pady=6).pack(side="left", padx=(0, 6))
tk.Button(token2_actions_row, text="Сохранить токен · Митрофанова", command=wb_api_save_token2, bg=PURPLE, fg=WHITE, relief="flat", padx=12, pady=6).pack(side="left", padx=(0, 6))
tk.Button(token2_actions_row, text="Удалить", command=wb_api_delete_token2, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left")
tk.Label(wb_api_token_card, textvariable=wb_api_status_var, bg=PANEL_2, fg=GRAY, anchor="w").pack(fill="x", pady=(4, 0))
# Compact, wrapped toolbar: controls stay inside the 1400px window.
wb_api_load_prefix_var = tk.StringVar(value="Все артикулы")
wb_api_toolbar = tk.Frame(wb_api_frame, bg=PANEL)
wb_api_toolbar.pack(fill="x", pady=(0, 6))

# ===== ЗАБЛОКИРОВАННЫЕ КАРТОЧКИ WB (официальный Analytics API) =====
_wb_api_blocked_running = False
_wb_api_blocked_rows = []
_wb_api_blocked_card_map = {}
_wb_api_blocked_view_active = False
_wb_api_blocked_edit_cards = {}
_wb_api_blocked_account = None


def _wb_api_active_cards():
    """Return the cards belonging to the currently visible WB table."""
    if globals().get("_wb_api_blocked_view_active", False):
        return globals().get("_wb_api_blocked_edit_cards", {})
    return _wb_api_cards


def _wb_api_selected_nm_ids():
    """Return selected nmIDs from the visible catalogue or blocked-card table."""
    if globals().get("_wb_api_blocked_view_active", False):
        selected_ids = []
        tree = globals().get("wb_api_blocked_tree")
        rows = globals().get("_wb_api_blocked_rows", [])
        editable = globals().get("_wb_api_blocked_edit_cards", {})
        if tree is None:
            return selected_ids
        for item_id in tree.selection():
            try:
                index = int(str(item_id).replace("blocked_", "", 1))
                row = rows[index]
                nm_id = str(row.get("nmId", row.get("nmID", "")))
            except (ValueError, IndexError, AttributeError):
                continue
            if nm_id in editable:
                selected_ids.append(nm_id)
        return selected_ids
    return list(wb_api_tree.selection())


def _wb_api_refresh_active_tree():
    """Refresh whichever WB table is currently visible."""
    if globals().get("_wb_api_blocked_view_active", False):
        _wb_api_blocked_refresh_tree()
    else:
        _wb_api_refresh_tree()


def _wb_api_fetch_blocked_cards(token):
    """Read the seller's blocked-card report from the official WB Analytics API."""
    import urllib.request
    import urllib.error
    from urllib.parse import urlencode

    base = "https://seller-analytics-api.wildberries.ru"
    query = urlencode({"sort": "nmId", "order": "asc"})
    url = f"{base}/api/v1/analytics/banned-products/blocked?{query}"
    request = urllib.request.Request(
        url,
        headers={"Authorization": token, "Accept": "application/json"},
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            raw = response.read().decode("utf-8-sig", errors="replace")
            payload = json.loads(raw) if raw.strip() else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:1800]
        if exc.code == 401:
            raise RuntimeError(
                "WB отклонил токен. Проверьте его действительность."
            ) from exc
        if exc.code == 403:
            raise RuntimeError(
                "У токена нет доступа к отчёту заблокированных карточек. "
                "Создайте токен WB с категорией «Аналитика» и правами чтения. "
                "Можно использовать один токен с категориями «Контент» и «Аналитика»."
                f"\nОтвет WB: {detail}"
            ) from exc
        if exc.code == 429:
            raise RuntimeError(
                "WB ограничил частоту запросов. Для этого отчёта действует лимит "
                "1 запрос в 10 секунд на кабинет. Подождите и повторите."
            ) from exc
        raise RuntimeError(f"WB Analytics API: HTTP {exc.code}: {detail}") from exc
    except Exception as exc:
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError(f"Не удалось получить отчёт WB: {exc}") from exc

    if not isinstance(payload, dict):
        raise RuntimeError("WB вернул неожиданный формат отчёта заблокированных карточек.")
    report = payload.get("report", [])
    if not isinstance(report, list):
        raise RuntimeError("В ответе WB отсутствует корректный список report.")
    return [row for row in report if isinstance(row, dict)]


def _wb_api_blocked_show_catalog():
    global _wb_api_blocked_view_active, _wb_api_cards
    _wb_api_blocked_view_active = False
    try:
        wb_api_blocked_table_frame.pack_forget()
    except Exception:
        pass
    # Carry blocked-card edits back into the regular catalogue view.
    blocked_edits = globals().get("_wb_api_blocked_edit_cards", {})
    for nm_id, card in blocked_edits.items():
        _wb_api_cards[nm_id] = card
    full_cache = globals().get("_wb_api_blocked_card_map", {})
    pending_blocked_edits = [
        card for card in blocked_edits.values()
        if card.get("_wb_loader_pending_fields")
        or str(card.get("_wb_loader_new_title", card.get("title", ""))).strip()
           != str(card.get("title", "")).strip()
    ]
    if full_cache and pending_blocked_edits:
        full_cache.update(blocked_edits)
        try:
            cache_account = globals().get("_wb_api_blocked_account") or wb_api_account_var.get()
            _wb_api_write_catalog_cache(list(full_cache.values()), cache_account)
        except Exception as exc:
            log(f"WB API: не удалось сохранить подготовленные правки заблокированных карточек: {exc}")
    wb_api_table_frame.pack(fill="both", expand=True)
    wb_api_blocked_button.config(text="⛔ БЛОКИРОВКИ WB")
    _wb_api_refresh_tree()
    _wb_api_update_continue_button()
    wb_api_count_var.set(
        f"Показано: {len(wb_api_tree.get_children())} · обычный каталог"
    )


def wb_api_toggle_blocked_view():
    """Open the blocked report or return to the regular catalogue."""
    if globals().get("_wb_api_blocked_view_active", False):
        _wb_api_blocked_show_catalog()
    else:
        wb_api_load_blocked_cards()


def _wb_api_blocked_show_table():
    global _wb_api_blocked_view_active
    _wb_api_blocked_view_active = True
    wb_api_table_frame.pack_forget()
    wb_api_blocked_table_frame.pack(fill="both", expand=True)
    wb_api_blocked_button.config(text="← К КАРТОЧКАМ")
    _wb_api_blocked_refresh_tree()
    _wb_api_update_continue_button()


def _wb_api_blocked_refresh_tree():
    query = wb_api_filter_var.get().strip().casefold()
    for item in wb_api_blocked_tree.get_children():
        wb_api_blocked_tree.delete(item)

    visible = 0
    for index, row in enumerate(_wb_api_blocked_rows):
        nm_id = str(row.get("nmId", row.get("nmID", "")))
        vendor = str(row.get("vendorCode", "") or "")
        title = str(row.get("title", "") or "")
        brand = str(row.get("brand", "") or "")
        reason = str(row.get("reason", "") or "")
        card = _wb_api_blocked_edit_cards.get(nm_id) or _wb_api_blocked_card_map.get(nm_id, {})
        title = str(card.get("_wb_loader_new_title", title))
        haystack = f"{nm_id} {vendor} {title} {brand} {reason}".casefold()
        if query and query not in haystack:
            continue
        photos = card.get("photos") or []
        has_photo = any(_wb_api_photo_url(photo) for photo in photos if isinstance(photo, (dict, str)))
        photo_label = "Открыть" if has_photo else "Нет в кэше"
        wb_api_blocked_tree.insert(
            "", "end", iid=f"blocked_{index}",
            values=(nm_id, vendor, title, brand, reason, photo_label),
        )
        visible += 1

    editable_count = sum(
        1 for row in _wb_api_blocked_rows
        if str(row.get("nmId", row.get("nmID", ""))) in _wb_api_blocked_edit_cards
    )
    wb_api_count_var.set(
        f"Блокировки: {len(_wb_api_blocked_rows)} · можно править: {editable_count} · показано: {visible}"
    )


def _wb_api_blocked_open_photo(_event=None):
    selected = wb_api_blocked_tree.selection()
    if not selected:
        return
    try:
        index = int(selected[0].replace("blocked_", "", 1))
        row = _wb_api_blocked_rows[index]
        nm_id = str(row.get("nmId", row.get("nmID", "")))
        card = _wb_api_blocked_card_map.get(nm_id, {})
        photos = card.get("photos") or []
        photo_url = next(
            (_wb_api_photo_url(photo) for photo in photos
             if isinstance(photo, (dict, str)) and _wb_api_photo_url(photo)),
            None,
        )
        if not photo_url:
            messagebox.showinfo(
                "Фото товара",
                "Фотография не найдена в локальном каталоге WB. "
                "Сначала обновите каталог карточек для этого кабинета.",
                parent=wb_api_frame,
            )
            return

        import urllib.request
        with urllib.request.urlopen(photo_url, timeout=25) as response:
            image_bytes = response.read()
        vendor = str(row.get("vendorCode", "") or nm_id)
        _show_full_preview_window(f"Фото WB · {vendor} · nmID {nm_id}", image_bytes)
    except Exception as exc:
        messagebox.showerror("Фото товара", f"Не удалось открыть фото:\n{exc}", parent=wb_api_frame)


def wb_api_load_blocked_cards():
    global _wb_api_blocked_running, _wb_api_blocked_rows, _wb_api_blocked_card_map, _wb_api_blocked_edit_cards
    if _wb_api_blocked_running:
        return
    selected_account = wb_api_account_var.get()
    try:
        token = _wb_api_get_token(selected_account)
    except Exception as exc:
        messagebox.showwarning("Заблокированные товары WB", str(exc), parent=wb_api_frame)
        return

    _wb_api_blocked_running = True
    wb_api_blocked_button.config(state="disabled")
    wb_api_status_var.set("Загружаю заблокированные карточки из WB…")
    _wb_api_progress_var.set("Запрос отчёта заблокированных карточек · Analytics API")
    wb_api_progressbar.start(12)
    log(f"WB API: запрошен отчёт заблокированных карточек · {selected_account}")

    def worker():
        error = None
        result = []
        card_map = {}
        try:
            result = _wb_api_fetch_blocked_cards(token)
            # Join the report with the active seller's local Content API catalogue
            # to make original card photos available for preview.
            cached = _wb_api_read_catalog_cache(selected_account)
            if cached:
                cached_cards = cached[0]
                card_map = {
                    str(card.get("nmID")): card
                    for card in cached_cards
                    if isinstance(card, dict) and card.get("nmID") is not None
                }
            else:
                # If the user already loaded a catalogue in this session, it is
                # still a valid local source for the cards currently in memory.
                card_map = dict(_wb_api_cards)
        except Exception as exc:
            error = str(exc)

        def finish():
            global _wb_api_blocked_running, _wb_api_blocked_rows, _wb_api_blocked_card_map
            global _wb_api_blocked_edit_cards, _wb_api_blocked_account
            _wb_api_blocked_running = False
            wb_api_progressbar.stop()
            wb_api_blocked_button.config(state="normal")
            if wb_api_account_var.get() != selected_account:
                wb_api_status_var.set(
                    "Результат не показан: во время загрузки был выбран другой кабинет WB."
                )
                return
            if error:
                wb_api_status_var.set("Не удалось загрузить заблокированные карточки")
                _wb_api_progress_var.set("Ошибка загрузки отчёта")
                log(f"WB API: ошибка отчёта заблокированных карточек · {error}")
                messagebox.showerror(
                    "Заблокированные товары WB",
                    error,
                    parent=wb_api_frame,
                )
                return

            _wb_api_blocked_rows = result
            _wb_api_blocked_card_map = card_map
            _wb_api_blocked_account = selected_account
            previous_edits = _wb_api_blocked_edit_cards
            blocked_edit_cards = {}
            for report_row in result:
                blocked_nm_id = str(report_row.get("nmId", report_row.get("nmID", "")))
                local_card = card_map.get(blocked_nm_id)
                if not isinstance(local_card, dict):
                    continue
                # Preserve unsent edits if the blocked report is refreshed.
                previous_card = previous_edits.get(blocked_nm_id, {})
                for pending_key in ("_wb_loader_new_title", "_wb_loader_pending_fields"):
                    if pending_key in previous_card:
                        local_card[pending_key] = previous_card[pending_key]
                blocked_edit_cards[blocked_nm_id] = local_card
            _wb_api_blocked_edit_cards = blocked_edit_cards
            _wb_api_blocked_show_table()
            _wb_api_blocked_refresh_tree()
            wb_api_status_var.set(
                f"{selected_account} · отчёт заблокированных карточек загружен"
            )
            _wb_api_progress_var.set(
                f"Получено из WB: {len(result)} заблокированных карточек · "
                f"фото/редактирование: локальный каталог · доступно для правки: {len(_wb_api_blocked_edit_cards)}"
            )
            log(
                f"WB API: отчёт заблокированных карточек загружен · "
                f"{selected_account} · строк={len(result)} · "
                f"карточек с локальными данными={len(card_map)}"
            )
            if not result:
                messagebox.showinfo(
                    "Заблокированные товары WB",
                    "WB не вернул заблокированных карточек для выбранного кабинета.",
                    parent=wb_api_frame,
                )

        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()


wb_api_toolbar_row1 = tk.Frame(wb_api_toolbar, bg=PANEL)
wb_api_toolbar_row1.pack(fill="x", pady=(0, 4))
tk.Label(wb_api_toolbar_row1, text="Загрузить:", bg=PANEL, fg=GRAY).pack(side="left", padx=(0, 4))
wb_api_load_prefix_combo = ttk.Combobox(
    wb_api_toolbar_row1,
    textvariable=wb_api_load_prefix_var,
    state="readonly",
    width=12,
    values=("Все артикулы", "FU-", "WP-", "SB-", "SHO-", "NA-", "KLEY-"),
)
wb_api_load_prefix_combo.pack(side="left", padx=(0, 8))

# Action buttons live in their own responsive grid, so they wrap instead of
# running past the right edge on narrower screens.
wb_api_toolbar_actions = tk.Frame(wb_api_toolbar, bg=PANEL)
wb_api_toolbar_actions.pack(fill="x", pady=(0, 4))
wb_api_load_button = tk.Button(wb_api_toolbar_actions, text="ОТКРЫТЬ КАТАЛОГ", command=wb_api_load_cards, bg=BLUE, fg=WHITE, relief="flat", padx=10, pady=6)
wb_api_blocked_button = tk.Button(wb_api_toolbar_actions, text="⛔ БЛОКИРОВКИ WB", command=wb_api_toggle_blocked_view, bg="#9B2635", fg=WHITE, relief="flat", padx=10, pady=6)
wb_api_refresh_button = tk.Button(wb_api_toolbar_actions, text="↻ ОБНОВИТЬ КАТАЛОГ", command=lambda: wb_api_load_cards(force_refresh=True), bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=6)
wb_api_apply_button = tk.Button(wb_api_toolbar_actions, text="✓ ОТПРАВИТЬ В WB", command=wb_api_apply_titles, bg=GREEN, fg="#08120D", relief="flat", padx=10, pady=6)
wb_api_continue_button = tk.Button(
    wb_api_toolbar_actions,
    text="↻ ПРОДОЛЖИТЬ",
    command=wb_api_continue_titles,
    bg=BLUE,
    fg=WHITE,
    relief="flat",
    padx=10,
    pady=6,
    state="disabled",
)
_wb_layout_wb_toolbar_grid(wb_api_toolbar_actions, columns=3)
_wb_api_update_continue_button()

# ===== МАССОВОЕ ДОБАВЛЕНИЕ GTIN К КАЖДОМУ РАЗМЕРУ =====
# GTIN берём только с листа активного ИП:
# ИП 1 (Мальгин) -> лист «Мальгин»; ИП 2 (Митрофанова) -> лист «Митрофанова».
# Цвет карточки определяется суффиксом артикула продавца /WH или /BL.
_GTIN_SIZE_ALIASES = {
    "4XS": "40", "3XS": "42", "2XS": "44", "XS": "46",
    "S": "48", "M": "50", "L": "52", "XL": "54", "2XL": "56",
}


def _wb_gtin_norm_size(value):
    text = str(value or "").strip().upper().replace(" ", "").replace(",", ".")
    if not text:
        return ""
    text = text.replace("Х", "X")
    return _GTIN_SIZE_ALIASES.get(text, text)


def _wb_gtin_norm_size_label(value):
    """Normalize the seller's letter-size label without converting it to a numeric WB size."""
    text = str(value or "").strip().upper().replace(" ", "")
    if not text:
        return ""
    return text.replace("Х", "X").replace("×", "X")

def _wb_gtin_size_from_description(text):
    match = re.search(r"(?:размер|size)\s*[:№#-]?\s*([0-9]{1,3}(?:[.,][0-9]+)?)", str(text or ""), re.I)
    return _wb_gtin_norm_size(match.group(1)) if match else ""


def _wb_gtin_read_excel(path, account):
    """
    Read the selected seller's GTIN rows.
    Column A = size label, B = 13-digit GTIN, G = authoritative /BL or /WH suffix.
    Column C description is never used to infer colour.
    Excel row order is preserved for the requested cyclic assignment.
    """
    try:
        from openpyxl import load_workbook
    except Exception as exc:
        raise RuntimeError(
            "Для чтения Excel установите openpyxl: python -m pip install openpyxl"
        ) from exc

    account_text = str(account or "").strip()
    if account_text.startswith("ИП 2"):
        sheet_name = "Митрофанова"
    elif account_text.startswith("ИП 1"):
        sheet_name = "Мальгин"
    else:
        raise RuntimeError(
            f"Не удалось определить кабинет WB по значению «{account_text}». "
            "Выберите «ИП 1 (Мальгин)» или «ИП 2 (Митрофанова)»."
        )

    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in book.sheetnames:
            raise RuntimeError(
                f"В Excel нет листа «{sheet_name}». Для выбранного кабинета нужен именно этот лист."
            )

        ws = book[sheet_name]
        rows = []
        seen_gtins = {}
        for row_number, values in enumerate(ws.iter_rows(values_only=True), start=1):
            cells = list(values or ())
            if not any(value is not None for value in cells):
                continue

            # Column B is the only accepted source for the GTIN.
            raw = str(cells[1]).strip() if len(cells) > 1 and cells[1] is not None else ""
            if re.fullmatch(r"\d+\.0+", raw):
                raw = raw.split(".", 1)[0]
            if not re.fullmatch(r"\d{13}", raw):
                continue
            gtin = raw

            # Column G is the only accepted source for colour/suffix.
            suffix_text = str(cells[6] or "").strip().upper() if len(cells) > 6 else ""
            suffix_match = re.fullmatch(r"/(WH|BL)", suffix_text)
            if not suffix_match:
                raise RuntimeError(
                    f"Лист «{sheet_name}», строка {row_number}: в столбце G ожидался "
                    f"суффикс /BL или /WH, получено «{suffix_text or 'пусто'}». "
                    "Описание в столбце C не используется. Ничего не отправлено."
                )
            color = suffix_match.group(1)

            size_label = _wb_gtin_norm_size_label(cells[0]) if cells else ""
            size = _wb_gtin_norm_size(cells[0]) if cells else ""
            if not size_label and not size:
                raise RuntimeError(
                    f"Лист «{sheet_name}», строка {row_number}: в столбце A не указан размер GTIN {gtin}."
                )

            if gtin in seen_gtins:
                raise RuntimeError(
                    f"GTIN {gtin} повторяется в строках {seen_gtins[gtin]} и {row_number} "
                    f"листа «{sheet_name}»."
                )
            seen_gtins[gtin] = row_number
            rows.append({
                "gtin": gtin,
                "color": color,
                "size": size,
                "size_label": size_label,
                "excel_row": row_number,
                "source_suffix": suffix_text,
            })

        if not rows:
            raise RuntimeError(
                f"На листе «{sheet_name}» не найдено ни одного корректного GTIN "
                "в столбце B со значением /BL или /WH в столбце G."
            )

        label_keys = [(item["color"], item["size_label"]) for item in rows if item["size_label"]]
        duplicate_labels = sorted({key for key in label_keys if label_keys.count(key) > 1})
        if duplicate_labels:
            raise RuntimeError(
                f"В Excel повторяются пары суффикс/размер из столбцов G/A: {duplicate_labels}. "
                "Ничего не отправлено."
            )

        numeric_keys = [(item["color"], item["size"]) for item in rows if item["size"]]
        duplicate_numeric = sorted({key for key in numeric_keys if numeric_keys.count(key) > 1})
        if duplicate_numeric:
            raise RuntimeError(
                f"В Excel повторяются нормализованные пары суффикс/размер: {duplicate_numeric}. "
                "Ничего не отправлено."
            )

        return rows, sheet_name
    finally:
        book.close()

def _wb_gtin_vendor_color(vendor_code):
    match = re.search(r"/(WH|BL)(?:$|[^A-Z0-9])", str(vendor_code or "").strip().upper())
    return match.group(1) if match else ""


def _wb_gtin_retry_delay(error_text, retry_number):
    """Extract WB retry headers; use bounded exponential backoff if absent."""
    text = str(error_text or "")
    candidates = []
    for name in ("X-Ratelimit-Retry", "Retry-After", "X-Ratelimit-Reset"):
        match = re.search(r"(?i)" + re.escape(name) + r"\s*[=:]\s*['\"]?([0-9]+(?:\.[0-9]+)?)", text)
        if match:
            try:
                value = float(match.group(1))
                if value > 0:
                    candidates.append(value)
            except Exception:
                pass
    if candidates:
        return max(1, int(max(candidates)) + 2)
    return min(900, 15 * (2 ** max(0, retry_number - 1)))


def _wb_gtin_normalize_barcode(value):
    """Normalize WB barcode values so numeric/string formatting cannot bypass duplicate checks."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    # Excel/API may return an integer-like float as "1234567890123.0".
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    return re.sub(r"\D", "", text)


def _wb_gtin_commit_payload_to_cache(payload_cards, account=None):
    """Persist accepted card-level Additional GTIN values in the full account cache."""
    if not payload_cards:
        return 0

    selected_account = account or wb_api_account_var.get()
    changed = 0
    try:
        cached = _wb_api_read_catalog_cache(selected_account)
        if cached is None:
            raise RuntimeError("Локальный полный каталог отсутствует.")
        catalog_cards, _saved_at = cached
        catalog_map = {
            str(card.get("nmID")): card
            for card in catalog_cards
            if isinstance(card, dict) and card.get("nmID") is not None
        }

        for payload_card in payload_cards:
            nm_id = str(payload_card.get("nmID", ""))
            accepted_gtin = str(payload_card.get("gtin") or "").strip()
            if not nm_id or not accepted_gtin:
                continue

            cached_card = catalog_map.get(nm_id)
            if isinstance(cached_card, dict):
                if _wb_gtin_normalize_barcode(cached_card.get("gtin")) != _wb_gtin_normalize_barcode(accepted_gtin):
                    cached_card["gtin"] = accepted_gtin
                    changed += 1

            # Keep any currently displayed in-memory copies in sync as well.
            for mapping_name in ("_wb_api_cards", "_wb_api_blocked_card_map", "_wb_api_blocked_edit_cards"):
                mapping = globals().get(mapping_name)
                if isinstance(mapping, dict):
                    memory_card = mapping.get(nm_id)
                    if isinstance(memory_card, dict):
                        memory_card["gtin"] = accepted_gtin

        if changed:
            _wb_api_write_catalog_cache(list(catalog_map.values()), selected_account)
    except Exception as exc:
        log(f"WB API Additional GTIN: не удалось обновить локальный полный кэш: {exc}")
    return changed

def _wb_gtin_prepare_updates(cards, excel_rows, color_filter, all_cards=None):
    """
    Prepare safe per-size GTIN additions.

    A new, unique GTIN is appended to the matching size's `skus`.
    If a GTIN is already used by another size/card, WB permits it in the
    card-level `gtin` field only; that fallback is used only for one-size cards.
    A multi-size card needing more than one reused GTIN is skipped because
    the WB API has only one card-level `gtin` field.
    """
    mapping_by_label = {}
    mapping_by_numeric = {}
    for row in excel_rows:
        color = str(row.get("color", "")).upper()
        label = _wb_gtin_norm_size_label(row.get("size_label"))
        numeric = _wb_gtin_norm_size(row.get("size"))
        if label:
            mapping_by_label[(color, label)] = row
        if numeric:
            mapping_by_numeric[(color, numeric)] = row

    # Build a catalogue-wide index so a GTIN is never added to `skus`
    # for more than one listing/size.
    source_cards = all_cards if all_cards is not None else cards
    sku_owners = {}
    for existing_card in source_cards:
        if not isinstance(existing_card, dict):
            continue
        owner_nm = str(existing_card.get("nmID", ""))
        owner_vendor = str(existing_card.get("vendorCode", "")).strip()
        for existing_size in existing_card.get("sizes") or []:
            if not isinstance(existing_size, dict):
                continue
            owner_size = (
                _wb_gtin_norm_size_label(existing_size.get("techSize"))
                or _wb_gtin_norm_size(existing_size.get("wbSize"))
            )
            for sku in existing_size.get("skus") or []:
                normalized = _wb_gtin_normalize_barcode(sku)
                if normalized:
                    sku_owners.setdefault(normalized, []).append(
                        (owner_nm, owner_vendor, owner_size)
                    )

    updates = []
    preview = []
    skipped = []
    already_count = 0
    size_mismatch_count = 0
    size_mismatch_examples = []

    for card in cards:
        if not isinstance(card, dict):
            continue
        vendor = str(card.get("vendorCode", "")).strip()
        if not vendor.upper().startswith("FU-"):
            continue

        color = _wb_gtin_vendor_color(vendor)
        if not color or (color_filter in ("/WH", "/BL") and color != color_filter[1:]):
            continue

        sizes = card.get("sizes")
        if not isinstance(sizes, list) or not sizes:
            skipped.append((vendor, "В карточке WB нет размеров"))
            continue

        # Match each WB size to the explicit Excel size label first.
        # techSize is the seller's size label; wbSize is a separate WB size value.
        matched = []
        seen_size_keys = set()
        for index, size_obj in enumerate(sizes):
            if not isinstance(size_obj, dict):
                continue

            tech_raw = str(size_obj.get("techSize") or "").strip()
            wb_raw = str(size_obj.get("wbSize") or "").strip()
            tech_label = _wb_gtin_norm_size_label(tech_raw)
            tech_numeric = _wb_gtin_norm_size(tech_raw)
            wb_numeric = _wb_gtin_norm_size(wb_raw)

            row = None
            match_source = ""
            if tech_label and (color, tech_label) in mapping_by_label:
                row = mapping_by_label[(color, tech_label)]
                match_source = "techSize"
            elif tech_numeric and (color, tech_numeric) in mapping_by_numeric:
                row = mapping_by_numeric[(color, tech_numeric)]
                match_source = "techSize"
            elif wb_numeric and (color, wb_numeric) in mapping_by_numeric:
                row = mapping_by_numeric[(color, wb_numeric)]
                match_source = "wbSize"

            if row is None:
                continue

            # If both WB representations point to different Excel rows, do not
            # call it ambiguous: use the exact seller label in techSize and warn.
            wb_row = mapping_by_numeric.get((color, wb_numeric)) if wb_numeric else None
            if match_source == "techSize" and wb_row is not None:
                if _wb_gtin_normalize_barcode(wb_row.get("gtin")) != _wb_gtin_normalize_barcode(row.get("gtin")):
                    size_mismatch_count += 1
                    if len(size_mismatch_examples) < 8:
                        size_mismatch_examples.append(
                            f"{vendor}: techSize {tech_raw} → Excel {row.get('size_label') or row.get('size')}; "
                            f"wbSize {wb_raw} указывает на другой размер"
                        )

            row_key = (color, row.get("size_label") or row.get("size"))
            if row_key in seen_size_keys:
                skipped.append((vendor, f"В карточке WB повторяется размер {row.get('size_label') or row.get('size')}"))
                matched = []
                break
            seen_size_keys.add(row_key)
            matched.append({
                "index": index,
                "row": row,
                "size_display": tech_raw or wb_raw or str(row.get("size_label") or row.get("size")),
                "match_source": match_source,
            })

        if not matched:
            if not any(reason_vendor == vendor for reason_vendor, _ in skipped):
                skipped.append((vendor, "Не найден размер из столбца A Excel среди размеров карточки WB"))
            continue

        if card.get("nmID") is None or not vendor:
            skipped.append((vendor or "(без артикула)", "Нет nmID/vendorCode — карточка исключена"))
            continue

        # Construct only the writable size fields documented for cards/update.
        payload_sizes = []
        invalid_size = None
        for size_obj in sizes:
            if not isinstance(size_obj, dict) or size_obj.get("chrtID") is None:
                invalid_size = "В одном из размеров отсутствует chrtID — карточка исключена"
                break
            try:
                chrt_id = int(size_obj.get("chrtID"))
            except (TypeError, ValueError):
                invalid_size = f"Некорректный chrtID: {size_obj.get('chrtID')}"
                break

            payload_size = {"chrtID": chrt_id}
            if size_obj.get("techSize") is not None:
                payload_size["techSize"] = str(size_obj.get("techSize"))
            if size_obj.get("wbSize") is not None:
                payload_size["wbSize"] = str(size_obj.get("wbSize"))
            payload_size["skus"] = [
                str(sku).strip() for sku in (size_obj.get("skus") or [])
                if sku is not None and str(sku).strip()
            ]
            payload_sizes.append(payload_size)

        if invalid_size:
            skipped.append((vendor, invalid_size))
            continue

        # Plan all changes for this card first. Do not partially update a card
        # if it would need several card-level duplicate-GTIN values.
        pending_new_skus = []
        pending_reused_gtins = []
        card_gtin = _wb_gtin_normalize_barcode(card.get("gtin"))
        card_gtin_to_set = None
        card_already = 0

        for match in matched:
            index = match["index"]
            row = match["row"]
            gtin = str(row.get("gtin", "")).strip()
            normalized = _wb_gtin_normalize_barcode(gtin)
            if not normalized:
                skipped.append((vendor, f"Некорректный GTIN для размера {match['size_display']}"))
                pending_new_skus = []
                pending_reused_gtins = ["__INVALID__"]
                break

            current_skus = payload_sizes[index]["skus"]
            current_norms = {_wb_gtin_normalize_barcode(value) for value in current_skus}
            if normalized in current_norms or card_gtin == normalized:
                card_already += 1
                continue

            owners = sku_owners.get(normalized, [])
            if owners:
                pending_reused_gtins.append({
                    "gtin": gtin,
                    "normalized": normalized,
                    "size": match["size_display"],
                    "owners": owners,
                })
            else:
                pending_new_skus.append({
                    "index": index,
                    "gtin": gtin,
                    "normalized": normalized,
                    "size": match["size_display"],
                    "excel_size": row.get("size_label") or row.get("size") or "",
                })

        if "__INVALID__" in pending_reused_gtins:
            continue

        # WB has one top-level `gtin` field per card. It can represent one reused
        # GTIN only on a single-size card; it cannot represent one code per size.
        if pending_reused_gtins:
            unique_reused = {
                item["normalized"]: item for item in pending_reused_gtins
            }
            if len(unique_reused) > 1 or len(sizes) != 1:
                examples = ", ".join(
                    f"{item['size']} → {item['gtin']}" for item in unique_reused.values()
                )
                skipped.append((
                    vendor,
                    "GTIN уже используются в других размерах/карточках; "
                    "повторное использование возможно только через одно поле gtin на карточку, "
                    "а эта карточка содержит несколько размеров: " + examples
                ))
                continue

            reused = next(iter(unique_reused.values()))
            if card_gtin and card_gtin != reused["normalized"]:
                skipped.append((
                    vendor,
                    f"В карточке уже установлен другой дополнительный GTIN ({card.get('gtin')}); "
                    f"не заменяю его на {reused['gtin']}"
                ))
                continue
            if not card_gtin:
                card_gtin_to_set = reused["gtin"]

        for item in pending_new_skus:
            payload_sizes[item["index"]]["skus"].append(item["gtin"])

        # If everything is already present, no API update is needed.
        if not pending_new_skus and not card_gtin_to_set:
            already_count += card_already
            continue

        request_item = {}
        for key in ("nmID", "vendorCode", "kizMarked", "brand", "title", "description",
                    "dimensions", "characteristics", "documents", "gtin"):
            if key in card and card[key] is not None:
                if key != "gtin" or str(card[key]).strip():
                    request_item[key] = card[key]

        # Remove response-only dimensions validation fields.
        if isinstance(request_item.get("dimensions"), dict):
            request_item["dimensions"] = {
                key: request_item["dimensions"][key]
                for key in ("length", "width", "height", "weightBrutto")
                if key in request_item["dimensions"] and request_item["dimensions"][key] is not None
            }

        if isinstance(request_item.get("characteristics"), list):
            request_item["characteristics"] = [
                {"id": int(ch["id"]), "value": ch.get("value")}
                for ch in request_item["characteristics"]
                if isinstance(ch, dict) and ch.get("id") is not None and "value" in ch
            ]

        if "documents" in request_item:
            request_item["documents"] = _wb_api_clean_documents(request_item.get("documents"))

        request_item["nmID"] = int(card["nmID"])
        request_item["vendorCode"] = vendor
        request_item["sizes"] = payload_sizes
        if card_gtin_to_set:
            request_item["gtin"] = card_gtin_to_set

        updates.append(request_item)
        already_count += card_already

        for item in pending_new_skus:
            preview.append({
                "nmID": card.get("nmID"),
                "vendorCode": vendor,
                "size": item["size"],
                "excel_size": item["excel_size"],
                "gtin": item["gtin"],
                "action": "Добавить в skus размера",
            })
            # Reserve this unique GTIN for this size before processing next cards.
            sku_owners.setdefault(item["normalized"], []).append(
                (str(card.get("nmID")), vendor, _wb_gtin_norm_size_label(item["size"]) or item["size"])
            )

        if card_gtin_to_set:
            reused = next(iter({item["normalized"]: item for item in pending_reused_gtins}.values()))
            preview.append({
                "nmID": card.get("nmID"),
                "vendorCode": vendor,
                "size": reused["size"],
                "excel_size": reused["size"],
                "gtin": card_gtin_to_set,
                "action": "Дополнительный GTIN карточки (один размер)",
            })

    return updates, preview, skipped, already_count, size_mismatch_count, size_mismatch_examples

def _wb_gtin_build_additional_payload(card, gtin):
    """Build a cards/update payload that changes only the card-level gtin."""
    vendor = str(card.get("vendorCode", "")).strip()
    if card.get("nmID") is None or not vendor:
        return None, "Нет nmID/vendorCode"

    sizes = card.get("sizes")
    if not isinstance(sizes, list) or not sizes:
        return None, "В карточке нет размеров"

    payload_sizes = []
    for size_obj in sizes:
        if not isinstance(size_obj, dict) or size_obj.get("chrtID") is None:
            return None, "В одном из размеров отсутствует chrtID"
        try:
            chrt_id = int(size_obj.get("chrtID"))
        except (TypeError, ValueError):
            return None, f"Некорректный chrtID: {size_obj.get('chrtID')}"

        payload_size = {"chrtID": chrt_id}
        if size_obj.get("techSize") is not None:
            payload_size["techSize"] = str(size_obj.get("techSize"))
        if size_obj.get("wbSize") is not None:
            payload_size["wbSize"] = str(size_obj.get("wbSize"))
        payload_size["skus"] = [
            str(sku).strip()
            for sku in (size_obj.get("skus") or [])
            if sku is not None and str(sku).strip()
        ]
        payload_sizes.append(payload_size)

    request_item = {}
    for key in (
        "kizMarked", "brand", "title", "description",
        "dimensions", "characteristics", "documents",
    ):
        if key in card and card[key] is not None:
            request_item[key] = card[key]

    if isinstance(request_item.get("dimensions"), dict):
        request_item["dimensions"] = {
            key: request_item["dimensions"][key]
            for key in ("length", "width", "height", "weightBrutto")
            if key in request_item["dimensions"] and request_item["dimensions"][key] is not None
        }

    if isinstance(request_item.get("characteristics"), list):
        request_item["characteristics"] = [
            {"id": int(ch["id"]), "value": ch.get("value")}
            for ch in request_item["characteristics"]
            if isinstance(ch, dict) and ch.get("id") is not None and "value" in ch
        ]

    if "documents" in request_item:
        request_item["documents"] = _wb_api_clean_documents(request_item.get("documents"))

    request_item["nmID"] = int(card["nmID"])
    request_item["vendorCode"] = vendor
    request_item["sizes"] = payload_sizes
    request_item["gtin"] = str(gtin)
    return request_item, ""


def _wb_gtin_prepare_additional_updates(all_cards, excel_rows):
    """
    Assign Excel GTIN values directly to the card-level Additional GTIN field.
    /BL and /WH use independent cyclic pointers in original catalogue order.
    No lookup in sizes[].skus and no check of an existing card-level gtin.
    Existing sizes[].skus values are copied unchanged into the API payload.
    """
    rows_by_color = {"BL": [], "WH": []}
    for row in excel_rows:
        color = str(row.get("color", "")).upper()
        if color in rows_by_color:
            rows_by_color[color].append(row)

    for color in ("BL", "WH"):
        if not rows_by_color[color]:
            raise RuntimeError(f"В выбранном листе Excel нет GTIN для суффикса /{color}.")

    updates = []
    preview = []
    skipped = []
    report_rows = []
    already_count = 0
    target_cards = []
    target_by_color = {"BL": 0, "WH": 0, "UNKNOWN": 0}
    planned_by_color = {"BL": 0, "WH": 0}
    pointers = {"BL": 0, "WH": 0}

    # Iterate every FU card in the full cached catalogue, preserving WB order.
    for card in all_cards:
        if not isinstance(card, dict):
            continue
        vendor = str(card.get("vendorCode", "")).strip()
        if not vendor.upper().startswith("FU-"):
            continue

        target_cards.append(card)
        color = _wb_gtin_vendor_color(vendor)
        if color not in ("BL", "WH"):
            target_by_color["UNKNOWN"] += 1
            item = {
                "nmID": card.get("nmID", ""),
                "vendorCode": vendor,
                "color": "",
                "gtin": "",
                "current_gtin": str(card.get("gtin") or ""),
                "excel_row": "",
                "source_nmID": "",
                "source_vendor": "",
                "source_size": "",
                "status": "Пропущено",
                "reason": "В артикуле FU нет точного суффикса /BL или /WH — невозможно выбрать группу Excel.",
            }
            report_rows.append(item)
            skipped.append(item)
            continue

        target_by_color[color] += 1
        color_rows = rows_by_color[color]
        selected_row = color_rows[pointers[color] % len(color_rows)]
        pointers[color] += 1

        gtin = str(selected_row.get("gtin", "")).strip()
        nm_id = str(card.get("nmID", "")).strip()
        current_gtin = str(card.get("gtin") or "")

        if not nm_id:
            item = {
                "nmID": "",
                "vendorCode": vendor,
                "color": color,
                "gtin": gtin,
                "current_gtin": current_gtin,
                "excel_row": selected_row.get("excel_row", ""),
                "source_nmID": "",
                "source_vendor": "",
                "source_size": "",
                "status": "Пропущено",
                "reason": "В карточке отсутствует nmID.",
            }
            report_rows.append(item)
            skipped.append(item)
            continue

        # Direct assignment: the selected Excel value always replaces card.gtin.
        # No catalogue search for this GTIN is performed.
        payload, payload_error = _wb_gtin_build_additional_payload(card, gtin)
        if payload_error:
            item = {
                "nmID": card.get("nmID", ""),
                "vendorCode": vendor,
                "color": color,
                "gtin": gtin,
                "current_gtin": current_gtin,
                "excel_row": selected_row.get("excel_row", ""),
                "source_nmID": "",
                "source_vendor": "",
                "source_size": "",
                "status": "Пропущено",
                "reason": payload_error,
            }
            report_rows.append(item)
            skipped.append(item)
            continue

        updates.append(payload)
        planned_by_color[color] += 1
        preview_item = {
            "nmID": card.get("nmID"),
            "vendorCode": vendor,
            "color": color,
            "gtin": gtin,
            "current_gtin": current_gtin,
            "excel_row": selected_row.get("excel_row", ""),
            "source_nmID": "",
            "source_vendor": "",
            "source_size": "",
            "status": "К отправке",
            "reason": "",
        }
        preview.append(preview_item)
        report_rows.append(preview_item.copy())

    stats = {
        "total_fu": len(target_cards),
        "target_by_color": target_by_color,
        "planned_by_color": planned_by_color,
        "already_count": already_count,
        "master_card_count": 0,
        "skipped_count": len(skipped),
        "unique_gtins": len({
            str(row.get("gtin", "")).strip()
            for row in excel_rows if str(row.get("gtin", "")).strip()
        }),
        "gtins_by_color": {color: len(rows_by_color[color]) for color in ("BL", "WH")},
    }
    return updates, preview, skipped, already_count, stats, report_rows



def wb_api_test_gtin_one_article():
    """Test Additional GTIN assignment on exactly one selected FU card."""
    global _wb_api_running

    if _wb_api_running:
        messagebox.showinfo(
            "Проверка GTIN на одном артикуле",
            "Дождитесь завершения текущей операции WB API.",
            parent=wb_api_frame,
        )
        return

    if globals().get("_wb_api_blocked_view_active", False):
        messagebox.showwarning(
            "Проверка GTIN на одном артикуле",
            "Перейдите обратно в обычный каталог WB и выберите одну карточку FU-.",
            parent=wb_api_frame,
        )
        return

    selected_ids = list(wb_api_tree.selection())
    if len(selected_ids) != 1:
        messagebox.showwarning(
            "Проверка GTIN на одном артикуле",
            "Сначала выберите ровно одну карточку FU- в обычном каталоге.\n\n"
            "Не выделяйте несколько строк.",
            parent=wb_api_frame,
        )
        return

    selected_nm_id = str(selected_ids[0]).strip()
    selected_ui_card = _wb_api_cards.get(selected_nm_id)
    if not isinstance(selected_ui_card, dict):
        messagebox.showerror(
            "Проверка GTIN на одном артикуле",
            "Не удалось найти выбранную карточку в локальном каталоге. "
            "Обновите каталог WB и повторите попытку.",
            parent=wb_api_frame,
        )
        return

    selected_vendor = str(selected_ui_card.get("vendorCode", "")).strip()
    if not selected_vendor.upper().startswith("FU-"):
        messagebox.showwarning(
            "Проверка GTIN на одном артикуле",
            f"Выбрана не футболка FU-:\n{selected_vendor or selected_nm_id}\n\n"
            "Выберите один артикул, начинающийся с FU-.",
            parent=wb_api_frame,
        )
        return

    selected_color = _wb_gtin_vendor_color(selected_vendor)
    if selected_color not in ("BL", "WH"):
        messagebox.showwarning(
            "Проверка GTIN на одном артикуле",
            f"У артикула {selected_vendor} нет корректного суффикса /BL или /WH.",
            parent=wb_api_frame,
        )
        return

    account = wb_api_account_var.get()

    try:
        cached_catalog = _wb_api_read_catalog_cache(account)
        if not cached_catalog:
            raise RuntimeError("Полный каталог отсутствует. Сначала нажмите «Обновить каталог WB».")

        all_cards, saved_at = cached_catalog
        if not saved_at:
            raise RuntimeError("У полного каталога отсутствует дата обновления.")

        from datetime import datetime
        cache_stamp = datetime.strptime(str(saved_at), "%Y-%m-%d %H:%M:%S")
        cache_age = max(0, (datetime.now() - cache_stamp).total_seconds())
        if cache_age > 24 * 60 * 60:
            age_text = _wb_api_catalog_age_text(saved_at).strip(" ·")
            raise RuntimeError(
                f"Каталог обновлялся {age_text} назад. "
                "Сначала обновите полный каталог WB."
            )

        full_card = next(
            (
                card for card in all_cards
                if isinstance(card, dict) and str(card.get("nmID", "")).strip() == selected_nm_id
            ),
            None,
        )
        if not isinstance(full_card, dict):
            raise RuntimeError(
                "Выбранная карточка не найдена в полном кэше WB. "
                "Обновите каталог и выберите её заново."
            )

        from tkinter import filedialog
        excel_path = filedialog.askopenfilename(
            parent=wb_api_frame,
            title=f"Выберите Excel с GTIN для проверки {selected_vendor}",
            filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
        )
        if not excel_path:
            return

        excel_rows, sheet_name = _wb_gtin_read_excel(excel_path, account)
        updates, preview, skipped, already_count, stats, report_rows = (
            _wb_gtin_prepare_additional_updates(all_cards, excel_rows)
        )

        selected_preview = next(
            (item for item in preview if str(item.get("nmID", "")).strip() == selected_nm_id),
            None,
        )
        selected_payload = next(
            (item for item in updates if str(item.get("nmID", "")).strip() == selected_nm_id),
            None,
        )

        if not selected_preview or not selected_payload:
            selected_result = next(
                (
                    item for item in report_rows
                    if str(item.get("nmID", "")).strip() == selected_nm_id
                ),
                None,
            )
            if selected_result:
                status = str(selected_result.get("status", "Пропущено"))
                reason = str(selected_result.get("reason", "")).strip()
                message = (
                    f"Артикул: {selected_vendor}\n"
                    f"nmID: {selected_nm_id}\n"
                    f"Результат проверки: {status}\n"
                )
                if selected_result.get("gtin"):
                    message += f"GTIN из Excel: {selected_result['gtin']}\n"
                if reason:
                    message += f"\nПричина: {reason}"
                if status == "Уже установлено":
                    message += "\n\nИзменение не отправлялось: такое значение уже стоит в карточке."
            else:
                message = (
                    f"Артикул {selected_vendor} не попал в предварительный список.\n"
                    "Изменение не отправлялось."
                )
            messagebox.showwarning(
                "Проверка GTIN — карточка не готова",
                message,
                parent=wb_api_frame,
            )
            return

    except Exception as exc:
        messagebox.showerror(
            "Проверка GTIN — ошибка подготовки",
            str(exc),
            parent=wb_api_frame,
        )
        return

    confirm_text = (
        "БУДЕТ ИЗМЕНЕНА ТОЛЬКО ОДНА КАРТОЧКА.\\n\\n"
        f"Кабинет: {account}\\n"
        f"Лист Excel: {sheet_name}\\n"
        f"Артикул: {selected_preview['vendorCode']}\\n"
        f"nmID: {selected_preview['nmID']}\\n"
        f"Цветовая группа: /{selected_preview['color']}\\n"
        f"GTIN для поля «Дополнительный GTIN»: {selected_preview['gtin']}\\n"
        f"Строка Excel: {selected_preview['excel_row']}\\n"
        f"Текущее значение Дополнительного GTIN: {selected_preview.get('current_gtin') or 'пусто'}\\n\\n"
        "GTIN записывается напрямую из Excel. Поиск этого кода в sizes[].skus не выполняется.\\n"
        "Если поле «Дополнительный GTIN» уже заполнено, оно будет заменено значением из Excel.\\n"
        "Обычные баркоды размеров sizes[].skus не изменяются.\\n"
        "Остальные карточки не отправляются и не изменяются.\\n\\n"
        "Отправить один тестовый запрос в Wildberries?"
    )

    if not messagebox.askyesno(
        "Подтверждение — один тестовый артикул",
        confirm_text,
        parent=wb_api_frame,
    ):
        return

    try:
        token = _wb_api_get_token(account)
    except Exception as exc:
        messagebox.showerror(
            "Проверка GTIN — токен WB",
            str(exc),
            parent=wb_api_frame,
        )
        return

    _wb_api_running = True
    try:
        wb_api_gtin_button.config(state="disabled")
        wb_api_gtin_test_button.config(state="disabled")
    except Exception:
        pass

    wb_api_status_var.set(f"Проверка Дополнительного GTIN: {selected_vendor}…")
    _wb_api_progress_var.set(
        f"ТЕСТ ОДНОЙ КАРТОЧКИ · {selected_vendor} · GTIN {selected_preview['gtin']}"
    )
    log(
        f"WB API Additional GTIN TEST: старт · account={account} · "
        f"vendor={selected_vendor} · nmID={selected_nm_id} · "
        f"gtin={selected_preview['gtin']}"
    )

    def worker():
        error = None
        answer = None
        try:
            answer = _wb_api_request(
                "POST",
                "/content/v2/cards/update",
                token,
                [selected_payload],
                timeout=120,
            )
            if isinstance(answer, dict) and answer.get("error"):
                raise RuntimeError(
                    str(answer.get("errorText") or answer.get("additionalErrors") or answer)
                )
        except Exception as exc:
            error = str(exc)

        def finish():
            global _wb_api_running
            _wb_api_running = False
            try:
                wb_api_gtin_button.config(state="normal")
                wb_api_gtin_test_button.config(state="normal")
            except Exception:
                pass

            if error:
                wb_api_status_var.set(f"Ошибка тестового GTIN: {selected_vendor}")
                log(
                    f"WB API Additional GTIN TEST: ошибка · {selected_vendor} · {error}"
                )
                messagebox.showerror(
                    "Проверка GTIN — ошибка WB",
                    f"WB не подтвердил запрос для карточки {selected_vendor}.\n\n"
                    f"Ошибка: {error}\n\n"
                    "Обновите каталог WB перед повторной проверкой.",
                    parent=wb_api_frame,
                )
                return

            cached_count = _wb_gtin_commit_payload_to_cache(
                [{"nmID": selected_payload.get("nmID"), "gtin": selected_payload.get("gtin")}],
                account,
            )
            _wb_api_refresh_active_tree()
            wb_api_status_var.set(f"Тестовый запрос GTIN принят WB: {selected_vendor}")
            _wb_api_progress_var.set(
                f"ТЕСТ ОТПРАВЛЕН · {selected_vendor} · обновите каталог для проверки сохранения"
            )
            log(
                f"WB API Additional GTIN TEST: запрос принят · {selected_vendor} · "
                f"nmID={selected_nm_id} · cache_updated={cached_count} · "
                f"response={str(answer)[:500]}"
            )
            messagebox.showinfo(
                "Проверка GTIN — запрос принят",
                f"Wildberries принял запрос для одной карточки:\n\n"
                f"{selected_vendor}\n"
                f"GTIN: {selected_preview['gtin']}\n\n"
                "Это подтверждает приём запроса API, но ещё не гарантирует окончательное "
                "сохранение поля на стороне WB.\n\n"
                "Нажмите «Обновить каталог WB» и проверьте поле «Дополнительный GTIN» "
                "в этой карточке. Массовая отправка не запускалась.",
                parent=wb_api_frame,
            )

        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()


def wb_api_add_gtin_from_excel():
    """Cycle Excel GTIN values into the card-level Additional GTIN field for all FU cards."""
    global _wb_api_running
    if _wb_api_running:
        messagebox.showinfo(
            "Дополнительный GTIN",
            "Дождитесь завершения текущей операции WB API.",
            parent=wb_api_frame,
        )
        return

    from tkinter import filedialog
    account = wb_api_account_var.get()

    # Always use the fresh full account catalogue, not the current visible/filtered table.
    try:
        cached_catalog = _wb_api_read_catalog_cache(account)
        if not cached_catalog:
            messagebox.showwarning(
                "Дополнительный GTIN — обновите каталог",
                "Сначала нажмите «Обновить каталог WB». Нужен полный каталог аккаунта, "
                "чтобы распределить GTIN по всем артикулам FU- в порядке каталога.",
                parent=wb_api_frame,
            )
            return

        all_cards, saved_at = cached_catalog
        if not saved_at:
            raise RuntimeError("У полного каталога отсутствует дата обновления.")
        from datetime import datetime
        cache_stamp = datetime.strptime(str(saved_at), "%Y-%m-%d %H:%M:%S")
        cache_age = max(0, (datetime.now() - cache_stamp).total_seconds())
        if cache_age > 24 * 60 * 60:
            age_text = _wb_api_catalog_age_text(saved_at).strip(" ·")
            messagebox.showwarning(
                "Дополнительный GTIN — каталог устарел",
                f"Полный каталог обновлялся: {age_text} назад.\n\n"
                "Нажмите «Обновить каталог», дождитесь завершения и повторите импорт.",
                parent=wb_api_frame,
            )
            return
    except Exception as exc:
        messagebox.showwarning(
            "Дополнительный GTIN — не удалось проверить каталог",
            f"Не удалось прочитать актуальный полный каталог: {exc}\n\n"
            "Обновите каталог WB и повторите импорт.",
            parent=wb_api_frame,
        )
        return

    from pathlib import Path
    path = filedialog.askopenfilename(
        parent=wb_api_frame,
        title=f"Выберите Excel с GTIN для {account}",
        filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")],
    )
    if not path:
        return

    try:
        excel_rows, sheet_name = _wb_gtin_read_excel(path, account)
        fu_count = sum(
            1 for card in all_cards
            if isinstance(card, dict)
            and str(card.get("vendorCode", "")).strip().upper().startswith("FU-")
        )
        if fu_count == 0:
            messagebox.showwarning(
                "Дополнительный GTIN — нет артикулов FU",
                f"В полном каталоге {len(all_cards):,} карточек не найдено ни одного артикула FU-.",
                parent=wb_api_frame,
            )
            return

        updates, preview, skipped, already_count, stats, report_rows = (
            _wb_gtin_prepare_additional_updates(all_cards, excel_rows)
        )
    except Exception as exc:
        messagebox.showerror(
            "Дополнительный GTIN — ошибка подготовки",
            str(exc),
            parent=wb_api_frame,
        )
        return

    # Write a complete per-card audit file so 15,000 assignments can be reviewed
    # outside the compact confirmation dialog.
    report_path = ""
    try:
        stamp = time.strftime("%Y%m%d_%H%M%S")
        report_file = Path(path).with_name(f"GTIN_предпросмотр_FU_{stamp}.csv")
        with report_file.open("w", newline="", encoding="utf-8-sig") as stream:
            fieldnames = [
                "Статус", "nmID", "Артикул продавца", "Суффикс",
                "GTIN для записи", "Текущий GTIN", "Строка Excel", "Причина пропуска",
            ]
            writer = csv.DictWriter(stream, fieldnames=fieldnames, delimiter=";")
            writer.writeheader()
            for item in report_rows:
                writer.writerow({
                    "Статус": item.get("status", ""),
                    "nmID": item.get("nmID", ""),
                    "Артикул продавца": item.get("vendorCode", ""),
                    "Суффикс": "/" + item.get("color", "") if item.get("color") else "",
                    "GTIN для записи": item.get("gtin", ""),
                    "Текущий GTIN": item.get("current_gtin", ""),
                    "Строка Excel": item.get("excel_row", ""),
                    "Причина пропуска": item.get("reason", ""),
                })
        report_path = str(report_file)
    except Exception as exc:
        log(f"WB API Additional GTIN: не удалось создать CSV-предпросмотр: {exc}")

    reason_counts = collections.Counter(
        item.get("reason", "Неизвестная причина") for item in skipped
    )
    reason_lines = []
    for reason, count in reason_counts.most_common(7):
        example = next(
            (item.get("vendorCode") for item in skipped if item.get("reason") == reason),
            "",
        )
        reason_lines.append(f"• {count:,}: {reason} (пример: {example})")

    if not updates:
        message = (
            f"Кабинет: {account}\nЛист Excel: «{sheet_name}»\n"
            f"Полный каталог: {len(all_cards):,} карточек\n"
            f"Артикулов FU-: {stats['total_fu']:,}\n"
            f"  /BL: {stats['target_by_color']['BL']:,}\n"
            f"  /WH: {stats['target_by_color']['WH']:,}\n"
            f"GTIN в Excel: {len(excel_rows)} "
            f"({stats['gtins_by_color']['BL']} /BL и {stats['gtins_by_color']['WH']} /WH)\n"
            f"Уже установлено: {already_count:,}\n"
            f"Пропущено: {len(skipped):,}\n\n"
            "Не удалось подготовить записи: проверьте наличие nmID, размеров и chrtID в карточках.\\n\\n"
            + ("\n".join(reason_lines) if reason_lines else "Нет подходящих карточек.")
        )
        if report_path:
            message += f"\n\nПолный отчёт: {report_path}"
        messagebox.showinfo(
            "Дополнительный GTIN — нет записей для отправки",
            message,
            parent=wb_api_frame,
        )
        log(
            f"WB API Additional GTIN: нет обновлений · account={account} · "
            f"FU={stats['total_fu']} · skipped={len(skipped)} · already={already_count}"
        )
        return

    sample_lines = [
        f"{item['vendorCode']} → {item['gtin']} · /{item['color']} · "
        f"Excel строка {item['excel_row']}"
        for item in preview[:18]
    ]
    if len(preview) > 18:
        sample_lines.append(f"… и ещё {len(preview) - 18:,} карточек")

    confirm_text = (
        f"Кабинет: {account}\nЛист Excel: «{sheet_name}»\n"
        f"Полный каталог: {len(all_cards):,} карточек\n"
        f"Найдено артикулов FU-: {stats['total_fu']:,}\n"
        f"  /BL: {stats['target_by_color']['BL']:,} → к отправке {stats['planned_by_color']['BL']:,}\n"
        f"  /WH: {stats['target_by_color']['WH']:,} → к отправке {stats['planned_by_color']['WH']:,}\n\n"
        f"GTIN в Excel: {len(excel_rows)} "
        f"({stats['gtins_by_color']['BL']} /BL и {stats['gtins_by_color']['WH']} /WH)\n"
        f"Карточек к обновлению: {len(updates):,}\n"
        f"Уже установлено: {already_count:,}\n"
        f"Пропущено: {len(skipped):,}\n\n"
        "ПРАВИЛО РАСПРЕДЕЛЕНИЯ:\n"
        "• Все FU- карточки берутся из полного каталога в исходном порядке.\n"
        "• Суффикс /BL или /WH в артикуле продавца определяет группу; "
        "столбец G Excel является источником этой группы.\n"
        "• Для /BL и /WH отдельные списки GTIN циклически повторяются "
        "в порядке строк Excel.\n"
        "• Записывается одно значение в верхнеуровневое поле `gtin` "
        "«Дополнительный GTIN» каждой карточки.\n"
        "• Значение из Excel напрямую записывается в верхнеуровневое поле `gtin`.\\n"
        "• Если «Дополнительный GTIN» уже заполнен, он заменяется новым значением из Excel.\\n"
        "• Поиск GTIN в `sizes[].skus`, проверка владельца и проверка повторного использования "
        "в каталоге не выполняются.\\n"
        "• Существующие значения `sizes[].skus` копируются в запрос без изменений.\\n\\n"
        "ВАЖНО: циклическое распределение не проверяет совпадение дизайна/модели товара. "
        "Убедитесь, что выбранные GTIN действительно допустимо использовать для всех этих FU-карточек.\n\n"
        "Предпросмотр первых карточек:\n" + "\n".join(sample_lines)
    )
    if report_path:
        confirm_text += f"\n\nПолный CSV-отчёт по всем карточкам:\n{report_path}"
    confirm_text += "\n\nОтправить подготовленные изменения в Wildberries?"

    if not messagebox.askyesno(
        "Подтверждение массового заполнения Дополнительного GTIN",
        confirm_text,
        parent=wb_api_frame,
    ):
        return

    try:
        token = _wb_api_get_token(account)
    except Exception as exc:
        messagebox.showerror("Дополнительный GTIN — токен WB", str(exc), parent=wb_api_frame)
        return

    _wb_api_running = True
    wb_api_gtin_button.config(state="disabled")
    try:
        wb_api_gtin_test_button.config(state="disabled")
    except Exception:
        pass
    wb_api_status_var.set(f"Дополнительный GTIN: отправка {len(updates):,} карточек…")
    _wb_api_progress_var.set(
        f"Дополнительный GTIN · /BL {stats['planned_by_color']['BL']:,} · "
        f"/WH {stats['planned_by_color']['WH']:,} · {account}"
    )
    log(
        f"WB API Additional GTIN cycle: старт · account={account} · sheet={sheet_name} · "
        f"full_catalog={len(all_cards)} · FU={stats['total_fu']} · "
        f"updates={len(updates)} · BL={stats['planned_by_color']['BL']} · "
        f"WH={stats['planned_by_color']['WH']} · skipped={len(skipped)}"
    )

    def worker():
        error = None
        sent_cards = 0
        request_count = 0
        accepted_cache_updates = []

        def send_gtin_batch(batch, label):
            nonlocal sent_cards, request_count
            if not batch:
                return

            rate_retry = 0
            while True:
                request_count += 1
                try:
                    answer = _wb_api_request(
                        "POST", "/content/v2/cards/update", token, batch, timeout=120
                    )
                    if isinstance(answer, dict) and answer.get("error"):
                        raise RuntimeError(
                            str(answer.get("errorText") or answer.get("additionalErrors") or answer)
                        )
                    break
                except Exception as exc:
                    error_text = str(exc)
                    is_413 = (
                        "HTTP 413" in error_text
                        or "413 Request Entity Too Large" in error_text
                        or "Request Entity Too Large" in error_text
                        or '"status":413' in error_text
                        or "'status': 413" in error_text
                    )
                    is_429 = (
                        "HTTP 429" in error_text
                        or "Too Many Requests" in error_text
                        or '"status": 429' in error_text
                        or '"status":429' in error_text
                    )

                    if is_413 and len(batch) > 1:
                        middle = len(batch) // 2
                        send_gtin_batch(batch[:middle], label + ".1")
                        send_gtin_batch(batch[middle:], label + ".2")
                        return
                    if is_413:
                        raise RuntimeError(
                            "WB вернул HTTP 413 даже для одной карточки. "
                            f"Артикул: {batch[0].get('vendorCode', 'неизвестен')}"
                        ) from exc

                    if is_429:
                        rate_retry += 1
                        if rate_retry > 10:
                            raise RuntimeError(
                                f"WB продолжает возвращать HTTP 429 после {rate_retry - 1} повторов. "
                                "Предыдущие принятые пакеты сохранены; текущий пакет не принят. "
                                f"Последняя ошибка: {error_text}"
                            ) from exc
                        wait_seconds = _wb_gtin_retry_delay(error_text, rate_retry)
                        log(
                            f"WB API Additional GTIN: HTTP 429 для пакета {label}; "
                            f"ожидание {wait_seconds} сек. (повтор {rate_retry}/10)"
                        )
                        remaining = wait_seconds
                        while remaining > 0:
                            slice_seconds = min(30, remaining)
                            time.sleep(slice_seconds)
                            remaining -= slice_seconds
                        continue

                    raise

            sent_cards += len(batch)
            accepted_cache_updates.extend(
                {"nmID": item.get("nmID"), "gtin": item.get("gtin")}
                for item in batch
            )
            log(
                f"WB API Additional GTIN: WB принял пакет {label} · "
                f"карточек {len(batch)} · всего принято {sent_cards}/{len(updates)}"
            )

        try:
            initial_batch_size = 100
            for start in range(0, len(updates), initial_batch_size):
                send_gtin_batch(
                    updates[start:start + initial_batch_size],
                    str(start // initial_batch_size + 1),
                )
        except Exception as exc:
            error = str(exc)

        def finish():
            global _wb_api_running
            _wb_api_running = False
            wb_api_gtin_button.config(state="normal")
            try:
                wb_api_gtin_test_button.config(state="normal")
            except Exception:
                pass

            cached_count = _wb_gtin_commit_payload_to_cache(accepted_cache_updates, account)
            if error:
                wb_api_status_var.set(
                    f"Ошибка Additional GTIN после {sent_cards:,} принятых карточек"
                )
                log(
                    f"WB API Additional GTIN: ошибка · принято={sent_cards}; "
                    f"обновлено в кэше={cached_count}; {error}"
                )
                messagebox.showerror(
                    "Дополнительный GTIN — ошибка отправки",
                    f"WB принял запросы для {sent_cards:,} из {len(updates):,} карточек.\n"
                    f"Локальный кэш обновлён для {cached_count:,} карточек.\n\n"
                    f"Ошибка: {error}\n\n"
                    "Уже принятые пакеты не отправлялись повторно. Обновите каталог WB "
                    "перед следующей попыткой, чтобы проверить фактически сохранённые значения.",
                    parent=wb_api_frame,
                )
                return

            _wb_api_refresh_active_tree()
            wb_api_status_var.set(
                f"Дополнительный GTIN: WB принял запросы для {sent_cards:,} карточек"
            )
            _wb_api_progress_var.set(
                "Запросы Additional GTIN приняты · обновите каталог для проверки результата"
            )
            log(
                f"WB API Additional GTIN: завершено · account={account} · "
                f"cards={sent_cards} · requests={request_count} · "
                f"cache_updated={cached_count}"
            )
            messagebox.showinfo(
                "Дополнительный GTIN — запросы приняты",
                f"WB принял запросы для {sent_cards:,} карточек.\n"
                f"Изменения записаны только в поле `gtin`.\n"
                f"Обычные баркоды размеров не изменялись.\n"
                f"Пропущено при подготовке: {len(skipped):,}.\n"
                f"API-запросов: {request_count}.\n\n"
                "Обновите каталог WB и проверьте поле «Дополнительный GTIN» в карточках. "
                "HTTP 200 означает приём запроса, а не окончательное подтверждение сохранения.",
                parent=wb_api_frame,
            )

        root.after(0, finish)

    threading.Thread(target=worker, daemon=True).start()

wb_api_toolbar_row2 = tk.Frame(wb_api_toolbar, bg=PANEL)
wb_api_toolbar_row2.pack(fill="x")
tk.Button(wb_api_toolbar_row2, text="✎ ПЕРЕИМЕНОВАТЬ", command=wb_api_edit_selected_title, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left", padx=(0, 6))
tk.Button(wb_api_toolbar_row2, text="↓ ЭКСПОРТ ТАБЛИЦЫ", command=wb_api_export_selected_table, bg=PURPLE, fg=WHITE, relief="flat", padx=12, pady=6).pack(side="left", padx=(0, 6))
# Dedicated photo toolbar. Use separate left/right packing so the expanding
# upload button can never cover the STOP control (old pack order hid it).
wb_api_photo_row = tk.Frame(wb_api_frame, bg=PANEL)
wb_api_photo_row.pack(fill="x", pady=(2, 9))
wb_api_photo_controls = tk.Frame(wb_api_photo_row, bg=PANEL)
wb_api_photo_controls._wb_keep_pack_layout = True
wb_api_photo_controls.pack(fill="x")
wb_api_stop_photos_button = tk.Button(
    wb_api_photo_controls, text="⛔ СТОП", command=wb_api_stop_photo_upload,
    bg="#9B2635", fg=WHITE, activebackground="#B83243", activeforeground=WHITE,
    relief="flat", padx=22, pady=9, font=("Segoe UI", 10, "bold"), state="disabled",
)
# Reserve the right-hand space for STOP first; the expanding button is packed second.
wb_api_stop_photos_button.pack(side="right", padx=(8, 0))
wb_api_add_photos_button = tk.Button(
    wb_api_photo_controls,
    text="▣  ДОБАВИТЬ ФОТО В WB",
    command=wb_api_add_selected_main_photos,
    bg=GREEN, fg="#08120D", activebackground=GREEN, activeforeground="#08120D",
    relief="flat", padx=16, pady=9, font=("Segoe UI", 10, "bold"), anchor="center",
)
wb_api_add_photos_button.pack(side="left", fill="x", expand=True)
tk.Button(
    wb_api_photo_row, text="ЖУРНАЛ ОШИБОК", command=_wb_photo_open_diagnostic_log,
    bg=PANEL_3, fg=WHITE, relief="flat", padx=12, pady=8,
).pack(side="right", padx=(8, 0), pady=(5, 0))
tk.Button(wb_api_toolbar_row2, text="✎ МАССОВО: НАЗВАНИЯ", command=wb_api_bulk_edit_titles, bg=BLUE, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left", padx=(0, 6))
tk.Button(wb_api_toolbar_row2, text="▤ МАССОВО: ПОЛЯ", command=wb_api_bulk_edit_fields, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left")
tk.Button(
    wb_api_toolbar_row2,
    text="✎ ПРАВИТЬ ВЫБРАННЫЕ",
    command=lambda: wb_api_bulk_edit_fields(selected_only=True),
    bg="#6D35C7", fg=WHITE, relief="flat", padx=10, pady=6,
).pack(side="left", padx=(6, 0))
wb_api_gtin_button = tk.Button(
    wb_api_toolbar_row2, text="▦ GTIN ИЗ EXCEL",
    command=wb_api_add_gtin_from_excel, bg=GREEN, fg="#08120D",
    relief="flat", padx=10, pady=6,
)
wb_api_gtin_button.pack(side="left", padx=(6, 0))
wb_api_gtin_test_button = tk.Button(
    wb_api_toolbar_row2,
    text="✓ ПРОВЕРИТЬ GTIN (1 АРТИКУЛ)",
    command=wb_api_test_gtin_one_article,
    bg="#2E8B57", fg=WHITE, activebackground="#267449",
    relief="flat", padx=10, pady=6,
)
wb_api_gtin_test_button.pack(side="left", padx=(6, 0))
_wb_layout_wb_toolbar_grid(wb_api_toolbar_row2, columns=3)

progress_row = tk.Frame(wb_api_frame, bg=PANEL)
progress_row.pack(fill="x", pady=(0, 8))
tk.Label(progress_row, textvariable=_wb_api_progress_var, bg=PANEL, fg=GRAY, anchor="w").pack(fill="x")
wb_api_progressbar = ttk.Progressbar(progress_row, mode="indeterminate", length=300)
wb_api_progressbar.pack(fill="x", pady=(4, 0))
filter_row = tk.Frame(wb_api_frame, bg=PANEL)
filter_row.pack(fill="x", pady=(0, 6))
tk.Label(filter_row, text="Поиск:", bg=PANEL, fg=GRAY).pack(side="left", padx=(0, 6))
filter_entry = tk.Entry(filter_row, textvariable=wb_api_filter_var, bg=PANEL_2, fg=WHITE, insertbackground=WHITE, relief="flat")
filter_entry.pack(side="left", fill="x", expand=True, ipady=6)
tk.Label(filter_row, text="Группа:", bg=PANEL, fg=GRAY).pack(side="left", padx=(12, 5))
wb_api_prefix_combo = ttk.Combobox(filter_row, textvariable=wb_api_prefix_var,
    state="readonly", width=12,
    values=("Все артикулы", "FU-", "WP-", "SB-", "SHO-", "NA-", "KLEY-", "Другие"))
wb_api_prefix_combo.pack(side="left")
wb_api_prefix_combo.bind("<<ComboboxSelected>>", lambda _e: _wb_api_refresh_active_tree())
tk.Label(filter_row, text="Цвет:", bg=PANEL, fg=GRAY).pack(side="left", padx=(10, 5))
wb_api_color_combo = ttk.Combobox(
    filter_row, textvariable=wb_api_color_var, state="readonly", width=9,
    values=("Все цвета", "/WH", "/BL"),
)
wb_api_color_combo.pack(side="left")
wb_api_color_combo.bind("<<ComboboxSelected>>", lambda _e: _wb_api_refresh_active_tree())
wb_api_filter_var.trace_add("write", lambda *_: _wb_api_refresh_active_tree())
wb_api_filter_var.trace_add("write", lambda *_: _wb_api_blocked_refresh_tree() if _wb_api_blocked_view_active else None)
tk.Label(filter_row, textvariable=wb_api_count_var, bg=PANEL, fg=GRAY).pack(side="right", padx=(10, 0))
wb_api_table_frame = tk.Frame(wb_api_frame, bg=PANEL)
wb_api_table_frame.pack(fill="both", expand=True)
wb_api_cols = ("nmID", "vendorCode", "title", "new_title", "status")
wb_api_tree = ttk.Treeview(wb_api_table_frame, columns=wb_api_cols, show="headings", selectmode="extended", height=14)
for col, heading, width in (("nmID", "nmID WB", 95), ("vendorCode", "Артикул продавца", 150), ("title", "Текущее название", 330), ("new_title", "Новое название", 330), ("status", "Статус", 90)):
    wb_api_tree.heading(col, text=heading, command=lambda c=col: _wb_api_sort_by(c))
    wb_api_tree.column(col, width=width, minwidth=70, anchor="w")
wb_api_ybar = ttk.Scrollbar(wb_api_table_frame, orient="vertical", command=wb_api_tree.yview)
wb_api_xbar = ttk.Scrollbar(wb_api_table_frame, orient="horizontal", command=wb_api_tree.xview)
wb_api_tree.configure(yscrollcommand=wb_api_ybar.set, xscrollcommand=wb_api_xbar.set)
wb_api_tree.pack(side="left", fill="both", expand=True)
wb_api_ybar.pack(side="right", fill="y")
wb_api_xbar.pack(side="bottom", fill="x")
wb_api_tree.bind("<Double-1>", wb_api_edit_selected_title)


wb_api_blocked_table_frame = tk.Frame(wb_api_frame, bg=PANEL)
wb_api_blocked_cols = ("nmID", "vendorCode", "title", "brand", "reason", "photo")
wb_api_blocked_tree = ttk.Treeview(
    wb_api_blocked_table_frame,
    columns=wb_api_blocked_cols,
    show="headings",
    selectmode="extended",
    height=14,
)
for col, heading, width in (
    ("nmID", "nmID WB", 95),
    ("vendorCode", "Артикул продавца", 155),
    ("title", "Название товара", 260),
    ("brand", "Бренд", 130),
    ("reason", "Причина блокировки", 520),
    ("photo", "Фото", 100),
):
    wb_api_blocked_tree.heading(col, text=heading)
    wb_api_blocked_tree.column(
        col, width=width, minwidth=70,
        anchor="w", stretch=(col == "reason"),
    )
wb_api_blocked_ybar = ttk.Scrollbar(
    wb_api_blocked_table_frame, orient="vertical", command=wb_api_blocked_tree.yview
)
wb_api_blocked_xbar = ttk.Scrollbar(
    wb_api_blocked_table_frame, orient="horizontal", command=wb_api_blocked_tree.xview
)
wb_api_blocked_tree.configure(
    yscrollcommand=wb_api_blocked_ybar.set,
    xscrollcommand=wb_api_blocked_xbar.set,
)
wb_api_blocked_tree.pack(side="left", fill="both", expand=True)
wb_api_blocked_ybar.pack(side="right", fill="y")
wb_api_blocked_xbar.pack(side="bottom", fill="x")
wb_api_blocked_tree.bind("<Double-1>", _wb_api_blocked_open_photo)
wb_api_blocked_table_frame.pack_forget()



# ===== PRINT STUDIO ORDERS: private Cloudflare API =====
PRINT_API_SERVICE = "WB_Loader_PrintStudio"
PRINT_API_URL_KEY = "api_url"
PRINT_API_KEY_KEY = "api_key"
print_api_url_var = tk.StringVar(value="")
print_api_key_var = tk.StringVar(value="")
print_api_status_var = tk.StringVar(value="URL — корень Worker без /health. API-ключ — значение WB_LOADER_API_KEY из Cloudflare.")
print_orders_cache = {}

def _print_api_credentials():
    kr = _telegram_keyring()
    return (kr.get_password(PRINT_API_SERVICE, PRINT_API_URL_KEY) or "",
            kr.get_password(PRINT_API_SERVICE, PRINT_API_KEY_KEY) or "")

def print_api_save():
    url = print_api_url_var.get().strip().rstrip("/")
    # Пользователь мог вставить проверочный адрес /health — API нужен корень Worker.
    if url.endswith("/health"):
        url = url[:-7].rstrip("/")
    key = print_api_key_var.get().strip()
    if not url.startswith("https://") or not key:
        messagebox.showwarning("Заказы типографии", "Укажи HTTPS URL Worker и API-ключ.", parent=orders_frame); return
    try:
        kr = _telegram_keyring(); kr.set_password(PRINT_API_SERVICE, PRINT_API_URL_KEY, url); kr.set_password(PRINT_API_SERVICE, PRINT_API_KEY_KEY, key)
        print_api_key_var.set(""); print_api_status_var.set("Настройки сохранены в Windows Credential Manager")
        log("Заказы типографии: параметры API сохранены безопасно.")
    except Exception as e: messagebox.showerror("Заказы типографии", str(e), parent=orders_frame)

def _print_api_request(path, method="GET", payload=None):
    import urllib.request
    import urllib.error
    url,key=_print_api_credentials()
    if not url or not key: raise RuntimeError("Сначала сохрани URL Worker и API-ключ. В поле URL укажи только адрес до .workers.dev, без /health.")
    url = url.rstrip("/")
    if url.endswith("/health"):
        url = url[:-7].rstrip("/")
    data=json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
    req=urllib.request.Request(url+path,data=data,headers={"Authorization":"Bearer "+key,"Accept":"application/json","Content-Type":"application/json","User-Agent":"WB-Loader-PrintStudio/1.0"},method=method)
    try:
        with urllib.request.urlopen(req,timeout=25) as resp:
            raw=resp.read().decode("utf-8-sig", errors="replace")
            return json.loads(raw) if raw.strip() else {}
    except urllib.error.HTTPError as exc:
        detail=exc.read().decode("utf-8", errors="replace")[:1200]
        if exc.code == 403 and ("browser_signature_banned" in detail or '"error_code":1010' in detail or "Error 1010" in detail):
            raise RuntimeError("Cloudflare Error 1010: запрос заблокирован правилом безопасности по сигнатуре клиента (User-Agent). Это НЕ ошибка API-ключа и НЕ ответ Worker. Владелец Cloudflare должен проверить Security/WAF/Custom Rules для workers.dev; не меняй ключ и не повторяй запрос многократно. Подробности: " + detail) from exc
        if exc.code in (401,403):
            raise RuntimeError(f"HTTP {exc.code}: Worker отклонил авторизацию или запрос заблокирован до Worker. Проверь WB_LOADER_API_KEY и настройки Cloudflare. Ответ: {detail}") from exc
        raise RuntimeError(f"HTTP {exc.code}: {detail}") from exc

# ===== Print Studio: preview image files from Telegram =====
def _telegram_saved_token_only():
    try:
        token, _chat = _telegram_saved_values()
        return token or ""
    except Exception:
        return ""


def _tg_get_file_bytes(token, file_id):
    import urllib.request, urllib.parse
    if not token or not file_id:
        raise RuntimeError("Нет токена бота или file_id.")
    with urllib.request.urlopen(
        f"https://api.telegram.org/bot{token}/getFile?file_id=" + urllib.parse.quote(str(file_id)),
        timeout=25,
    ) as resp:
        data = json.loads(resp.read().decode("utf-8", errors="replace"))
    if not data.get("ok") or not data.get("result", {}).get("file_path"):
        raise RuntimeError("Telegram не вернул file_path для файла.")
    file_path = data["result"]["file_path"]
    with urllib.request.urlopen(f"https://api.telegram.org/file/bot{token}/{file_path}", timeout=40) as resp:
        return resp.read()


def _is_probably_image_file(meta):
    ft = (meta.get("file_type") or "").lower()
    fn = (meta.get("file_name") or "").lower()
    if ft.startswith("image/"):
        return True
    return any(fn.endswith(ext) for ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"))


def _show_full_preview_window(title, image_bytes):
    try:
        from PIL import Image, ImageTk
        import io
        img = Image.open(io.BytesIO(image_bytes))
    except Exception as exc:
        messagebox.showerror("Предпросмотр", f"Не удалось открыть изображение: {exc}")
        return
    win = tk.Toplevel(root)
    win.title(title)
    win.geometry("950x820")
    win.configure(bg=PANEL)
    top = tk.Frame(win, bg=PANEL)
    top.pack(fill="x", padx=10, pady=8)
    tk.Label(top, text=title, bg=PANEL, fg=WHITE, anchor="w").pack(side="left")
    canvas = tk.Canvas(win, bg=PANEL_3, highlightthickness=0)
    ysb = tk.Scrollbar(win, orient="vertical", command=canvas.yview)
    xsb = tk.Scrollbar(win, orient="horizontal", command=canvas.xview)
    canvas.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
    ysb.pack(side="right", fill="y")
    xsb.pack(side="bottom", fill="x")
    canvas.pack(side="left", fill="both", expand=True, padx=10, pady=(0,10))
    max_w, max_h = 2200, 2200
    if img.width > max_w or img.height > max_h:
        img.thumbnail((max_w, max_h))
    photo = ImageTk.PhotoImage(img)
    canvas.image = photo
    canvas.create_image(10, 10, image=photo, anchor="nw")
    canvas.config(scrollregion=(0, 0, photo.width()+20, photo.height()+20))



def _safe_download_name(name, fallback="image"):
    import re
    name = str(name or fallback).replace("\\", "_").replace("/", "_")
    name = re.sub(r'[<>:"|?*\\x00-\\x1f]', "_", name).strip(" .")
    return name or fallback


def _save_original_image(path, raw):
    with open(path, "wb") as stream:
        stream.write(raw)


def _populate_print_previews(parent, files):
    token = _telegram_saved_token_only()
    note = tk.Label(parent, text="", bg=PANEL, fg=GRAY, justify="left", anchor="w", wraplength=300)
    note.pack(fill="x", pady=(0,8))
    save_all_btn = tk.Button(
        parent, text="СКАЧАТЬ ВСЕ ОРИГИНАЛЫ", state="disabled",
        padx=10, pady=7, command=lambda: None
    )
    save_all_btn.pack(fill="x", pady=(0,8))
    canvas = tk.Canvas(parent, bg=PANEL, highlightthickness=0)
    scroll = tk.Scrollbar(parent, orient="vertical", command=canvas.yview)
    wrap = tk.Frame(canvas, bg=PANEL)
    wrap.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0,0), window=wrap, anchor="nw")
    canvas.configure(yscrollcommand=scroll.set)
    canvas.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    image_files = [f for f in files if _is_probably_image_file(f) and f.get("telegram_file_id")]
    if not image_files:
        note.config(text="В заказе нет изображений для предпросмотра.")
        return
    if not token:
        note.config(text="Для показа изображений нужен сохранённый токен Telegram-бота в разделе «Бот Telegram».\nСейчас показываются только имена файлов и file_id.")
        return
    note.config(text="Загружаю изображения из Telegram…")
    preview_refs = []
    def worker():
        try:
            from PIL import Image
            import io
            prepared = []
            for meta in image_files:
                try:
                    raw = _tg_get_file_bytes(token, meta.get("telegram_file_id"))
                    img = Image.open(io.BytesIO(raw))
                    thumb = img.copy()
                    thumb.thumbnail((260, 260))
                    prepared.append((meta, raw, thumb, None))
                except Exception as e:
                    prepared.append((meta, None, None, str(e)))
            err = None
        except Exception as e:
            prepared = []
            err = str(e)
        def finish():
            # The order-details window may be closed while Telegram files are
            # downloading in the background. In that case its Tk widgets have
            # already been destroyed; ignore the late callback safely.
            try:
                if not parent.winfo_exists() or not note.winfo_exists():
                    return
            except tk.TclError:
                return
            if err:
                note.config(text="Ошибка загрузки предпросмотра: " + err)
                return
            note.config(text=f"Изображений: {len(image_files)}. Нажми на превью, чтобы открыть крупно.")
            from PIL import ImageTk
            for meta, raw, thumb, ferr in prepared:
                card = tk.Frame(wrap, bg=PANEL_3, bd=1, relief="flat")
                card.pack(fill="x", pady=6)
                tk.Label(card, text=meta.get("file_name") or "Изображение", bg=PANEL_3, fg=WHITE, anchor="w", justify="left").pack(fill="x", padx=8, pady=(8,4))
                if ferr:
                    tk.Label(card, text="Не удалось загрузить: " + ferr, bg=PANEL_3, fg="#ff8c8c", justify="left", wraplength=280).pack(fill="x", padx=8, pady=(0,8))
                    continue
                photo = ImageTk.PhotoImage(thumb)
                preview_refs.append(photo)
                img_label = tk.Label(card, image=photo, bg=PANEL_3, cursor="hand2")
                img_label.pack(padx=8, pady=(0,6))
                tk.Label(card, text=f"{thumb.width}×{thumb.height} превью · оригинал сохраняется без сжатия", bg=PANEL_3, fg=GRAY).pack(anchor="w", padx=8, pady=(0,6))
                img_label.bind("<Button-1>", lambda e, title=(meta.get("file_name") or "Изображение"), blob=raw: _show_full_preview_window(title, blob))
                def save_one(blob=raw, filename=(meta.get("file_name") or "image")):
                    target = filedialog.asksaveasfilename(
                        parent=parent.winfo_toplevel(),
                        title="Сохранить оригинал изображения",
                        initialfile=_safe_download_name(filename),
                        defaultextension=Path(filename).suffix or ".png",
                        filetypes=[("Все файлы", "*.*")]
                    )
                    if not target:
                        return
                    try:
                        _save_original_image(target, blob)
                        messagebox.showinfo("Сохранение", f"Оригинал сохранён без изменения качества:\\n{target}", parent=parent.winfo_toplevel())
                    except Exception as exc:
                        messagebox.showerror("Сохранение", f"Не удалось сохранить файл: {exc}", parent=parent.winfo_toplevel())
                tk.Button(card, text="СОХРАНИТЬ ОРИГИНАЛ", command=save_one, padx=8, pady=5).pack(fill="x", padx=8, pady=(0,8))

            def save_all_originals():
                folder = filedialog.askdirectory(parent=parent.winfo_toplevel(), title="Выбери папку для оригиналов заказа")
                if not folder:
                    return
                saved, errors = 0, []
                for meta, raw, _thumb, ferr in prepared:
                    if ferr or raw is None:
                        errors.append((meta.get("file_name") or "Файл", ferr or "нет данных"))
                        continue
                    filename = _safe_download_name(meta.get("file_name") or "image")
                    target = os.path.join(folder, filename)
                    stem, ext = os.path.splitext(target)
                    counter = 2
                    while os.path.exists(target):
                        target = f"{stem}_{counter}{ext}"
                        counter += 1
                    try:
                        _save_original_image(target, raw)
                        saved += 1
                    except Exception as exc:
                        errors.append((filename, str(exc)))
                msg = f"Сохранено оригиналов: {saved}"
                if errors:
                    msg += "\\nОшибки: " + "; ".join(f"{name}: {err}" for name, err in errors[:5])
                messagebox.showinfo("Сохранение файлов заказа", msg, parent=parent.winfo_toplevel())
            save_all_btn.configure(state="normal", command=save_all_originals)
            parent._preview_refs = preview_refs
        root.after(0, finish)
    threading.Thread(target=worker, daemon=True).start()


def _print_order_is_pickup_point(order):
    """True only when delivery is configured to a pickup point (ПВЗ), not courier address."""
    notes = str(order.get("notes") or "")
    lines = [x.strip() for x in notes.splitlines() if x.strip()]
    service = next((x.split(":", 1)[1].strip().lower() for x in lines if x.lower().startswith("доставка:")), "")
    address = next((x.split(":", 1)[1].strip().lower() for x in lines
                    if x.lower().startswith(("адрес / пвз:", "пункт выдачи:", "пвз:"))), "")
    method = next((x.split(":", 1)[1].strip().lower() for x in lines if x.lower().startswith("получение:")), "")
    if "самовывоз" in method:
        return False
    # Explicit PVZ markers are preferred; common service + named/numbered pickup location is fallback.
    return bool(address and ("пвз" in address or "пункт выдачи" in address or
                             "пункт самовывоза" in address or "пвз" in service))


def _print_order_context_status(order):
    payment = str(order.get("payment_status") or "")
    if payment == "Оплата подтверждена":
        return "🟢 Оплата подтверждена"
    if payment == "На проверке":
        return "🟠 Чек на проверке"
    if payment == "Отклонён":
        return "🔴 Чек отклонён"
    return ""


def _print_order_delete_from_menu(oid):
    if not messagebox.askyesno("Удаление заказа", f"Удалить заказ №{oid}?\\n\\nДействие необратимо.", parent=orders_frame):
        return
    def worker():
        try:
            result = _print_api_request("/api/wb-loader/orders/" + str(oid), "DELETE")
            error = None
        except Exception as exc:
            result, error = None, str(exc)
        def done():
            if error:
                messagebox.showerror("Удаление заказа", error, parent=orders_frame)
            else:
                messagebox.showinfo("Удаление заказа", f"Заказ №{oid} удалён.", parent=orders_frame)
                print_orders_refresh()
        root.after(0, done)
    threading.Thread(target=worker, daemon=True).start()


def _print_order_check_receipt(oid):
    """Fetch the receipt file_id through the authenticated Worker API and open it locally."""
    def worker():
        try:
            detail = _print_api_request("/api/wb-loader/orders/" + str(oid))
            payment = detail.get("payment") or {}
            file_id = str(payment.get("receipt_file_id") or "").strip()
            if not file_id:
                raise RuntimeError("Для этого заказа чек ещё не прикреплён.")
            token, _chat = _telegram_saved_values()
            if not token:
                raise RuntimeError("Сначала сохрани токен Telegram-бота в разделе «Бот Telegram».")
            import urllib.request
            import urllib.parse
            import tempfile
            api_url = "https://api.telegram.org/bot" + token + "/getFile?file_id=" + urllib.parse.quote(file_id)
            with urllib.request.urlopen(api_url, timeout=25) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not payload.get("ok") or not payload.get("result", {}).get("file_path"):
                raise RuntimeError("Telegram не смог получить файл чека: " + str(payload)[:400])
            file_path = payload["result"]["file_path"]
            download_url = "https://api.telegram.org/file/bot" + token + "/" + file_path
            suffix = Path(file_path).suffix or ".jpg"
            local_path = Path(tempfile.gettempdir()) / f"WB_Loader_receipt_order_{oid}{suffix}"
            with urllib.request.urlopen(download_url, timeout=45) as response:
                local_path.write_bytes(response.read())
            error = None
        except Exception as exc:
            local_path, error = None, str(exc)
        def done():
            if error:
                messagebox.showwarning("Проверка чека", error, parent=orders_frame)
            else:
                try:
                    if os.name == "nt":
                        os.startfile(str(local_path))
                    else:
                        import webbrowser
                        webbrowser.open(local_path.as_uri())
                    print_api_status_var.set(f"Открыт чек заказа №{oid}")
                except Exception as exc:
                    messagebox.showerror("Проверка чека", str(exc), parent=orders_frame)
        root.after(0, done)
    threading.Thread(target=worker, daemon=True).start()


def _print_order_set_ready_for_pvz(oid):
    if not messagebox.askyesno(
        "Статус заказа",
        f"Установить для заказа №{oid} статус «Товар готов — скоро отправка»?",
        parent=orders_frame
    ):
        return
    def worker():
        try:
            _print_api_request("/api/wb-loader/orders/" + str(oid) + "/status", "PATCH",
                               {"status": "Товар готов — скоро отправка"})
            error = None
        except Exception as exc:
            error = str(exc)
        def done():
            if error:
                messagebox.showerror("Статус заказа", error, parent=orders_frame)
            else:
                print_api_status_var.set(f"Заказ №{oid}: товар готов, скоро отправка")
                print_orders_refresh()
        root.after(0, done)
    threading.Thread(target=worker, daemon=True).start()


def print_order_context_menu(event):
    row_id = print_orders_tree.identify_row(event.y)
    if not row_id:
        return "break"
    print_orders_tree.selection_set(row_id)
    order = print_orders_cache.get(str(row_id), {})
    menu = tk.Menu(print_orders_tree, tearoff=0)
    if _print_order_is_pickup_point(order):
        menu.add_command(label="📦 Товар готов — скоро отправка",
                         command=lambda oid=row_id: _print_order_set_ready_for_pvz(oid))
    else:
        menu.add_command(label="📦 Товар готов — скоро отправка (только для ПВЗ)", state="disabled")
    menu.add_command(label="🔎 Проверить чек",
                     command=lambda oid=row_id: _print_order_check_receipt(oid))
    menu.add_separator()
    menu.add_command(label="🗑 Удалить заказ",
                     command=lambda oid=row_id: _print_order_delete_from_menu(oid))
    menu.tk_popup(event.x_root, event.y_root)
    return "break"


def print_orders_refresh():
    print_api_status_var.set("Загружаю заказы…")
    def worker():
        try: result=_print_api_request("/api/wb-loader/orders?limit=150"); error=None
        except Exception as e: result=None; error=str(e)
        def finish():
            for item in print_orders_tree.get_children(): print_orders_tree.delete(item)
            if error: print_api_status_var.set("Ошибка: "+error); log("Заказы типографии: "+error); return
            print_orders_cache.clear()
            for row in result.get("orders",[]):
                oid=str(row.get("id")); print_orders_cache[oid]=row
                status = str(row.get("status") or "Новый")
                # Цвет показывает именно состояние оплаты: оранжевый — чек ожидает проверки,
                # зелёный — оплата подтверждена. Статус изготовления остаётся отдельной колонкой.
                payment_status = str(row.get("payment_status") or "Ожидает чек")
                if payment_status == "Оплата подтверждена":
                    signal, payment_label, row_tag = "🟢", "Оплачен и подтверждён", "payment_confirmed"
                elif payment_status == "На проверке":
                    signal, payment_label, row_tag = "🟠", "Оплачен · чек на проверке", "payment_pending"
                elif payment_status == "Отклонён":
                    signal, payment_label, row_tag = "🔴", "Чек отклонён", "payment_rejected"
                else:
                    signal, payment_label, row_tag = "⚪", "Ожидает оплаты", ""
                print_orders_tree.insert(
                    "", "end", iid=oid, text="№" + oid,
                    values=(
                        signal,
                        row.get("created_at", ""),
                        row.get("customer_name") or row.get("username") or "—",
                        row.get("phone") or "—",
                        row.get("quantity", 0),
                        row.get("total_price") if row.get("total_price") is not None else "—",
                        status,
                        payment_label,
                    ),
                    tags=((row_tag,) if row_tag else ()),
                )
            print_api_status_var.set("Заказов загружено: "+str(len(result.get("orders",[]))))
        root.after(0,finish)
    threading.Thread(target=worker,daemon=True).start()

def print_order_open(event=None):
    sel=print_orders_tree.selection()
    if not sel:return
    oid=sel[0]; print_api_status_var.set("Открываю заказ №"+oid+"…")
    def worker():
        try: result=_print_api_request("/api/wb-loader/orders/"+oid); error=None
        except Exception as e: result=None; error=str(e)
        def finish():
            if error: messagebox.showerror("Заказ",error,parent=orders_frame); return
            o=result["order"]
            order_notes = str(o.get("notes") or "")
            note_lines = [line.strip() for line in order_notes.splitlines() if line.strip()]
            delivery_service = next((line.split(":", 1)[1].strip() for line in note_lines if line.lower().startswith("доставка:")), "")
            delivery_address = next((line.split(":", 1)[1].strip() for line in note_lines if line.lower().startswith(("адрес / пвз:", "адрес:", "пункт выдачи:"))), "")
            delivery_method = next((line.split(":", 1)[1].strip() for line in note_lines if line.lower().startswith("получение:")), "")
            comment_lines = [line for line in note_lines if not line.lower().startswith(("доставка:", "адрес / пвз:", "адрес:", "пункт выдачи:", "получение:"))]
            lines=[f"Заказ №{oid}",f"Клиент: {o.get('customer_name') or '—'}",f"Контакт: {o.get('phone') or '—'}",f"Статус: {o.get('status')}",f"Итого: {o.get('total_price') if o.get('total_price') is not None else 'не рассчитано'} ₽","", "ДОСТАВКА И ПОЛУЧЕНИЕ:",f"Способ: {delivery_service or delivery_method or 'ожидает выбора'}",f"Адрес / ПВЗ: {delivery_address or ('не требуется (самовывоз)' if delivery_method == 'Самовывоз' else 'ожидает ответа клиента')}"]
            if comment_lines:
                lines += ["", "КОММЕНТАРИЙ / ДОПОЛНИТЕЛЬНЫЕ УСЛОВИЯ:", *comment_lines]
            lines += ["", "ПОЗИЦИИ:"]
            for x in result.get("items",[]): lines += [f"\n{x.get('item_no')}. {x.get('product')} · {x.get('color')} · {x.get('size')}",f"   {x.get('width')}×{x.get('height')} см · {x.get('quantity')} шт.",f"   Место: {x.get('placement') or '—'} · Цена: {x.get('unit_price') if x.get('unit_price') is not None else '—'} ₽",f"   Файл: {x.get('file_name') or '—'}"]
            lines += ["", "ФАЙЛЫ:"]
            for f in result.get("files",[]): lines.append(f"{f.get('file_name') or 'Файл'} · {f.get('file_type') or ''} · Telegram file_id: {f.get('telegram_file_id','—')}")
            lines += ["", "ИСТОРИЯ:"]
            for h in result.get("history",[]): lines.append(f"{h.get('created_at')} · {h.get('action')}: {h.get('old_value','')} → {h.get('new_value','')}")
            win=tk.Toplevel(root); win.title("Заказ №"+oid); win.geometry("1180x760"); win.configure(bg=PANEL)
            body = tk.PanedWindow(win, orient="horizontal", sashwidth=6, bg=PANEL)
            body.pack(fill="both", expand=True, padx=12, pady=12)
            left = tk.Frame(body, bg=PANEL)
            right = tk.Frame(body, bg=PANEL)
            body.add(left, minsize=420)
            body.add(right, minsize=280)
            txt=tk.Text(left,wrap="word",bg=PANEL_3,fg=WHITE,insertbackground=WHITE,relief="flat",font=("Segoe UI",10))
            txt.pack(fill="both",expand=True)
            txt.insert("1.0","\n".join(lines)); txt.configure(state="disabled")
            tk.Label(right, text="ПРЕДПРОСМОТР ФАЙЛОВ", bg=PANEL, fg=WHITE, font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", pady=(0,8))
            preview_box = tk.Frame(right, bg=PANEL)
            preview_box.pack(fill="both", expand=True)
            _populate_print_previews(preview_box, result.get("files", []))
            editbox=tk.LabelFrame(win,text="ДАННЫЕ КЛИЕНТА",bg=PANEL,fg=WHITE,labelanchor="nw")
            editbox.pack(fill="x",padx=12,pady=(0,8))
            tk.Label(editbox,text="Имя:",bg=PANEL,fg=WHITE).grid(row=0,column=0,sticky="w",padx=8,pady=5)
            customer_var=tk.StringVar(value=o.get("customer_name") or "")
            customer_entry=tk.Entry(editbox,textvariable=customer_var,bg=PANEL_3,fg=WHITE,insertbackground=WHITE,relief="flat")
            customer_entry.grid(row=0,column=1,sticky="ew",padx=8,pady=5)
            tk.Label(editbox,text="Контакт:",bg=PANEL,fg=WHITE).grid(row=0,column=2,sticky="w",padx=8,pady=5)
            phone_var=tk.StringVar(value=o.get("phone") or "")
            phone_entry=tk.Entry(editbox,textvariable=phone_var,bg=PANEL_3,fg=WHITE,insertbackground=WHITE,relief="flat")
            phone_entry.grid(row=0,column=3,sticky="ew",padx=8,pady=5)
            editbox.columnconfigure(1,weight=1); editbox.columnconfigure(3,weight=1)
            bar=tk.Frame(win,bg=PANEL);bar.pack(fill="x",padx=12,pady=(0,12))
            sv=tk.StringVar(value=o.get("status","Новый"))
            status_values=["Не оформлен","Новый","Принят","В работе","Готов","Товар готов — скоро отправка","Выдан","Отменён","Ожидает подтверждения клиента","Ожидает адрес доставки","Ожидает выбора доставки"]
            ttk.Combobox(bar,textvariable=sv,state="readonly",values=status_values,width=30).pack(side="left",padx=(0,8))
            def save_status():
                status=sv.get()
                def update():
                    try: _print_api_request("/api/wb-loader/orders/"+oid+"/status","PATCH",{"status":status}); err=None
                    except Exception as e: err=str(e)
                    def done():
                        if err: messagebox.showerror("Статус",err,parent=win)
                        else: messagebox.showinfo("Статус","Статус обновлён. Клиенту отправлено уведомление.",parent=win);win.destroy();print_orders_refresh()
                    root.after(0,done)
                threading.Thread(target=update,daemon=True).start()
            tk.Button(bar,text="СОХРАНИТЬ СТАТУС",command=save_status,padx=12,pady=7).pack(side="left",padx=(0,8))
            def save_customer():
                payload={"customer_name":customer_var.get().strip(),"phone":phone_var.get().strip()}
                def update_customer():
                    try: _print_api_request("/api/wb-loader/orders/"+oid+"/details","PATCH",payload); err=None
                    except Exception as e: err=str(e)
                    def done_customer():
                        if err: messagebox.showerror("Данные клиента",err,parent=win)
                        else: messagebox.showinfo("Данные клиента","Данные клиента обновлены.",parent=win); print_orders_refresh()
                    root.after(0,done_customer)
                threading.Thread(target=update_customer,daemon=True).start()
            tk.Button(bar,text="СОХРАНИТЬ ДАННЫЕ",command=save_customer,padx=12,pady=7).pack(side="left",padx=(0,8))
            def delete_order():
                if not messagebox.askyesno("Удаление заказа",f"Удалить заказ №{oid}?\n\nБудут удалены заказ, позиции и история из D1. Worker попробует удалить зарегистрированные сообщения с файлами из админского Telegram-чата.\n\nВажно: Telegram не позволяет физически удалить облачный файл по file_id; старые сообщения, не зарегистрированные системой, автоматически найти нельзя. Действие необратимо.",parent=win): return
                def delete_worker():
                    try:
                        delete_result = _print_api_request("/api/wb-loader/orders/"+oid,"DELETE")
                        err=None
                    except Exception as e:
                        delete_result=None
                        err=str(e)
                    def delete_done():
                        if err:
                            messagebox.showerror("Удаление заказа",err,parent=win)
                        else:
                            stats = delete_result if isinstance(delete_result, dict) else {}
                            msg = f"Заказ №{oid} удалён из D1.\\nСообщений Telegram удалено: {stats.get('telegram_messages_deleted', 0)}."
                            if stats.get("telegram_messages_failed"):
                                msg += f"\\nНе удалось удалить сообщений: {stats.get('telegram_messages_failed')} (ограничения Telegram или права бота)."
                            msg += "\\nФизическое удаление файлов из облака Telegram через Bot API невозможно."
                            messagebox.showinfo("Удаление заказа",msg,parent=win)
                            win.destroy()
                            print_orders_refresh()
                    root.after(0,delete_done)
                threading.Thread(target=delete_worker,daemon=True).start()
            tk.Button(bar,text="УДАЛИТЬ ЗАКАЗ",command=delete_order,bg="#8f2525",fg="white",activebackground="#b83232",activeforeground="white",relief="flat",padx=12,pady=7).pack(side="right")
            print_api_status_var.set("Открыт заказ №"+oid)
        root.after(0,finish)
    threading.Thread(target=worker,daemon=True).start()

tk.Label(orders_frame,text="ЗАКАЗЫ ТИПОГРАФИИ · Cloudflare D1",bg=PANEL,fg=WHITE,font=("Segoe UI",12,"bold")).pack(anchor="w",pady=(18,8))
print_cfg=tk.Frame(orders_frame,bg=PANEL);print_cfg.pack(fill="x",pady=(0,10))
tk.Label(print_cfg,text="URL Worker (без /health):",bg=PANEL,fg=WHITE).grid(row=0,column=0,sticky="w")
print_api_url_entry=tk.Entry(print_cfg,textvariable=print_api_url_var,bg=PANEL_3,fg=WHITE,insertbackground=WHITE,relief="flat",width=65)
print_api_url_entry.grid(row=0,column=1,sticky="ew",padx=8,pady=3)
tk.Label(print_cfg,text="API-ключ:",bg=PANEL,fg=WHITE).grid(row=1,column=0,sticky="w")
print_api_key_entry=tk.Entry(print_cfg,textvariable=print_api_key_var,show="•",bg=PANEL_3,fg=WHITE,insertbackground=WHITE,relief="flat",width=65)
print_api_key_entry.grid(row=1,column=1,sticky="ew",padx=8,pady=3)
tk.Button(print_cfg,text="ВСТАВИТЬ",command=lambda: _print_api_paste(entry=print_api_url_entry),bg=PANEL_3,fg=WHITE,relief="flat",padx=10).grid(row=0,column=2,padx=(0,4),pady=3)
tk.Button(print_cfg,text="ВСТАВИТЬ",command=lambda: _print_api_paste(entry=print_api_key_entry),bg=PANEL_3,fg=WHITE,relief="flat",padx=10).grid(row=1,column=2,padx=(0,4),pady=3)
print_cfg.columnconfigure(1,weight=1)

# Dedicated clipboard support for Print Studio connection fields.
# Direct widget bindings avoid conflicts with application-wide/custom bindings.
def _print_api_paste(event=None, entry=None):
    widget = entry or getattr(event, "widget", None)
    if widget is None:
        return "break"
    try:
        value = root.clipboard_get()
        widget.focus_set()
        try:
            widget.delete("sel.first", "sel.last")
        except Exception:
            pass
        widget.insert("insert", value)
        return "break"
    except Exception as exc:
        print_api_status_var.set("Не удалось прочитать буфер обмена: " + str(exc))
        return "break"

def _print_api_copy(event=None):
    widget = getattr(event, "widget", None)
    if widget is None:
        return "break"
    try:
        value = widget.get()[widget.index("sel.first"):widget.index("sel.last")]
        root.clipboard_clear(); root.clipboard_append(value); root.update()
    except Exception:
        pass
    return "break"

def _print_api_cut(event=None):
    widget = getattr(event, "widget", None)
    if widget is not None:
        _print_api_copy(event)
        try: widget.delete("sel.first", "sel.last")
        except Exception: pass
    return "break"

def _print_api_select_all(event=None):
    widget = getattr(event, "widget", None)
    if widget is not None:
        widget.selection_range(0, "end"); widget.icursor("end")
    return "break"

for _print_entry in (print_api_url_entry, print_api_key_entry):
    _print_entry.bind("<Control-v>", lambda e: _print_api_paste(e), add="+")
    _print_entry.bind("<Control-V>", lambda e: _print_api_paste(e), add="+")
    _print_entry.bind("<Shift-Insert>", lambda e: _print_api_paste(e), add="+")
    _print_entry.bind("<Control-c>", _print_api_copy, add="+")
    _print_entry.bind("<Control-C>", _print_api_copy, add="+")
    _print_entry.bind("<Control-x>", _print_api_cut, add="+")
    _print_entry.bind("<Control-X>", _print_api_cut, add="+")
    _print_entry.bind("<Control-a>", _print_api_select_all, add="+")
    _print_entry.bind("<Control-A>", _print_api_select_all, add="+")
    _print_entry.bind("<Button-3>", lambda e: _print_api_context_menu(e), add="+")

def _print_api_context_menu(event):
    widget = event.widget
    menu = tk.Menu(widget, tearoff=0)
    menu.add_command(label="Вырезать", command=lambda: _print_api_cut(type("E", (), {"widget": widget})()))
    menu.add_command(label="Копировать", command=lambda: _print_api_copy(type("E", (), {"widget": widget})()))
    menu.add_command(label="Вставить", command=lambda: _print_api_paste(entry=widget))
    menu.add_separator()
    menu.add_command(label="Выделить всё", command=lambda: _print_api_select_all(type("E", (), {"widget": widget})()))
    menu.tk_popup(event.x_root, event.y_root)
    return "break"
print_btns=tk.Frame(orders_frame,bg=PANEL);print_btns.pack(fill="x",pady=5)
tk.Button(print_btns,text="СОХРАНИТЬ ПОДКЛЮЧЕНИЕ",command=print_api_save).pack(side="left",padx=(0,8))
tk.Button(print_btns,text="ОБНОВИТЬ ЗАКАЗЫ",command=print_orders_refresh).pack(side="left")
tk.Label(orders_frame,textvariable=print_api_status_var,bg=PANEL,fg=GREEN,anchor="w").pack(fill="x",pady=6)
cols=("signal","date","customer","phone","qty","total","status","payment")
print_orders_tree=ttk.Treeview(orders_frame,columns=cols,show="tree headings",height=18)
print_orders_tree.tag_configure("payment_pending", background="#4A351B", foreground="#FFE0A3")
print_orders_tree.tag_configure("payment_confirmed", background="#173D2B", foreground="#B8F5CD")
print_orders_tree.tag_configure("payment_rejected", background="#4A2020", foreground="#FFC4C4")
print_orders_tree.heading("#0",text="№");print_orders_tree.column("#0",width=65,stretch=False,anchor="center")
for col,title,width in [
    ("signal","",38),
    ("date","Дата",145),
    ("customer","Клиент",150),
    ("phone","Контакт",140),
    ("qty","Кол-во",65),
    ("total","Сумма ₽",85),
    ("status","Статус заказа",220),
    ("payment","Оплата",190),
]:
    print_orders_tree.heading(col,text=title)
    print_orders_tree.column(col,width=width,stretch=(col in ("customer","status")),anchor=("center" if col in ("signal","qty","total") else "w"))
# Строки остаются в обычном нейтральном оформлении — цвет показывает только кружок.
print_orders_tree.pack(fill="both",expand=True,pady=8)
print_orders_tree.bind("<Double-1>",print_order_open)
print_orders_tree.bind("<Button-3>",print_order_context_menu)
try:
    _pu,_pk=_print_api_credentials()
    if _pu: print_api_url_var.set(_pu)
    if _pk: print_api_status_var.set("Подключение сохранено · API-ключ хранится защищённо")
except Exception: pass

# Показываем блок заказов внутри единого раздела Telegram — Заказы.
orders_frame.pack(fill="both", expand=True, pady=(12, 0))

# ===== SIDEBAR NAVIGATION =====
def _add_nav(text, frame):
    btn = _nav_button(top_menu, text, lambda f=frame: open_section(f))
    btn.pack(fill="x", pady=2)
    return btn

_add_nav("⚙   Общие настройки", settings_frame)
_add_nav("⌂   Ручная поставка фото", upload_frame)
_add_nav("🖼   Сбор картинок · PDF", print_frame)
_add_nav("🧩   Сборка товаров", build_frame)
_add_nav("📦   Ручные остатки", stock_frame)
_add_nav("🎨   Создание тем", theme_frame)
_add_nav("🤖   Бот Telegram — заказы", telegram_frame)

# API-разделы собраны единым блоком в нижней части навигации.
tk.Label(
    top_menu, text="API И ИНТЕГРАЦИИ", bg=SIDEBAR, fg=GRAY_2,
    font=("Segoe UI", 8, "bold"), anchor="w"
).pack(fill="x", padx=16, pady=(14, 5))
_add_nav("💰   Цены и скидки · Excel", history_frame)
_add_nav("🔌   API · Честный ЗНАК", api_frame)
_add_nav("🔑   API WB — фото и значения", wb_api_frame)

# ===== LOG =====
# Отдельная прокручиваемая область журнала: вертикальная полоса показывает
# старые/новые записи, нижняя горизонтальная — длинные строки без обрезания.
log_viewport = tk.Frame(log_area, bg=LOG_BG)
log_viewport.pack(fill="both", expand=True, padx=1, pady=(0, 1))
log_viewport.grid_rowconfigure(0, weight=1)
log_viewport.grid_columnconfigure(0, weight=1)

log_box = tk.Text(
    log_viewport,
    width=45,
    height=12,
    wrap="none",
    bg=LOG_BG,
    fg="#BFD4FF",
    insertbackground=WHITE,
    bd=0,
    relief="flat",
    padx=12,
    pady=10,
    font=("Consolas", 9),
)
# Цвета строк журнала: ошибки — красные, успех — зелёные, обычные сообщения — голубые.
log_box.tag_configure("log_error", foreground="#FF5C68")
log_box.tag_configure("log_success", foreground="#48E08A")
log_box.tag_configure("log_info", foreground="#BFD4FF")

log_ybar = ttk.Scrollbar(log_viewport, orient="vertical", command=log_box.yview)
log_xbar = ttk.Scrollbar(log_viewport, orient="horizontal", command=log_box.xview)
log_box.configure(yscrollcommand=log_ybar.set, xscrollcommand=log_xbar.set)
log_box.grid(row=0, column=0, sticky="nsew")
log_ybar.grid(row=0, column=1, sticky="ns")
log_xbar.grid(row=1, column=0, sticky="ew")

# Панель копирования журнала: можно копировать выделение или весь лог целиком.
log_tools = tk.Frame(log_area, bg=LOG_BG)
log_tools.pack(fill="x", padx=4, pady=(3, 5))

def _wb_log_copy_text(value):
    """Copy Unicode text through Tk's clipboard and keep the owner alive."""
    text_value = str(value or "")
    if not text_value:
        text_value = "Журнал пуст."
    try:
        # Tk clipboard API is preferable here: the previous ctypes implementation
        # could truncate Win64 handles because Windows API prototypes were implicit.
        root.clipboard_clear()
        root.clipboard_append(text_value)
        root.update()  # flush clipboard ownership before returning
        try:
            status_label.configure(text="Текст скопирован. Теперь нажми Ctrl+V", fg="#48E08A")
        except Exception:
            pass
        return True
    except Exception as exc:
        try:
            status_label.configure(text="Не удалось скопировать: " + str(exc), fg="#FF5C68")
        except Exception:
            pass
        return False

def _wb_log_copy_selection(event=None):
    try:
        selected = log_box.get("sel.first", "sel.last")
    except Exception:
        selected = log_box.get("1.0", "end-1c")
    _wb_log_copy_text(selected)
    return "break"

def _wb_log_copy_all(event=None):
    _wb_log_copy_text(log_box.get("1.0", "end-1c"))
    return "break"

def _wb_log_select_all(event=None):
    log_box.tag_add("sel", "1.0", "end-1c")
    log_box.mark_set("insert", "end-1c")
    log_box.see("insert")
    return "break"

def _wb_log_ctrl_c_global(event=None):
    """Ctrl+C in the log copies selection; without selection copies whole log."""
    try:
        focused = root.focus_get()
        if focused is log_box:
            return _wb_log_copy_selection(event)
    except Exception:
        pass
    return None

# Явные кнопки — не нужно ловить фокус или помнить сочетания клавиш.
tk.Button(log_tools, text="КОПИРОВАТЬ ВЕСЬ ЛОГ", command=_wb_log_copy_all,
          bg=PURPLE, fg=WHITE, activebackground=PURPLE, activeforeground=WHITE,
          relief="flat", padx=12, pady=5, cursor="hand2").pack(side="left", padx=(2, 6))
tk.Button(log_tools, text="КОПИРОВАТЬ ВЫДЕЛЕННОЕ", command=_wb_log_copy_selection,
          bg=PANEL_2, fg=WHITE, activebackground=PANEL_3, activeforeground=WHITE,
          relief="flat", padx=12, pady=5, cursor="hand2").pack(side="left", padx=2)

log_box.configure(takefocus=True, cursor="xterm")
log_box.bind("<Control-c>", _wb_log_copy_selection, add="+")
log_box.bind("<Control-C>", _wb_log_copy_selection, add="+")
log_box.bind("<Control-Insert>", _wb_log_copy_selection, add="+")
log_box.bind("<Control-a>", _wb_log_select_all, add="+")
log_box.bind("<Control-A>", _wb_log_select_all, add="+")
root.bind_all("<Control-c>", _wb_log_ctrl_c_global, add="+")
root.bind_all("<Control-C>", _wb_log_ctrl_c_global, add="+")

# Контекстное меню журнала по правой кнопке мыши — привычный и надёжный способ.
_wb_log_context_menu = tk.Menu(log_box, tearoff=0)
_wb_log_context_menu.add_command(label="Копировать выделенное", command=_wb_log_copy_selection)
_wb_log_context_menu.add_command(label="Копировать весь журнал", command=_wb_log_copy_all)
_wb_log_context_menu.add_separator()
_wb_log_context_menu.add_command(label="Выделить всё", command=_wb_log_select_all)
def _wb_log_show_context_menu(event):
    try:
        # Если щёлкнули по выделению, сохраняем его; иначе копирование
        # выделенного пункта безопасно переключится на весь журнал.
        _wb_log_context_menu.tk_popup(event.x_root, event.y_root)
    finally:
        _wb_log_context_menu.grab_release()
    return "break"
log_box.bind("<Button-3>", _wb_log_show_context_menu, add="+")
log_box.bind("<Button-2>", _wb_log_show_context_menu, add="+")


# Колёсико мыши прокручивает журнал, Shift+колёсико — длинные строки.
def _wb_log_mousewheel(event):
    try:
        if getattr(event, "state", 0) & 0x0001:
            log_box.xview_scroll(-1 if event.delta > 0 else 1, "units")
        else:
            log_box.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"
    except Exception:
        return None

log_box.bind("<MouseWheel>", _wb_log_mousewheel, add="+")
log_box.bind("<Button-4>", lambda e: (log_box.yview_scroll(-3, "units"), "break"), add="+")
log_box.bind("<Button-5>", lambda e: (log_box.yview_scroll(3, "units"), "break"), add="+")


state_label = tk.Label(
    status_bar,
    text="Ожидание",
    bg=PANEL_2,
    fg=GRAY,
    anchor="w",
    padx=12,
    font=("Segoe UI", 8),
)
state_label.pack(fill="both", expand=True)

# ===== DASHBOARD LIVE HOOKS =====
# Оборачиваем существующие функции только для отображения статистики.
# Рабочая логика загрузчика остаётся прежней.
_dashboard_errors = 0
_dashboard_last_total = 0
_dashboard_last_done = 0
_dashboard_prefix_state = {"FU-": 0, "SHO-": 0, "SB-": 0, "WP-": 0}
_original_log = log
_original_update_progress_bar = update_progress_bar
_original_check_chrome_connection = check_chrome_connection


def _safe_ui(callback):
    try:
        if threading.current_thread() is threading.main_thread():
            callback()
        else:
            root.after(0, callback)
    except Exception:
        pass


def _set_prefix_progress(prefix, value, text=None):
    if prefix not in prefix_widgets:
        return
    value = max(0, min(100, int(value)))
    _dashboard_prefix_state[prefix] = value

    def apply():
        try:
            state, bar = prefix_widgets[prefix]
            bar.delete("all")
            width = max(1, bar.winfo_width() or 80)
            if value:
                bar.create_rectangle(0, 0, int(width * value / 100), 7, fill=PURPLE, outline="")
            if text is not None:
                state.config(text=text, fg=GREEN if value >= 100 else ("#C997FF" if value else GRAY))
        except Exception:
            pass
    _safe_ui(apply)


def _dashboard_progress(done, total):
    global _dashboard_last_done, _dashboard_last_total
    _dashboard_last_done = done
    _dashboard_last_total = total
    try:
        _original_update_progress_bar(done, total)
    except Exception:
        pass

    percent = int(done * 100 / total) if total else 0

    def apply():
        try:
            _draw_progress_ring(percent)
            progress_percent_label.config(text=f"{percent}%")
            remaining_label.config(text=f"Осталось: {max(0, total - done)}")
            kpi_total_value.config(text=str(total))
            kpi_done_value.config(text=str(done))
        except Exception:
            pass
    _safe_ui(apply)


update_progress_bar = _dashboard_progress


def _dashboard_log(msg):
    global _dashboard_errors
    try:
        _original_log(msg)
    except Exception:
        pass

    text = str(msg)
    upper = text.upper()
    is_error = ("❌" in text) or ("ОШИБ" in upper and "БЕЗ ОШИБ" not in upper)
    if is_error:
        _dashboard_errors += 1

    def apply():
        try:
            kpi_error_value.config(text=str(_dashboard_errors))

            # Текущий ИП
            if "ИП МИТРОФАНОВА М. С." in upper or "ТАБЛИЦА ИП МИТРОФАНОВА" in upper:
                kpi_ip_value.config(text="ИП Митрофанова М. С.")
            elif "ИП МАЛЬГИН Д. В." in upper or "ТАБЛИЦА ИП МАЛЬГИН" in upper:
                kpi_ip_value.config(text="ИП Мальгин Д. В.")

            # Подключения сервисов
            if "CHROME" in upper and ("ПОДКЛЮЧ" in upper or "ЗАПУЩЕН" in upper):
                service_labels["chrome"].config(text="● подключен", fg=GREEN)
            if "WB" in upper and ("ОТКРЫТ" in upper or "НАЙДЕН" in upper or "ПОСТАВК" in upper):
                service_labels["wb"].config(text="● открыт", fg=GREEN)
            if "PHOTOSHOP" in upper or "СПОТЫ" in upper:
                service_labels["ps"].config(text="● активен", fg=GREEN)
            if "EXCEL" in upper or "LIST_PODBORA" in upper or "STOCK" in upper:
                service_labels["excel"].config(text="● готов", fg=GREEN)

            # Текущий процесс и префикс. Короткие сообщения о завершении
            # также обновляют нижнюю строку состояния закреплённой панели.
            current_item_value.config(text=text[-110:] if len(text) > 110 else text)
            try:
                state_label.config(text=text[-180:] if len(text) > 180 else text)
            except Exception:
                pass
            if "КАТАЛОГ" in upper and ("ЗАГРУЗ" in upper or "ОБНОВЛ" in upper or "КАРТОЧ" in upper):
                current_stage_value.config(text="Обновление каталога WB")
                current_mode_badge.config(text="WB API", fg="#C997FF")
                service_labels["wb"].config(text="● синхронизация", fg="#C997FF")
            elif "ЗАГРУЗ" in upper and "ФОТО" in upper:
                current_stage_value.config(text="Загрузка фотографий")
                current_mode_badge.config(text="ФОТО", fg="#C997FF")
            elif "PHOTOSHOP" in upper or "СПОТЫ" in upper:
                current_stage_value.config(text="Обработка принтов")
                current_mode_badge.config(text="PHOTOSHOP", fg="#C997FF")
            elif "STOCK" in upper:
                current_stage_value.config(text="Ручные остатки")
                current_mode_badge.config(text="EXCEL", fg=GREEN)
            elif "ЦЕПОЧ" in upper or "ШАГ" in upper or "ПРЕФИКС" in upper:
                current_stage_value.config(text="Автоцепочка поставок")
                current_mode_badge.config(text="ЦЕПОЧКА", fg="#C997FF")

            for prefix in ("FU-", "SHO-", "SB-", "WP-"):
                if f"[{prefix}]" in upper or f"ПРЕФИКС: {prefix}" in upper:
                    current_prefix_value.config(text=prefix)
                    if "ШАГ 1/4" in upper:
                        _set_prefix_progress(prefix, 25, "1/4")
                    elif "ШАГ 2/4" in upper:
                        _set_prefix_progress(prefix, 50, "2/4")
                    elif "ШАГ 3/4" in upper:
                        _set_prefix_progress(prefix, 75, "3/4")
                    elif "ШАГ 4/4" in upper:
                        _set_prefix_progress(prefix, 92, "4/4")
                    elif "ГОТОВО" in upper or "НИЧЕГО НЕ НАЙДЕНО" in upper:
                        _set_prefix_progress(prefix, 100, "Готово")

            if "FU- → SHO- → SB- → WP- ПОЛНОСТЬЮ ЗАВЕРШЕНЫ" in upper:
                for prefix in ("FU-", "SHO-", "SB-", "WP-"):
                    _set_prefix_progress(prefix, 100, "Готово")
                current_stage_value.config(text="Цепочка завершена")
                current_mode_badge.config(text="ГОТОВО", fg=GREEN)
        except Exception:
            pass
    _safe_ui(apply)


log = _dashboard_log


def _dashboard_check_chrome_connection():
    result = _original_check_chrome_connection()
    def apply():
        try:
            service_labels["chrome"].config(text="● подключен" if result else "● отключен", fg=GREEN if result else RED)
            chrome_indicator.config(fg=GREEN if result else RED)
        except Exception:
            pass
    _safe_ui(apply)
    return result


check_chrome_connection = _dashboard_check_chrome_connection



# =============================================================================
# WB LOADER LOCAL ACCESS PROTECTION
# Password + Windows-user DPAPI + machine binding + lockout after 5 failures.
# This is a local access barrier, not a substitute for keeping the source file
# out of shared chats or compiling/signing a distributable executable.
# =============================================================================
def _wb_security_paths():
    import os
    root_dir = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    folder = os.path.join(root_dir, "WBLoader", "Security")
    os.makedirs(folder, exist_ok=True)
    return folder, os.path.join(folder, "access.dpapi")

def _wb_security_device_id():
    import hashlib
    import os
    import winreg
    try:
        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Cryptography",
            0,
            winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0),
        ) as key:
            machine_guid = winreg.QueryValueEx(key, "MachineGuid")[0]
    except Exception as exc:
        raise RuntimeError("Не удалось прочитать идентификатор Windows-компьютера (MachineGuid).") from exc
    identity = "|".join([
        str(machine_guid),
        os.environ.get("USERNAME", ""),
        os.environ.get("USERDOMAIN", ""),
        os.environ.get("COMPUTERNAME", ""),
    ])
    return hashlib.sha256(identity.encode("utf-8")).hexdigest()

def _wb_dpapi_protect(raw_bytes):
    try:
        import win32crypt
        # CRYPTPROTECT_UI_FORBIDDEN = 0x1; default scope is current Windows user.
        return win32crypt.CryptProtectData(raw_bytes, "WB Loader access control", None, None, None, 0x1)
    except Exception as exc:
        raise RuntimeError(
            "Не удалось защитить файл доступа через Windows DPAPI. "
            "Проверьте установку pywin32 и профиль Windows."
        ) from exc

def _wb_dpapi_unprotect(encrypted_bytes):
    try:
        import win32crypt
        result = win32crypt.CryptUnprotectData(encrypted_bytes, None, None, None, 0x1)
        return result[1] if isinstance(result, tuple) else result
    except Exception as exc:
        raise RuntimeError(
            "Файл защиты не удалось расшифровать этим пользователем Windows. "
            "Возможно, файл скопирован на другой ПК/профиль или повреждён."
        ) from exc

def _wb_security_load():
    import json
    _, path = _wb_security_paths()
    if not os.path.exists(path):
        return None
    with open(path, "rb") as f:
        raw = _wb_dpapi_unprotect(f.read())
    data = json.loads(raw.decode("utf-8"))
    if not isinstance(data, dict):
        raise RuntimeError("Повреждён файл защиты WB Loader.")
    return data

def _wb_security_save(data):
    import json
    _, path = _wb_security_paths()
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    encrypted = _wb_dpapi_protect(raw)
    temp_path = path + ".tmp"
    with open(temp_path, "wb") as f:
        f.write(encrypted)
        f.flush()
        os.fsync(f.fileno())
    os.replace(temp_path, path)

def _wb_security_enrollment_marker_exists():
    try:
        import winreg
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\WBLoader\Security",
            0,
            winreg.KEY_READ,
        ) as key:
            return winreg.QueryValueEx(key, "Enrolled")[0] == 1
    except FileNotFoundError:
        return False
    except OSError:
        return False

def _wb_security_set_enrollment_marker():
    import winreg
    with winreg.CreateKeyEx(
        winreg.HKEY_CURRENT_USER,
        r"Software\WBLoader\Security",
        0,
        winreg.KEY_SET_VALUE,
    ) as key:
        winreg.SetValueEx(key, "Enrolled", 0, winreg.REG_DWORD, 1)

def _wb_password_digest(password, salt):
    import hashlib
    return hashlib.scrypt(
        password.encode("utf-8"),
        salt=salt,
        n=2**14,
        r=8,
        p=1,
        dklen=32,
    ).hex()

def _wb_security_shift_held():
    """Hold Shift while starting WB Loader to force password entry."""
    try:
        import ctypes
        return bool(ctypes.windll.user32.GetAsyncKeyState(0x10) & 0x8000)
    except Exception:
        return False

def _wb_security_auth_dialog():
    import base64
    import hashlib
    import hmac
    import secrets
    import time
    import tkinter as tk
    from tkinter import messagebox

    if os.name != "nt":
        messagebox.showerror("Защита WB Loader", "Защита доступа поддерживается только в Windows.")
        return False

    try:
        device_id = _wb_security_device_id()
        state = _wb_security_load()
    except Exception as exc:
        messagebox.showerror("Защита WB Loader", str(exc))
        return False

    if state is None and _wb_security_enrollment_marker_exists():
        messagebox.showerror(
            "Защита WB Loader",
            "Файл защиты отсутствует, но эта копия уже была зарегистрирована.\n"
            "Повторная настройка заблокирована, чтобы нельзя было обойти пароль удалением файла.\n"
            "Восстановите резервную копию файла защиты на этом ПК и в этом профиле Windows.",
        )
        return False

    if state is not None:
        if not hmac.compare_digest(str(state.get("device_id", "")), device_id):
            messagebox.showerror(
                "Защита WB Loader",
                "Эта копия WB Loader привязана к другому компьютеру или профилю Windows.",
            )
            return False
        if not state.get("salt") or not state.get("password_hash"):
            messagebox.showerror("Защита WB Loader", "Файл защиты повреждён. Запуск заблокирован.")
            return False

        now = int(time.time())
        locked_until = int(state.get("locked_until", 0) or 0)
        if locked_until > now:
            remaining = locked_until - now
            messagebox.showerror(
                "Защита WB Loader",
                f"Доступ временно заблокирован. Осталось примерно {remaining // 60 + 1} мин.",
            )
            return False

        # Auto-login is permitted only when the encrypted DPAPI record decrypts
        # under this Windows account and the PC/user fingerprint matches.
        # Hold Shift at launch to force password entry and change this setting.
        if state.get("trusted_device") and not _wb_security_shift_held():
            return True

    dialog = tk.Toplevel(root)
    dialog.title("WB Loader — защищённый доступ")
    dialog.geometry("500x335" if state is None else "500x285")
    dialog.resizable(False, False)
    dialog.configure(bg=PANEL)
    dialog.transient(root)
    dialog.protocol("WM_DELETE_WINDOW", lambda: finish(False))
    # Force the modal login window to the foreground. The previous build hid
    # the Tk root before creating this Toplevel; on some Windows/Tk builds
    # that also hid the child dialog, leaving only the black console visible.
    dialog.lift()
    try:
        dialog.attributes("-topmost", True)
        dialog.after(700, lambda: dialog.attributes("-topmost", False))
    except Exception:
        pass

    result = {"ok": False}
    status_var = tk.StringVar(value=(
        "Создайте пароль администратора WB Loader."
        if state is None else
        "Введите пароль. Можно запомнить этот ПК для автоматического входа. После 5 ошибок блокировка на 15 минут."
    ))

    tk.Label(
        dialog, text="WB LOADER", bg=PANEL, fg=PURPLE,
        font=("Segoe UI", 21, "bold")
    ).pack(pady=(18, 2))
    tk.Label(
        dialog, text="ЗАЩИЩЁННЫЙ ДОСТУП", bg=PANEL, fg=WHITE,
        font=("Segoe UI", 10, "bold")
    ).pack(pady=(0, 12))
    tk.Label(
        dialog, textvariable=status_var, bg=PANEL, fg=GRAY,
        wraplength=420, justify="center"
    ).pack(padx=20, pady=(0, 10))

    first_var = tk.StringVar()
    second_var = tk.StringVar()
    remember_var = tk.BooleanVar(value=True)
    first_label = "Новый пароль (не менее 10 символов)" if state is None else "Пароль"
    first_entry = tk.Entry(
        dialog, textvariable=first_var, show="●", width=38,
        bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat"
    )
    first_entry.pack(padx=28, pady=5, ipady=7)
    second_entry = None
    if state is None:
        tk.Label(dialog, text="Повторите пароль", bg=PANEL, fg=GRAY).pack()
        second_entry = tk.Entry(
            dialog, textvariable=second_var, show="●", width=38,
            bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat"
        )
        second_entry.pack(padx=28, pady=5, ipady=7)

    tk.Checkbutton(
        dialog,
        text="Запомнить этот компьютер и входить автоматически",
        variable=remember_var,
        bg=PANEL,
        fg=WHITE,
        activebackground=PANEL,
        activeforeground=WHITE,
        selectcolor=PANEL_3,
        highlightthickness=0,
    ).pack(pady=(8, 0))

    def finish(ok):
        result["ok"] = bool(ok)
        try:
            dialog.grab_release()
        except Exception:
            pass
        try:
            dialog.destroy()
        except Exception:
            pass

    def submit():
        password = first_var.get()
        if state is None:
            if len(password) < 10:
                status_var.set("Пароль должен содержать не менее 10 символов.")
                return
            if password != second_var.get():
                status_var.set("Пароли не совпадают. Повторите ввод.")
                return
            try:
                salt = secrets.token_bytes(16)
                new_state = {
                    "version": 1,
                    "device_id": device_id,
                    "salt": base64.b64encode(salt).decode("ascii"),
                    "password_hash": _wb_password_digest(password, salt),
                    "failed_attempts": 0,
                    "locked_until": 0,
                    "trusted_device": bool(remember_var.get()),
                    "created_at": int(time.time()),
                }
                _wb_security_save(new_state)
                _wb_security_set_enrollment_marker()
                finish(True)
            except Exception as exc:
                status_var.set("Не удалось сохранить защиту: " + str(exc))
            return

        now = int(time.time())
        locked_until = int(state.get("locked_until", 0) or 0)
        if locked_until > now:
            remaining = locked_until - now
            status_var.set(f"Доступ временно заблокирован. Осталось примерно {remaining // 60 + 1} мин.")
            return
        try:
            salt = base64.b64decode(state["salt"])
            actual = _wb_password_digest(password, salt)
            expected = str(state["password_hash"])
            if hmac.compare_digest(actual, expected):
                state["failed_attempts"] = 0
                state["locked_until"] = 0
                state["trusted_device"] = bool(remember_var.get())
                _wb_security_save(state)
                finish(True)
                return
            attempts = int(state.get("failed_attempts", 0)) + 1
            state["failed_attempts"] = attempts
            if attempts >= 5:
                state["failed_attempts"] = 0
                state["locked_until"] = now + 15 * 60
                _wb_security_save(state)
                status_var.set("5 неверных попыток. Доступ заблокирован на 15 минут.")
            else:
                _wb_security_save(state)
                status_var.set(f"Неверный пароль. Осталось попыток: {5 - attempts}.")
            first_var.set("")
            first_entry.focus_set()
        except Exception as exc:
            status_var.set("Ошибка проверки пароля: " + str(exc))

    tk.Button(
        dialog,
        text="Создать пароль" if state is None else "Разблокировать WB Loader",
        command=submit, bg=PURPLE, fg=WHITE,
        activebackground=PURPLE_HOVER, activeforeground=WHITE,
        relief="flat", padx=18, pady=8,
    ).pack(pady=12)
    first_entry.bind("<Return>", lambda _e: submit())
    if second_entry is not None:
        second_entry.bind("<Return>", lambda _e: submit())
    first_entry.focus_set()
    root.wait_window(dialog)
    return result["ok"]

def _wb_require_local_access():
    """Show the app root and put a foreground modal login over it."""
    # Do not withdraw the Tk root before creating a child Toplevel. On some
    # Windows installations this causes the password dialog to remain hidden.
    root.deiconify()
    root.update_idletasks()
    if not _wb_security_auth_dialog():
        try:
            root.destroy()
        except Exception:
            pass
        return False
    root.deiconify()
    root.lift()
    return True


# ===== START SCREEN =====
def show_start_screen():
    clear_work()
    splash = tk.Frame(work_area, bg=PANEL)
    splash.pack(fill="both", expand=True, padx=18, pady=18)

    center = tk.Frame(splash, bg=PANEL)
    center.place(relx=0.5, rely=0.44, anchor="center")
    tk.Label(center, text="WB", bg=PANEL, fg=PURPLE, font=("Segoe UI", 34, "bold")).pack(side="left")
    tk.Label(center, text=" LOADER", bg=PANEL, fg=WHITE, font=("Segoe UI", 34, "bold")).pack(side="left")

    tk.Label(
        splash,
        text="Dashboard автоматизации Wildberries",
        bg=PANEL,
        fg=GRAY,
        font=("Segoe UI", 11),
    ).place(relx=0.5, rely=0.53, anchor="center")

    def open_first_section():
        try:
            splash.destroy()
        except Exception:
            pass
        open_section(upload_frame)

    root.after(650, open_first_section)


# ===== GLOBAL UI STYLING =====
def paint_widgets(parent):
    for w in parent.winfo_children():
        try:
            if isinstance(w, tk.LabelFrame):
                w.configure(bg=PANEL, fg=WHITE, highlightbackground=BORDER, highlightthickness=1, bd=0)
            elif isinstance(w, tk.Frame):
                current = str(w.cget("bg"))
                if current not in {BG, SIDEBAR, PANEL, PANEL_2, PANEL_3, LOG_BG, PURPLE_SOFT}:
                    w.configure(bg=PANEL)
            elif isinstance(w, tk.Label):
                parent_bg = PANEL
                try:
                    parent_bg = w.master.cget("bg")
                except Exception:
                    pass
                # Не перетираем специально заданные accent-цвета.
                if str(w.cget("fg")) in {"SystemButtonText", "black", "#000000"}:
                    w.configure(fg=WHITE)
                w.configure(bg=parent_bg)
            elif isinstance(w, tk.Button):
                if w.master is not top_menu:
                    w.configure(
                        bg=PURPLE,
                        fg=WHITE,
                        activebackground=PURPLE_HOVER,
                        activeforeground=WHITE,
                        relief="flat",
                        bd=0,
                        cursor="hand2",
                        padx=8,
                        pady=5,
                    )
            elif isinstance(w, tk.Entry):
                w.configure(
                    bg=PANEL_3,
                    fg=WHITE,
                    insertbackground=WHITE,
                    relief="flat",
                    bd=0,
                    highlightthickness=1,
                    highlightbackground=BORDER,
                    highlightcolor=PURPLE,
                )
            elif isinstance(w, tk.Text):
                w.configure(bg=LOG_BG, fg="#BFD4FF", insertbackground=WHITE, relief="flat", bd=0)
            elif isinstance(w, tk.Checkbutton):
                parent_bg = w.master.cget("bg")
                w.configure(bg=parent_bg, fg=WHITE, activebackground=parent_bg, activeforeground=WHITE, selectcolor=PURPLE_SOFT, highlightthickness=0)
            elif isinstance(w, tk.Radiobutton):
                parent_bg = w.master.cget("bg")
                w.configure(bg=parent_bg, fg=WHITE, activebackground=parent_bg, activeforeground=WHITE, selectcolor=PURPLE_SOFT, highlightthickness=0)
        except Exception:
            pass
        paint_widgets(w)




# ============================================================
# WB FBS STOCKS — отдельный модуль управления остатками
# ============================================================
WB_MARKETPLACE_API_BASE = "https://marketplace-api.wildberries.ru"
WB_FBS_CREDENTIAL_SERVICE = "WB_Loader_Wildberries_Marketplace"
WB_FBS_CREDENTIAL_USER = "personal_marketplace_token"
_wb_fbs_rows = {}
_wb_fbs_warehouses = []
_wb_fbs_running = False
_wb_fbs_pending = {}


# Чёрный список FBS: хранится рядом с программой и переживает перезапуск.
_wb_fbs_blacklist_vendor_codes = set()
_wb_fbs_blacklist_nmids = set()
_wb_fbs_blacklist_path = Path(__file__).with_name("wb_fbs_blacklist.json")


def _wb_fbs_normalize_article(value):
    if value is None:
        return ""
    return str(value).strip().upper()


def _wb_fbs_is_blacklisted(row):
    vendor = _wb_fbs_normalize_article(row.get("vendorCode"))
    try:
        nmid = str(int(row.get("nmID"))) if row.get("nmID") not in (None, "") else ""
    except (TypeError, ValueError):
        nmid = str(row.get("nmID", "")).strip()
    return bool(
        (vendor and vendor in _wb_fbs_blacklist_vendor_codes)
        or (nmid and nmid in _wb_fbs_blacklist_nmids)
    )


def _wb_fbs_load_blacklist_state():
    global _wb_fbs_blacklist_vendor_codes, _wb_fbs_blacklist_nmids
    try:
        if _wb_fbs_blacklist_path.exists():
            data = json.loads(_wb_fbs_blacklist_path.read_text(encoding="utf-8"))
            _wb_fbs_blacklist_vendor_codes = {
                _wb_fbs_normalize_article(v) for v in data.get("vendor_codes", []) if _wb_fbs_normalize_article(v)
            }
            _wb_fbs_blacklist_nmids = {
                str(v).strip() for v in data.get("nm_ids", []) if str(v).strip()
            }
    except Exception as exc:
        print(f"Не удалось прочитать чёрный список FBS: {exc}")


def _wb_fbs_save_blacklist_state():
    data = {
        "vendor_codes": sorted(_wb_fbs_blacklist_vendor_codes),
        "nm_ids": sorted(_wb_fbs_blacklist_nmids),
    }
    _wb_fbs_blacklist_path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def wb_fbs_import_blacklist():
    """Импортирует список артикулов из Excel. Поддерживает артикул продавца и nmID."""
    path = filedialog.askopenfilename(
        parent=wb_fbs_frame,
        title="Выберите Excel-файл чёрного списка из корзины",
        filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")]
    )
    if not path:
        return
    try:
        import openpyxl
        book = openpyxl.load_workbook(path, read_only=True, data_only=True)
        vendor_codes, nm_ids = set(), set()
        vendor_headers = {
            "артикул продавца", "артикул", "vendorcode", "vendor code",
            "seller article", "артикул продавца (vendorcode)"
        }
        nmid_headers = {"артикул wb", "nmid", "nm id", "nm_id", "номенклатура", "код товара"}
        found_column = False
        for sheet in book.worksheets:
            header_row = None
            vendor_col = nmid_col = None
            # Ищем строку заголовков в первых 30 строках, чтобы поддержать выгрузки с титульной частью.
            for row_idx, values in enumerate(sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 1, 30), values_only=True), 1):
                normalized = {}
                for col_idx, value in enumerate(values):
                    if value is None:
                        continue
                    key = re.sub(r"\s+", " ", str(value).strip().lower()).replace("ё", "е")
                    normalized[key] = col_idx
                for key, col_idx in normalized.items():
                    if key in vendor_headers:
                        vendor_col = col_idx
                    if key in nmid_headers:
                        nmid_col = col_idx
                if vendor_col is not None or nmid_col is not None:
                    header_row = row_idx
                    break
            if header_row is None:
                continue
            found_column = True
            for values in sheet.iter_rows(min_row=header_row + 1, values_only=True):
                if vendor_col is not None and vendor_col < len(values):
                    article = _wb_fbs_normalize_article(values[vendor_col])
                    if article and article not in {"АРТИКУЛ ПРОДАВЦА", "АРТИКУЛ"}:
                        vendor_codes.add(article)
                if nmid_col is not None and nmid_col < len(values):
                    value = values[nmid_col]
                    if value not in (None, ""):
                        try:
                            nm_ids.add(str(int(value)))
                        except (TypeError, ValueError):
                            digits = re.sub(r"\D", "", str(value))
                            if digits:
                                nm_ids.add(digits)
        book.close()
        if not found_column:
            raise ValueError(
                "В Excel не найдены столбцы «Артикул продавца» или «Артикул WB / nmID». "
                "Проверь, что это выгрузка корзины с артикулами."
            )
        if not vendor_codes and not nm_ids:
            raise ValueError("В найденных столбцах нет ни одного артикула.")
        # Новый файл заменяет предыдущий список, чтобы удалённые из корзины товары разблокировались.
        global _wb_fbs_blacklist_vendor_codes, _wb_fbs_blacklist_nmids
        _wb_fbs_blacklist_vendor_codes = vendor_codes
        _wb_fbs_blacklist_nmids = nm_ids
        _wb_fbs_save_blacklist_state()

        # Если остатки уже загружены, немедленно фиксируем 0 для всех совпавших вариантов.
        locked = 0
        for item in _wb_fbs_rows.values():
            if _wb_fbs_is_blacklisted(item):
                item["new_amount"] = 0
                item["blacklisted"] = True
                locked += 1
            else:
                item["blacklisted"] = False
        _wb_fbs_refresh_tree()
        wb_fbs_blacklist_status_var.set(
            f"Чёрный список: {len(vendor_codes) + len(nm_ids)} товаров"
        )
        wb_fbs_status_var.set(
            f"Чёрный список загружен: {len(vendor_codes)} артикулов продавца, "
            f"{len(nm_ids)} nmID. Обнулено вариантов в таблице: {locked}"
        )
        messagebox.showinfo(
            "Чёрный список FBS",
            f"Загружено товаров: {len(vendor_codes) + len(nm_ids)}\\n"
            f"Совпало с уже загруженными вариантами: {locked}\\n\\n"
            "Для этих товаров программа будет принудительно выставлять 0 "
            "и не позволит массовому изменению поднять остаток.",
            parent=wb_fbs_frame
        )
    except Exception as exc:
        messagebox.showerror("Чёрный список FBS", str(exc), parent=wb_fbs_frame)


def _wb_fbs_load_blacklist_state_safe():
    _wb_fbs_load_blacklist_state()
    if "wb_fbs_blacklist_status_var" in globals():
        count = len(_wb_fbs_blacklist_vendor_codes) + len(_wb_fbs_blacklist_nmids)
        wb_fbs_blacklist_status_var.set(
            f"Чёрный список: {count} товаров" if count else "Чёрный список не загружен"
        )


def _wb_fbs_get_token():
    # Marketplace, Content и новый модуль цен используют одну WB-учётную запись.
    return _wb_api_get_token()


def _wb_fbs_request(method, path, token, payload=None, timeout=60):
    import urllib.request, urllib.error
    url = WB_MARKETPLACE_API_BASE + path
    body = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    headers = {"Authorization": token, "Accept": "application/json"}
    if body is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read().decode("utf-8-sig", errors="replace")
            return json.loads(raw) if raw.strip() else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:1800]
        if exc.code == 401:
            raise RuntimeError("WB отклонил токен. Проверьте токен категории «Маркетплейс».")
        if exc.code == 403:
            raise RuntimeError("Нет доступа к складам/остаткам. Проверьте права токена «Маркетплейс».")
        if exc.code == 429:
            raise RuntimeError("WB ограничил частоту запросов. Подождите и повторите.")
        raise RuntimeError(f"WB Marketplace API: HTTP {exc.code}: {detail}")
    except Exception as exc:
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError(f"Ошибка соединения с WB Marketplace API: {exc}")


def _wb_fbs_update_indicator():
    try:
        ok = bool(_wb_api_keyring().get_password(WB_API_CREDENTIAL_SERVICE, WB_API_CREDENTIAL_USER) or _wb_api_keyring().get_password(WB_FBS_CREDENTIAL_SERVICE, WB_FBS_CREDENTIAL_USER))
    except Exception:
        ok = False
    wb_fbs_token_indicator.config(
        text="● ТОКЕН СОХРАНЁН" if ok else "● НЕТ ТОКЕНА",
        fg=GREEN if ok else RED
    )


def wb_fbs_load_warehouses():
    global _wb_fbs_running, _wb_fbs_warehouses
    if _wb_fbs_running:
        return
    try:
        token = _wb_fbs_get_token()
    except Exception as exc:
        messagebox.showwarning("WB FBS", str(exc), parent=wb_fbs_frame)
        return
    _wb_fbs_running = True
    wb_fbs_status_var.set("Загружаю склады продавца…")
    def worker():
        try:
            data = _wb_fbs_request("GET", "/api/v3/warehouses", token)
            result = data if isinstance(data, list) else data.get("warehouses", [])
            error = None
        except Exception as exc:
            result, error = [], str(exc)
        def finish():
            global _wb_fbs_running, _wb_fbs_warehouses
            _wb_fbs_running = False
            if error:
                wb_fbs_status_var.set("Ошибка загрузки складов")
                messagebox.showerror("WB FBS", error, parent=wb_fbs_frame)
                return
            _wb_fbs_warehouses = result
            values = [f'{w.get("name", "Склад")} · ID {w.get("id")}' for w in result]
            wb_fbs_warehouse_combo["values"] = values
            if values:
                wb_fbs_warehouse_var.set(values[0])
                wb_fbs_status_var.set(f"Найдено складов продавца: {len(values)}")
            else:
                wb_fbs_status_var.set("Склады продавца не найдены. Проверьте, что склад FBS создан в кабинете WB.")
        root.after(0, finish)
    threading.Thread(target=worker, daemon=True).start()


def _wb_fbs_get_content_cards():
    # Use cards already loaded by the Content API section; cache loader if needed.
    if _wb_api_cards:
        return list(_wb_api_cards.values())
    cached = _wb_api_read_catalog_cache()
    if cached is None:
        raise RuntimeError("Сначала загрузите каталог в разделе API WB / Карточки.")
    return cached[0]


def wb_fbs_load_stocks():
    global _wb_fbs_running, _wb_fbs_rows
    if _wb_fbs_running:
        return
    try:
        token = _wb_fbs_get_token()
        cards = _wb_fbs_get_content_cards()
    except Exception as exc:
        messagebox.showwarning("WB FBS", str(exc), parent=wb_fbs_frame)
        return
    selected = wb_fbs_warehouse_var.get()
    warehouse = next((w for w in _wb_fbs_warehouses if f'{w.get("name", "Склад")} · ID {w.get("id")}' == selected), None)
    if not warehouse:
        messagebox.showwarning("WB FBS", "Сначала загрузите и выберите склад продавца.", parent=wb_fbs_frame)
        return
    warehouse_id = int(warehouse["id"])
    variants = []
    for card in cards:
        vendor = str(card.get("vendorCode", ""))
        prefix = wb_fbs_prefix_var.get().strip()
        if prefix != "Все артикулы" and not vendor.upper().startswith(prefix.upper()):
            continue
        for size in card.get("sizes", []) or []:
            chrt = size.get("chrtID", size.get("chrtId"))
            if chrt:
                variants.append({
                    "nmID": card.get("nmID"), "vendorCode": vendor,
                    "title": card.get("title", ""),
                    "techSize": str(size.get("techSize") or "").strip(),
                    "wbSize": str(size.get("wbSize") or "").strip(),
                    "chrtId": int(chrt), "skus": size.get("skus", []),
                    "amount": 0, "new_amount": None
                })
    if not variants:
        messagebox.showinfo("WB FBS", "В выбранной группе не найдены размеры с chrtID. Обновите каталог карточек WB.", parent=wb_fbs_frame)
        return
    _wb_fbs_running = True
    wb_fbs_status_var.set(f"Загружаю остатки · вариантов: {len(variants)}…")
    wb_fbs_progress_var.set("Запрос остатков в WB…")
    def worker():
        try:
            stock_map = {}
            ids = [v["chrtId"] for v in variants]
            for offset in range(0, len(ids), 1000):
                batch = ids[offset:offset+1000]
                answer = _wb_fbs_request("POST", f"/api/v3/stocks/{warehouse_id}", token, {"chrtIds": batch})
                for stock in answer.get("stocks", []) if isinstance(answer, dict) else []:
                    stock_map[int(stock.get("chrtId"))] = int(stock.get("amount", 0))
                root.after(0, lambda n=min(offset+len(batch), len(ids)), total=len(ids):
                           wb_fbs_progress_var.set(f"Проверено размеров: {n} / {total}"))
                time.sleep(0.22)
            for v in variants:
                v["amount"] = stock_map.get(v["chrtId"], 0)
                v["blacklisted"] = _wb_fbs_is_blacklisted(v)
                # Для товаров из корзины всегда готовим нулевой остаток.
                if v["blacklisted"]:
                    v["new_amount"] = 0
            result, error = variants, None
        except Exception as exc:
            result, error = [], str(exc)
        def finish():
            global _wb_fbs_running, _wb_fbs_rows
            _wb_fbs_running = False
            if error:
                wb_fbs_status_var.set("Ошибка загрузки остатков")
                messagebox.showerror("WB FBS", error, parent=wb_fbs_frame)
                return
            _wb_fbs_rows = {str(v["chrtId"]): v for v in result}
            _wb_fbs_update_size_filter_values()
            _wb_fbs_refresh_tree()
            wb_fbs_status_var.set(f"Загружено вариантов: {len(result)} · склад: {warehouse.get('name')}")
            wb_fbs_progress_var.set(f"Готово · {len(result)} вариантов")
        root.after(0, finish)
    threading.Thread(target=worker, daemon=True).start()


_wb_fbs_sort_column = "size"
_wb_fbs_sort_reverse = False


def _wb_fbs_size_sort_key(value):
    """Sort WB size labels naturally: numeric, apparel alpha sizes, then unknown labels."""
    raw = str(value or "").strip()
    text = raw.upper().replace(" ", "").replace("Ё", "Е")
    # Common clothing and underwear size runs. Keep the original WB label in the table.
    alpha_order = {
        "5XS": -2, "4XS": -1, "XXXS": 0, "3XS": 0,
        "XXS": 1, "2XS": 1, "XS": 2, "S": 3, "M": 4,
        "L": 5, "XL": 6, "XXL": 7, "2XL": 7,
        "XXXL": 8, "3XL": 8, "4XL": 9, "5XL": 10, "6XL": 11,
        "7XL": 12, "8XL": 13, "9XL": 14, "10XL": 15,
    }
    if text in alpha_order:
        return (0, alpha_order[text], 0, text)
    # Numeric sizes: 40, 42, 44; also ranges such as 42-44.
    numeric = re.fullmatch(r"(\d+(?:[.,]\d+)?)(?:[-/](\d+(?:[.,]\d+)?))?", text)
    if numeric:
        first = float(numeric.group(1).replace(",", "."))
        second = float(numeric.group(2).replace(",", ".")) if numeric.group(2) else first
        return (1, first, second, text)
    # Labels such as 2XL/3XL or WB variants are tokenized naturally.
    tokens = re.findall(r"\d+|[A-ZА-Я]+|.", text)
    parts = []
    for token in tokens:
        if token.isdigit():
            parts.append((0, int(token)))
        elif token in alpha_order:
            parts.append((1, alpha_order[token]))
        else:
            parts.append((2, token))
    return (2, tuple(parts), 0, text)


def _wb_fbs_sort_by(column):
    global _wb_fbs_sort_column, _wb_fbs_sort_reverse
    if _wb_fbs_sort_column == column:
        _wb_fbs_sort_reverse = not _wb_fbs_sort_reverse
    else:
        _wb_fbs_sort_column = column
        _wb_fbs_sort_reverse = False
    _wb_fbs_refresh_tree()


def _wb_fbs_update_size_filter_values():
    """Build the size dropdown from actual WB size labels in the loaded variants."""
    values = {"Все размеры"}
    prefix = wb_fbs_prefix_var.get().strip()
    for row in _wb_fbs_rows.values():
        vendor = str(row.get("vendorCode", "")).strip().upper()
        if prefix != "Все артикулы" and not vendor.startswith(prefix.upper()):
            continue
        tech = str(row.get("techSize", "")).strip()
        wb_size = str(row.get("wbSize", "")).strip()
        if tech:
            values.add(tech)
        if wb_size:
            values.add(wb_size)
    ordered = ["Все размеры"] + sorted(
        (v for v in values if v != "Все размеры"),
        key=_wb_fbs_size_sort_key
    )
    wb_fbs_size_combo["values"] = ordered
    if wb_fbs_size_filter_var.get() not in ordered:
        wb_fbs_size_filter_var.set("Все размеры")


def _wb_fbs_on_prefix_change():
    _wb_fbs_update_size_filter_values()
    _wb_fbs_refresh_tree()


def _wb_fbs_refresh_tree():
    for item in wb_fbs_tree.get_children():
        wb_fbs_tree.delete(item)
    prefix = wb_fbs_prefix_var.get().strip()
    query = wb_fbs_search_var.get().strip().lower()
    rows = list(_wb_fbs_rows.values())
    filtered = []
    for row in rows:
        if prefix != "Все артикулы" and not row["vendorCode"].upper().startswith(prefix.upper()):
            continue
        selected_size = wb_fbs_size_filter_var.get().strip()
        if selected_size != "Все размеры":
            if selected_size not in (
                str(row.get("techSize", "")).strip(),
                str(row.get("wbSize", "")).strip()
            ):
                continue
        if query and query not in (row["vendorCode"] + " " + row["title"] + " " + str(row["nmID"])).lower():
            continue
        filtered.append(row)

    def row_key(row):
        col = _wb_fbs_sort_column
        if col in ("size", "techSize", "wbSize"):
            primary = _wb_fbs_size_sort_key(row.get("wbSize") or row.get("techSize", ""))
        elif col == "vendorCode":
            primary = str(row.get("vendorCode", "")).casefold()
        elif col == "amount":
            primary = int(row.get("amount", 0) or 0)
        elif col == "new_amount":
            value = row.get("new_amount")
            primary = int(row.get("amount", 0) if value is None else value)
        elif col == "nmID":
            primary = int(row.get("nmID", 0) or 0)
        else:
            primary = str(row.get("title", "")).casefold()
        # Keep size rows of the same seller article together when sorting by size.
        if col in ("size", "techSize", "wbSize"):
            return (str(row.get("vendorCode", "")).casefold(), primary, int(row.get("chrtId", 0) or 0))
        return (primary, str(row.get("vendorCode", "")).casefold(), _wb_fbs_size_sort_key(row.get("wbSize") or row.get("techSize", "")))

    filtered.sort(key=row_key, reverse=_wb_fbs_sort_reverse)
    for row in filtered:
        blacklisted = _wb_fbs_is_blacklisted(row)
        new_value = 0 if blacklisted else (row["new_amount"] if row["new_amount"] is not None else row["amount"])
        row["blacklisted"] = blacklisted
        wb_fbs_tree.insert("", "end", iid=str(row["chrtId"]), values=(
            row["vendorCode"], row["nmID"], row["title"] + (" [ЧЁРНЫЙ СПИСОК]" if blacklisted else ""),
            row.get("techSize", ""), row.get("wbSize", ""),
            row["chrtId"], row["amount"], new_value
        ), tags=("blacklisted",) if blacklisted else ())
    wb_fbs_tree.tag_configure("blacklisted", foreground="#FF7777")


def wb_fbs_edit_selected(event=None):
    selected = wb_fbs_tree.selection()
    if not selected:
        return
    row = _wb_fbs_rows.get(selected[0])
    if not row:
        return
    if _wb_fbs_is_blacklisted(row):
        row["new_amount"] = 0
        _wb_fbs_refresh_tree()
        messagebox.showwarning(
            "Чёрный список",
            f'{row["vendorCode"]} находится в чёрном списке. Остаток для него всегда равен 0.',
            parent=wb_fbs_frame
        )
        return
    value = simpledialog.askinteger("Остаток FBS", f'{row["vendorCode"]} · {row["techSize"]}\nТекущий остаток: {row["amount"]}\nВведите новое количество:', parent=wb_fbs_frame, minvalue=0, maxvalue=1000000)
    if value is not None:
        row["new_amount"] = value
        _wb_fbs_refresh_tree()


def wb_fbs_bulk_edit():
    prefix = wb_fbs_prefix_var.get().strip()
    if prefix == "Все артикулы":
        messagebox.showwarning(
            "Массовое изменение",
            "Для безопасности сначала выберите конкретную группу артикулов.",
            parent=wb_fbs_frame
        )
        return
    matching = [
        row for row in _wb_fbs_rows.values()
        if str(row.get("vendorCode", "")).strip().upper().startswith(prefix.upper())
    ]
    if not matching:
        messagebox.showinfo(
            "Массовое изменение",
            f"Нет загруженных вариантов группы {prefix}. Сначала загрузите остатки этой группы.",
            parent=wb_fbs_frame
        )
        return
    value = simpledialog.askinteger(
        "Массовый остаток FBS",
        f"Установить одинаковый остаток для всех размеров группы {prefix}?\n"
        f"Будет подготовлено вариантов: {len(matching)}",
        parent=wb_fbs_frame, minvalue=0, maxvalue=1000000
    )
    if value is None:
        return
    skipped_blacklist = 0
    for row in matching:
        if _wb_fbs_is_blacklisted(row):
            row["new_amount"] = 0
            skipped_blacklist += 1
        else:
            row["new_amount"] = value
    _wb_fbs_refresh_tree()
    wb_fbs_status_var.set(
        f"Подготовлено: {len(matching) - skipped_blacklist} размеров группы {prefix}; "
        f"чёрный список оставлен на 0: {skipped_blacklist}"
    )


def wb_fbs_apply_changes():
    global _wb_fbs_running
    # Последняя защита перед API: ни одно массовое/ручное действие не поднимет ЧС выше нуля.
    for row in _wb_fbs_rows.values():
        if _wb_fbs_is_blacklisted(row):
            row["new_amount"] = 0
            row["blacklisted"] = True
    changes = [
        r for r in _wb_fbs_rows.values()
        if r["new_amount"] is not None and int(r["new_amount"]) != int(r["amount"])
    ]
    if not changes:
        messagebox.showinfo("WB FBS", "Нет подготовленных изменений.", parent=wb_fbs_frame)
        return
    selected = wb_fbs_warehouse_var.get()
    warehouse = next((w for w in _wb_fbs_warehouses if f'{w.get("name", "Склад")} · ID {w.get("id")}' == selected), None)
    if not warehouse:
        messagebox.showwarning("WB FBS", "Выберите склад продавца.", parent=wb_fbs_frame)
        return
    preview = "\n".join(f'{r["vendorCode"]} / {r["techSize"]}: {r["amount"]} → {r["new_amount"]}' for r in changes[:15])
    if len(changes) > 15:
        preview += f"\n… и ещё {len(changes)-15}"
    if not messagebox.askyesno("Подтвердить обновление остатков", f"Будет изменено размеров: {len(changes)}\nСклад: {warehouse.get('name')}\n\n{preview}\n\nОтправить новые остатки в Wildberries?", parent=wb_fbs_frame):
        return
    try:
        token = _wb_fbs_get_token()
    except Exception as exc:
        messagebox.showerror("WB FBS", str(exc), parent=wb_fbs_frame)
        return
    _wb_fbs_running = True
    wb_fbs_status_var.set(f"Отправляю остатки: {len(changes)}…")
    def worker():
        try:
            payload = [{"chrtId": int(r["chrtId"]), "amount": int(r["new_amount"])} for r in changes]
            for offset in range(0, len(payload), 1000):
                _wb_fbs_request("PUT", f'/api/v3/stocks/{int(warehouse["id"])}', token, {"stocks": payload[offset:offset+1000]})
                time.sleep(0.22)
            error = None
        except Exception as exc:
            error = str(exc)
        def finish():
            global _wb_fbs_running
            _wb_fbs_running = False
            if error:
                wb_fbs_status_var.set("Ошибка обновления остатков")
                messagebox.showerror("WB FBS", error, parent=wb_fbs_frame)
                return
            for r in changes:
                r["amount"] = r["new_amount"]
                r["new_amount"] = None
            _wb_fbs_refresh_tree()
            wb_fbs_status_var.set(f"WB принял обновление: {len(changes)} размеров")
            messagebox.showinfo("WB FBS", "WB принял запросы на обновление остатков (HTTP 204). Обновите остатки повторно для проверки фактических значений.", parent=wb_fbs_frame)
        root.after(0, finish)
    threading.Thread(target=worker, daemon=True).start()


# FBS module UI
wb_fbs_frame = section_frame("  📦  API — Wildberries / Остатки FBS")
wb_fbs_status_var = tk.StringVar(value="Токен Маркетплейс не подключён")
wb_fbs_progress_var = tk.StringVar(value="Ожидание")
wb_fbs_warehouse_var = tk.StringVar(value="")
wb_fbs_prefix_var = tk.StringVar(value="Все артикулы")
wb_fbs_size_filter_var = tk.StringVar(value="Все размеры")
wb_fbs_search_var = tk.StringVar(value="")
wb_fbs_header = tk.Frame(wb_fbs_frame, bg=PANEL)
wb_fbs_header.pack(fill="x", pady=(0, 8))
tk.Label(wb_fbs_header, text="УПРАВЛЕНИЕ ОСТАТКАМИ FBS", bg=PANEL, fg=WHITE, font=("Segoe UI", 15, "bold")).pack(side="left")
wb_fbs_token_indicator = tk.Label(wb_fbs_header, text="● ПРОВЕРКА ТОКЕНА…", bg=PANEL, fg=GRAY, font=("Segoe UI", 9, "bold"))
wb_fbs_token_indicator.pack(side="right")
tk.Label(wb_fbs_frame, text="Используется единый токен Wildberries из раздела «API WB · Названия карточек». Отдельно вводить токен здесь не нужно.", bg=PANEL, fg=GRAY, wraplength=1100, justify="left").pack(fill="x", pady=(0, 8))
fbs_wh_row = tk.Frame(wb_fbs_frame, bg=PANEL)
fbs_wh_row.pack(fill="x", pady=4)
tk.Button(fbs_wh_row, text="ЗАГРУЗИТЬ МОИ СКЛАДЫ", command=wb_fbs_load_warehouses, bg=BLUE, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left", padx=(0, 8))
wb_fbs_warehouse_combo = ttk.Combobox(fbs_wh_row, textvariable=wb_fbs_warehouse_var, state="readonly", width=34)
wb_fbs_warehouse_combo.pack(side="left", padx=(0, 8), fill="x", expand=True)
fbs_filter_row = tk.Frame(wb_fbs_frame, bg=PANEL)
fbs_filter_row.pack(fill="x", pady=(0, 6))
tk.Label(fbs_filter_row, text="Группа:", bg=PANEL, fg=GRAY).pack(side="left", padx=(0, 4))
wb_fbs_prefix_combo = ttk.Combobox(fbs_filter_row, textvariable=wb_fbs_prefix_var, state="readonly", width=12, values=("Все артикулы", "FU-", "WP-", "SB-", "SHO-", "NA-", "KLEY-"))
wb_fbs_prefix_combo.pack(side="left", padx=(0, 8))
tk.Button(fbs_filter_row, text="↻ ОБНОВИТЬ ОСТАТКИ", command=wb_fbs_load_stocks, bg=BLUE, fg=WHITE, relief="flat", padx=10, pady=6).pack(side="left", padx=(0, 6))
tk.Label(fbs_filter_row, text="Размер:", bg=PANEL, fg=GRAY).pack(side="left", padx=(4, 4))
wb_fbs_size_combo = ttk.Combobox(
    fbs_filter_row, textvariable=wb_fbs_size_filter_var,
    state="readonly", width=12, values=("Все размеры",)
)
wb_fbs_size_combo.pack(side="left", padx=(0, 6))
wb_fbs_size_combo.bind("<<ComboboxSelected>>", lambda _e: _wb_fbs_refresh_tree())

fbs_blacklist_row = tk.Frame(wb_fbs_frame, bg=PANEL)
fbs_blacklist_row.pack(fill="x", pady=(2, 8))
tk.Button(
    fbs_blacklist_row, text="ЧЁРНЫЙ СПИСОК · ЗАГРУЗИТЬ EXCEL",
    command=wb_fbs_import_blacklist, bg="#8F2638", fg=WHITE,
    relief="flat", padx=12, pady=7
).pack(side="left", padx=(0, 10))
wb_fbs_blacklist_status_var = tk.StringVar(value="Чёрный список не загружен")
tk.Label(
    fbs_blacklist_row, textvariable=wb_fbs_blacklist_status_var,
    bg=PANEL, fg=GRAY, anchor="w"
).pack(side="left", fill="x", expand=True)

tk.Label(wb_fbs_frame, text="Поиск:", bg=PANEL, fg=GRAY).pack(anchor="w")
tk.Entry(wb_fbs_frame, textvariable=wb_fbs_search_var, bg=PANEL_3, fg=WHITE, insertbackground=WHITE, relief="flat").pack(fill="x", pady=(2, 8), ipady=5)
fbs_actions = tk.Frame(wb_fbs_frame, bg=PANEL)
fbs_actions.pack(fill="x", pady=(0, 8))
tk.Button(fbs_actions, text="ИЗМЕНИТЬ ВЫБРАННЫЙ", command=wb_fbs_edit_selected, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=7).pack(side="left", padx=(0, 8))
tk.Button(fbs_actions, text="МАССОВО ДЛЯ ГРУППЫ", command=wb_fbs_bulk_edit, bg=PANEL_3, fg=WHITE, relief="flat", padx=10, pady=7).pack(side="left", padx=(0, 8))
tk.Button(fbs_actions, text="ОТПРАВИТЬ В WB", command=wb_fbs_apply_changes, bg=GREEN, fg="#08120D", relief="flat", padx=12, pady=7).pack(side="left")
tk.Label(wb_fbs_frame, textvariable=wb_fbs_status_var, bg=PANEL, fg=WHITE, anchor="w").pack(fill="x", pady=(2, 2))
tk.Label(wb_fbs_frame, textvariable=wb_fbs_progress_var, bg=PANEL, fg=GRAY, anchor="w").pack(fill="x", pady=(0, 6))
fbs_cols = ("vendorCode", "nmID", "title", "techSize", "wbSize", "chrtId", "amount", "new_amount")
wb_fbs_tree = ttk.Treeview(wb_fbs_frame, columns=fbs_cols, show="headings", height=14)
for col, label, width in [
    ("vendorCode", "Артикул продавца", 135), ("nmID", "nmID", 85), ("title", "Название", 250),
    ("techSize", "Размер продавца ↕", 115), ("wbSize", "Размер WB ↕", 100),
    ("chrtId", "chrtID", 95), ("amount", "Остаток WB ↕", 95), ("new_amount", "Новый остаток ↕", 105)
]:
    wb_fbs_tree.heading(col, text=label, command=lambda c=col: _wb_fbs_sort_by(c))
    wb_fbs_tree.column(col, width=width, anchor="w")
fbs_scroll = ttk.Scrollbar(wb_fbs_frame, orient="vertical", command=wb_fbs_tree.yview)
wb_fbs_tree.configure(yscrollcommand=fbs_scroll.set)
wb_fbs_tree.pack(side="left", fill="both", expand=True)
fbs_scroll.pack(side="right", fill="y")
wb_fbs_tree.bind("<Double-1>", wb_fbs_edit_selected)
wb_fbs_prefix_combo.bind("<<ComboboxSelected>>", lambda _e: _wb_fbs_on_prefix_change())
wb_fbs_search_var.trace_add("write", lambda *_a: _wb_fbs_refresh_tree())

# Register FBS as a real navigation item after its frame has been created.
_add_nav("📦   API WB / Остатки FBS", wb_fbs_frame)

_wb_fbs_load_blacklist_state_safe()
root.after(1800, _wb_fbs_update_indicator)



# Отдельный API-модуль «Цены и скидки» удалён по запросу пользователя.

def _wb_api_startup_autoload():
    """Restore the selected seller's local catalogue only; never call WB on startup."""
    global _wb_api_cards
    try:
        wb_api_update_token_indicator()
        selected = wb_api_account_var.get()
        cached = _wb_api_read_catalog_cache(selected)
        if cached is None:
            _wb_api_cards = {}
            _wb_api_update_refresh_button(None)
            wb_api_status_var.set(f"Активен {selected} · локального каталога пока нет")
            _wb_api_progress_var.set("Каталог загрузится из WB только после ручного нажатия «ОБНОВИТЬ КАТАЛОГ»")
            _wb_api_refresh_tree()
            return
        cards, saved_at = cached
        _wb_api_cards = {str(c["nmID"]): c for c in cards if c.get("nmID") is not None}
        _wb_api_update_refresh_button(saved_at)
        wb_api_status_var.set(f"Активен {selected} · каталог открыт с диска")
        _wb_api_progress_var.set(f"Локальный каталог: {len(_wb_api_cards)} карточек · сохранён {saved_at}")
        _wb_api_refresh_tree()
        log(f"WB API: локальный каталог {selected} открыт без обращения к WB ({len(_wb_api_cards)} карточек)")
    except Exception as exc:
        _wb_api_cards = {}
        wb_api_status_var.set("Ошибка чтения локального каталога WB")
        _wb_api_progress_var.set(str(exc))
        log(f"WB API: ошибка чтения локального каталога: {exc}")


if _wb_require_local_access():
    show_start_screen()
    root.after(250, lambda: paint_widgets(root))
    root.after(1200, lambda: _dashboard_check_chrome_connection())
    root.after(1600, _wb_api_startup_autoload)
    root.mainloop()

