'''
file: utils.py
description: 工具类
author: IYATT-yx
copyright:  Copyright (c) 2026 IYATT-yx.
            Licensed under the MIT License. See LICENSE file in the project root for full license information.
'''
import sys
import os
from pathlib import Path

def isInSysPath(target: Path) -> bool:
    '''判断目标路径是否在sys.path中'''
    target = target.resolve()

    for p in sys.path:
        if not p:
            continue
        try:
            if target == Path(p).resolve():
                return True
        except (FileNotFoundError, OSError):
            continue
    return False

def isInSystemPath(target: Path) -> bool:
    '''判断目标路径是否在系统路径中'''
    target = target.resolve()

    systemPaths = os.environ.get('PATH', '').split(os.pathsep)
    for p in systemPaths:
        if not p.strip():
            continue
        try:
            if target == Path(p).resolve():
                return True
        except (FileNotFoundError, OSError):
            continue
    return False