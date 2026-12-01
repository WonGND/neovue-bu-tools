# -*- mode: python ; coding: utf-8 -*-
# Tool B v0.9.3 — LotID 열 너비 · 가운데 정렬 · NG·누락 시트 · OneClick과 같은 화면 · 결과 이름 'BU_Image 정리_날짜_시간' · v0.8.1 복사 폴더 없이 원본에서 바로 자르기 · v0.8 처리 속도(바뀐 이미지만 자르기) · v0.6 공정능력(Cp/Cpk) 시트

from pathlib import Path
import _tkinter
import importlib.util
import sysconfig
from PyInstaller.utils.hooks import collect_data_files

# 실행 위치(현재 폴더)와 상관없이 spec 파일이 있는 폴더를 기준으로 경로를 잡는다
project_dir = Path(SPECPATH).resolve()
common_dir = project_dir.parent / "common"   # v0.6: 공용 모듈(capability, capability_sheet, charts)

# 빌드 전 점검: 빠진 것이 있으면 exe를 만들지 않고 바로 이유를 알려준다
_missing_files = [m + ".py" for m in ("batch", "capability", "capability_sheet", "charts", "ui_style") if not (common_dir / (m + ".py")).exists()]
if _missing_files:
    raise SystemExit("[빌드 중단] common 폴더에 공용 모듈이 없습니다: " + ", ".join(_missing_files)
                     + "\n  압축을 푼 neovue-bu-tools 폴더 구조(BU_LotID·common)를 그대로 두세요.")
_missing_pkgs = [m for m in ("pandas", "openpyxl", "numpy", "matplotlib", "PIL") if importlib.util.find_spec(m) is None]
if _missing_pkgs:
    _pip = {"PIL": "Pillow"}
    raise SystemExit("[빌드 중단] 이 파이썬에 설치되지 않은 패키지: " + ", ".join(_missing_pkgs)
                     + "\n  설치: python -m pip install " + " ".join(_pip.get(m, m) for m in _missing_pkgs)
                     + "\n  빌드: python -m PyInstaller --noconfirm " + Path(SPEC).name)

python_base = Path(sysconfig.get_config_var("base"))
runtime_base = Path(_tkinter.__file__).resolve().parents[1]
tcl_root = python_base / "tcl"
if not (tcl_root / "tcl8.6").exists():
    tcl_root = runtime_base / "tcl"
dll_root = python_base / "DLLs"
if not (dll_root / "_tkinter.pyd").exists():
    dll_root = runtime_base / "DLLs"

binaries = []
for dll_name in ("tcl86t.dll", "tk86t.dll"):
    dll_path = dll_root / dll_name
    if dll_path.exists():
        binaries.append((str(dll_path), "."))

icon_file = project_dir.parent / "BU_LotID" / "neovue_bu_data.ico"
datas = [(str(icon_file), ".")] if icon_file.exists() else []
datas.extend(collect_data_files("tkinter"))

for source, target in (
    (project_dir / "tkinter", "tkinter"),
    (tcl_root / "tcl8.6", "_tcl_data"),
    (tcl_root / "tk8.6", "_tk_data"),
):
    if source.exists():
        datas.append((str(source), target))

a = Analysis(
    [str(project_dir / "BU_organize_gui_v05.py")],
    pathex=[str(project_dir), str(common_dir)],
    binaries=binaries,
    datas=datas,
    hiddenimports=["tkinter", "_tkinter", "BU_organize_one_click_v05", "pandas", "numpy",
                   "matplotlib", "matplotlib.backends.backend_agg", "capability", "capability_sheet", "charts", "ui_style"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib.backends.backend_qtagg", "PyQt5", "PySide6", "scipy",
              # 시작 속도: exe(onefile)는 실행마다 묶인 파일을 전부 풀기 때문에, 이 툴이 쓰지 않는 큰 패키지는 뺌
              # (설치돼 있으면 pandas 등이 자동으로 끌어오는 것들 — 결과 값과 무관)
              "PyQt6", "PySide2", "wx", "gi", "IPython", "jedi", "zmq", "tornado", "notebook",
              "jupyter_client", "jupyter_core", "ipykernel", "pyarrow", "fastparquet", "numba", "llvmlite",
              "sqlalchemy", "psycopg2", "pymysql", "tables", "h5py", "fsspec", "s3fs", "gcsfs", "botocore",
              "boto3", "xlsxwriter", "xlrd", "odf", "pyxlsb", "python_calamine", "pytest", "_pytest",
              "hypothesis", "pandas.tests", "numpy.tests", "matplotlib.tests", "PIL.ImageQt", "docutils", "sphinx"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="NEOVUE_BU_DATA_정리_v0.9.3",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                 # UPX 압축은 실행할 때마다 풀어야 해서 시작이 느려짐
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=[str(icon_file)] if icon_file.exists() else None,
)
