"""ASC Toolbox Arayüzü - TEK DOSYA (v14 - new_asc_scr_29.py hizalı).

Çalıştır:   python asc_app_v14_fixed.py            (gerçek Stress Toolbox; Windows + Excel + xlwings)
            python asc_app_v14_fixed.py --demo     (sahte toolbox + sentetik FE; Excel gerekmez)
Gereken paketler: PySide6, pandas, numpy, xlwings, openpyxl (h5 yük için: tables)
"""
import json
import os
import re
import sys
import tempfile
import traceback
from dataclasses import dataclass, field

import numpy as np
import pandas as pd


# ==============================================================================
# 1) ŞEMA: modlar ve kolonlar (new_asc_scr_29.py ile hizalı)
# ==============================================================================
MAT_2050 = "2050-T84 (L,LT,45)  (3.0-4.0 in.) "
MAT_7050 = "7050-T7451 (L,LT) (3.0-4.0 in.) "
MAT_TI = "Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) "
MAT_M91_194 = "IM7/M91 194 g/m^2"
MAT_M91_145 = "IM7/M91 145 g/m^2"
MAT_M21 = "AS4c/M21 T2 285 g/m^2"
MATERIALS_DEFAULT = [MAT_2050, MAT_7050, MAT_TI, MAT_M91_194, MAT_M91_145, MAT_M21]
PLY_T_MM = {MAT_M91_194: 0.184, MAT_M91_145: 0.132, MAT_M21: 0.31}
COMPOSITE_HINTS = ("im7", "m91", "as4", "m21", "carbon", "glass", "kevlar", "aramid", "composite", "prepreg", "g/m")

PROFILES = ["Single sided", "Double sided"]
METALLIC = {MAT_2050, MAT_7050, MAT_TI}
FE_WEB = "FE'den"

# Geçici olarak devre dışı bırakılan modlar (COH, SDWCH, ILSS); DADTS_W / DADTS_B tamamen kaldırıldı
EXCLUDED_MODES = ("COH", "SDWCH_E", "SDWCH_P", "ILSS")
LEGACY_MODE_ALIASES = {"UnnStr": "UNTCHD", "ResStrEd": "ERES", "ResStrTr": "TRES"}


def _norm_mat(mat) -> str:
    return " ".join(str(mat or "").strip().split()).lower()


def _ply_t_mm(material):
    key = _norm_mat(material)
    for k, v in PLY_T_MM.items():
        if _norm_mat(k) == key:
            return v
    return None


def is_composite_material(material) -> bool:
    s = _norm_mat(material)
    if not s:
        return False
    if _ply_t_mm(material) is not None:
        return True
    return any(h in s for h in COMPOSITE_HINTS)


def ply_split(n):
    """Toplam ply sayısını 4 gruba böler (fazlalık ilk gruplara): 30 -> 8/8/7/7, 21 -> 6/5/5/5."""
    n = max(int(round(float(n))), 0)
    q, r = divmod(n, 4)
    return [q + (1 if i < r else 0) for i in range(4)]


def ply_split_arr(N):
    N = np.maximum(np.round(np.asarray(N, float)).astype(int), 0)
    q, r = N // 4, N % 4
    return [q + (i < r).astype(int) for i in range(4)]


@dataclass
class Col:
    name: str
    kind: str = "in"
    dtype: str = "str"            # str | float | int
    choices: tuple = ()
    default: object = ""
    required: bool = False
    tip: str = ""
    label: str = ""


@dataclass
class Mode:
    key: str
    title: str
    cols: list
    tb_sheet: str
    tb_in_cell: str
    tb_in_cols: list
    tb_out: tuple
    out_names: list
    load_col: str
    fe_source: str                # 'bar_all' | 'bar_avg' | 'shell_all' | 'shell_avg' | 'shell_avg_buck' | 'shell_avg_eres'
    fe_key_h5: str
    load_regime: str = "all"      # 'all' | 'avg_asis' | 'avg_ideal'
    int_cols: list = field(default_factory=list)
    retry_text: str = ""
    chunk: int = 5000
    thk_kind: str = ""            # 'crpl' | 'plies' | 'strcon' | ''
    ply_cols: list = field(default_factory=list)
    res_load_col: str = ""
    fill_src: str = "bar"
    out_labels: dict = field(default_factory=dict)
    out_idx: tuple = ()
    nan_retry_col: int = -1

    @property
    def col_names(self):
        return [c.name for c in self.cols]

    def col(self, name):
        for c in self.cols:
            if c.name == name:
                return c
        raise KeyError(name)


def _plies(prefix="", suffix=""):
    return [Col(f"{prefix}n{i} (ply{i}){suffix}", dtype="int", default=0) for i in range(1, 5)]


# ----------------------------------------------------------------- Failure mode seçimi ve Property tabloları
# new_asc_scr_29.py aktif mod sırası (DADTS_W / DADTS_B kaldırıldı; COH / ILSS / SDWCH hariç tutuldu)
FM_WEB = [
    ("MtrStr", "MtrStr (Material Strength)"),
    ("StrCon", "StrCon (Stress Concentration)"),
    ("IrB2D", "IrB 2D (Interrivet)"),
    ("BuckOns", "BuckOns (Buckling Onset)"),
    ("UNTCHD", "UNTCHD (Unnotched Strength)"),
    ("ERES", "ERES (Edge Residual Strength)"),
    ("TRES", "TRES (Transverse Residual Strength)"),
]
FM_BAR = [
    ("BarStr", "BarStr (Bar Strength)"),
    ("IrB1D", "IrB 1D (Interrivet)"),
    ("Crpl", "Crpl (Crippling)"),
    ("LocBuck", "LocBuck (Local Buckling)"),
]
FM_YES, FM_NO = "Evet", "Hayır"


def _fm_input_cols(spec):
    return [Col(k, "in", "str", choices=(FM_YES, FM_NO), default=FM_YES, label=l) for k, l in spec]


BAR_INPUT = [
    Col("Property ID", "id", "int", required=True),
    Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True),
    Col("Width [mm]", dtype="float", required=True),
    Col("t [mm]", dtype="float", required=True),
    Col("Bar profile", choices=tuple(PROFILES), default=PROFILES[0], required=True),
] + _fm_input_cols(FM_BAR)

WEB_INPUT = [
    Col("Property ID", "id", "int", required=True),
    Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True),
    Col("t [mm]", dtype="float"),
    Col("ply1", dtype="int", default=0),
    Col("ply2", dtype="int", default=0),
    Col("ply3", dtype="int", default=0),
    Col("ply4", dtype="int", default=0),
    Col("Panel Length X", dtype="float", tip="H5'ten otomatik okunabilir; Buckling Onset a (mm) sütununa aktarılır."),
    Col("Panel Length Y", dtype="float", tip="H5'ten otomatik okunabilir; Buckling Onset b (mm) sütununa aktarılır."),
    Col("Radius of Curvature X", dtype="float", tip="H5'ten otomatik okunabilir; Buckling Onset Rx (mm) ve ERES Curvature sütununa aktarılır."),
    Col("Radius of Curvature Y", dtype="float", tip="H5'ten otomatik okunabilir; Buckling Onset Ry (mm) sütununa aktarılır."),
    Col("X1 Bar", dtype="int", tip="Web'in X yönündeki 1. komşu bar Property ID'si (boş olabilir)"),
    Col("X2 Bar", dtype="int", tip="X yönündeki 2. komşu bar (boş olabilir)"),
    Col("Y1 Bar", dtype="int", tip="Y yönündeki 1. komşu bar (boş olabilir)"),
    Col("Y2 Bar", dtype="int", tip="Y yönündeki 2. komşu bar (boş olabilir)"),
] + _fm_input_cols(FM_WEB)

# ----------------------------------------------------------------- Stress Concentration (StrCon - Web)
_STRCON_IN = [
    "Hole Geometry", "Dhole", "Dhole 2", "Hc / angle", "Length", "Width", "Sx", "Sy", "Sxy", "Allowable"
]
STRESS_CONCENTRATION = Mode(
    key="StrCon", title="Stress Concentration",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True),
         Col("t [mm]", dtype="float", required=True),
         Col("Hole Geometry", choices=("Open Hole", "Filled Hole", "Countersunk Hole"), default="Open Hole", required=True),
         Col("Dhole", dtype="float", default=6.35, required=True),
         Col("Dhole 2", dtype="float", default=0.0),
         Col("Hc / angle", dtype="float", default=0.0),
         Col("Length", dtype="float", default=200.0, required=True),
         Col("Width", dtype="float", default=100.0, required=True),
         Col("Temperature (°C)", dtype="float", tip="Boş: FE yükünden okunur. Dolu: sabit sıcaklık kullanılır."),
         Col("Allowable", dtype="float", tip="Boş: Malzeme DB'den (Material + Temperature) otomatik çekilir."),
         Col("Sx", dtype="float", tip="Boş: FE (ELFORCE_SHELL_COMBINED) N/M'den Z1/Z2 kritik yüzey gerilmesi hesaplanır."),
         Col("Sy", dtype="float"),
         Col("Sxy", dtype="float"),
         Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Open Hole Stress Calculation", tb_in_cell="C20",
    tb_in_cols=_STRCON_IN, tb_out=("AE", "AE", 10),
    out_names=["RF", "Peak Stress", "Kt", "Sx", "Sy", "Sxy", "Allowable"],
    load_col="Sx", res_load_col="Peak Stress",
    fe_source="shell_all", fe_key_h5="ELFORCE_SHELL_COMBINED",
    load_regime="all",
    thk_kind="strcon",
    fill_src="web",
)

# ----------------------------------------------------------------- Crippling (Bar)
_CRPL_IN = (
    ["Material", "Section", "Type"]
    + [f"b{i} (mm)" for i in range(1, 6)]
    + [f"t{i} (mm)" for i in range(1, 6)]
    + ["R (mm)", "Allowable basis", "Axial Load on the Section (N)"]
)
CRIPPLING = Mode(
    key="Crpl", title="Crippling",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Bar profile", choices=tuple(PROFILES), default=PROFILES[0], required=True),
         Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True),
         Col("Section", choices=("Single Flange",), default="Single Flange", required=True),
         Col("Type", choices=("Machined/Extrusion",), default="Machined/Extrusion", required=True)]
        + [Col("b1 (mm)", dtype="float", required=True)]
        + [Col(f"b{i} (mm)", dtype="float", default=0.0) for i in range(2, 6)]
        + [Col("t1 (mm)", dtype="float", required=True)]
        + [Col(f"t{i} (mm)", dtype="float", default=0.0) for i in range(2, 6)]
        + [Col("R (mm)", dtype="float", default=0.0),
           Col("Allowable basis", choices=("A", "B"), default="B", required=True),
           Col("Axial Load on the Section (N)", dtype="float",
               tip="Boş: FE yükü kullanılır (ALL Bar). Dolu: FE okunmaz, bu değer toolbox'a aynen gider.")]
        + [Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Metallic Crippling-Automation", tb_in_cell="B9",
    tb_in_cols=_CRPL_IN, tb_out=("R", "Z", 9),
    out_names=["RF", "Remarks", "Applied Stress", "Fcc", "Fcc1", "Fcc2", "Fcc3", "Fcc4", "Fcy"],
    load_col="Axial Load on the Section (N)", fe_source="bar_all", fe_key_h5="ELFORCE_BAR_COMBINED",
    load_regime="all",
    retry_text="Unknown Error in function RF_Metallic_Crippling", thk_kind="crpl",
)

# ----------------------------------------------------------------- Interrivet (1D ve 2D ayrı sekmeler)
_IRB_IN = (
    ["Pin Specification", "Plate Material"]
    + [f"n{i} (ply{i})" for i in range(1, 5)]
    + [f"ply angle{i} (°)" for i in range(1, 5)]
    + ["aoff (°)", "Rivet pitch (mm)", "Strength Calculation", "Applied Nx (N/mm)"]
)
_IRB_OUT_NAMES = ["RF", "Cir, buckling coefficient", "Inter Rivet Buckling Allowable (MPa)",
                  "B-Value Knock-Down Factor", "Plate Thickness"]

INTERRIVET_1D = Mode(
    key="IrB1D", title="Interrivet Buckling (1D)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Pin Specification", choices=("HST 756", "NAS1151E-1158E"), default="NAS1151E-1158E", required=True),
         Col("Plate Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True)]
        + _plies()
        + [Col("ply angle1 (°)", dtype="float", default=0.0), Col("ply angle2 (°)", dtype="float", default=45.0),
           Col("ply angle3 (°)", dtype="float", default=-45.0), Col("ply angle4 (°)", dtype="float", default=90.0),
           Col("aoff (°)", dtype="float", default=0.0),
           Col("Rivet pitch (mm)", dtype="float", default=50.0, required=True),
           Col("Strength Calculation", choices=("Head side", "Tail side"), default="Tail side", required=True),
           Col("Applied Nx (N/mm)", dtype="float",
               tip="Boş: FE yükünden (ELFORCE_BAR_COMBINED, Width/Bar profile Bar Input'tan). Dolu: FE okunmaz."),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Interrivet Buckling-Automation", tb_in_cell="B9",
    tb_in_cols=_IRB_IN, tb_out=("P", "T", 9),
    out_names=_IRB_OUT_NAMES,
    load_col="Applied Nx (N/mm)", fe_source="bar_all", fe_key_h5="ELFORCE_BAR_COMBINED",
    load_regime="all",
    int_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    thk_kind="plies", ply_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    fill_src="bar",
)

INTERRIVET_2D = Mode(
    key="IrB2D", title="Interrivet Buckling (2D)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Pin Specification", choices=("HST 756", "NAS1151E-1158E"), default="HST 756", required=True),
         Col("Plate Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True)]
        + _plies()
        + [Col("ply angle1 (°)", dtype="float", default=0.0), Col("ply angle2 (°)", dtype="float", default=45.0),
           Col("ply angle3 (°)", dtype="float", default=-45.0), Col("ply angle4 (°)", dtype="float", default=90.0),
           Col("aoff (°)", dtype="float", default=0.0),
           Col("Rivet pitch (mm)", dtype="float", default=50.0, required=True),
           Col("Strength Calculation", choices=("Head side", "Tail side"), default="Head side", required=True),
           Col("Applied Nx (N/mm)", dtype="float",
               tip="Boş: FE yükünden (ELFORCE_SHELL_COMBINED). Dolu: FE okunmaz, aynen toolbox'a gider."),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Interrivet Buckling-Automation", tb_in_cell="B9",
    tb_in_cols=_IRB_IN, tb_out=("P", "T", 9),
    out_names=_IRB_OUT_NAMES,
    load_col="Applied Nx (N/mm)", fe_source="shell_all", fe_key_h5="ELFORCE_SHELL_COMBINED",
    load_regime="all",
    int_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    thk_kind="plies", ply_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    fill_src="web",
)

# ----------------------------------------------------------------- Local Buckling (Bar)
_LB_N1 = [f"n{i} (ply{i})" for i in range(1, 5)]
_LB_N2 = [f"M2 n{i} (ply{i})" for i in range(1, 5)]
_LB_IN = (
    ["Unloaded edges", "Loaded edges", "a (mm)", "b (mm)", "Nx, flange (N/mm)", "Nx, web (N/mm)",
     "Transverse Shear Effect", "Stiffener Type", "Web height (mm)", "Material 1", "Material 2"]
    + _LB_N1 + _LB_N2 + ["Axial Load on the Section (N)"]
)
LOCAL_BUCKLING = Mode(
    key="LocBuck", title="Local Buckling",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Bar profile", choices=tuple(PROFILES), default=PROFILES[0], required=True),
         Col("Unloaded edges", choices=("One Edge Free / Other SS",), default="One Edge Free / Other SS", required=True),
         Col("Loaded edges", choices=("Simply Supported",), default="Simply Supported", required=True),
         Col("a (mm)", dtype="float", required=True),
         Col("b (mm)", dtype="float", required=True),
         Col("Nx, flange (N/mm)", dtype="float", tip="Boş: Axial/b. Dolu: sabit değer olarak toolbox'a gider."),
         Col("Nx, web (N/mm)", dtype="float", default=0.0),
         Col("Transverse Shear Effect", choices=("NO", "YES"), default="NO", required=True),
         Col("Stiffener Type", choices=("T or Integral Section Web",), default="T or Integral Section Web", required=True),
         Col("Web height (mm)", default="50", required=True),
         Col("Material 1", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True),
         Col("Material 2", choices=tuple(MATERIALS_DEFAULT), default=MAT_TI, required=True)]
        + [Col(n, dtype="int", default=0, required=True) for n in _LB_N1]
        + [Col(n, dtype="int", default=4, required=True) for n in _LB_N2]
        + [Col("Axial Load on the Section (N)", dtype="float",
               tip="Boş: FE yükü (AVG Idealized). Dolu: FE okunmaz, aynen toolbox'a gider."),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Local Buckling-Automation", tb_in_cell="B10",
    tb_in_cols=_LB_IN, tb_out=("V", "AG", 10),
    out_names=["RF", "Nx,critical (One edge free one edge SS)", "Nx,critical (Elastically Clamped)",
               "Nx,critical (Simply Supported)", "Cbv", "Remarks", "Nx,critical (Simply Supported) 2",
               "σxcritical (One edge free one edge SS)", "σxcritical (Elastically Clamped)",
               "σxcritical (Simply Supported)"],
    out_idx=(0, 1, 2, 3, 4, 5, 6, 7, 8, 9),
    load_col="Axial Load on the Section (N)", fe_source="bar_avg", fe_key_h5="ELFORCE_BAR_COMBINED_AVERAGE",
    load_regime="avg_ideal",
    int_cols=_LB_N1 + _LB_N2,
    thk_kind="plies", ply_cols=_LB_N1,
)

# ----------------------------------------------------------------- Buckling Onset (Ritz - Web)
def _bo_plies(tag):
    return [Col(f"n{i} {tag} (ply{i})", dtype="int", default=0) for i in range(1, 5)]


def _bo_edge(ax):
    return ([Col(f"{ax} Stiffener Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050),
             Col(f"{ax} Stiffener Type"),
             Col(f"{ax} Flange Definition for Restrained Condition"), Col(f"{ax} Flange Width (mm)", dtype="float")]
            + _bo_plies("f" + ax.lower()) + [Col(f"{ax} Web Width (mm)", dtype="float")] + _bo_plies("w" + ax.lower()))


_BO_IN = (
    ["X Boundary Condition", "Y Boundary Condition", "Edge Restraint Definition",
     "Rotational Edge Fixity X (N/mm)", "Rotational Edge Fixity Y (N/mm)"]
    + ["X Stiffener Material", "X Stiffener Type", "X Flange Definition for Restrained Condition", "X Flange Width (mm)"]
    + [f"n{i} fx (ply{i})" for i in range(1, 5)] + ["X Web Width (mm)"] + [f"n{i} wx (ply{i})" for i in range(1, 5)]
    + ["Y Stiffener Material", "Y Stiffener Type", "Y Flange Definition for Restrained Condition", "Y Flange Width (mm)"]
    + [f"n{i} fy (ply{i})" for i in range(1, 5)] + ["Y Web Width (mm)"] + [f"n{i} wy (ply{i})" for i in range(1, 5)]
    + ["Percent Fixity", "a (mm)", "b (mm)", "Rx (mm)", "Ry (mm)",
       "Load Case Name", "NxU", "NxL", "NyU", "NyL", "Nxy", "Dhole (mm)", "Material", "n1", "n2", "n3", "n4", "aoff"]
)
BUCKLING_ONSET = Mode(
    key="BuckOns", title="Buckling Onset (Ritz)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Web geometrisi", choices=("Girdi", FE_WEB), default="Girdi", required=True,
             tip="Girdi: X/Y web ölçüleri ve ply'lar tablodan. FE'den: FE'deki panel/stiffener geometrisinden.")]
        + [Col("X Boundary Condition", required=True), Col("Y Boundary Condition", required=True),
           Col("Edge Restraint Definition", required=True),
           Col("Rotational Edge Fixity X (N/mm)", dtype="float"), Col("Rotational Edge Fixity Y (N/mm)", dtype="float")]
        + _bo_edge("X") + _bo_edge("Y")
        + [Col("Percent Fixity", dtype="float"), Col("a (mm)", dtype="float", required=True),
           Col("b (mm)", dtype="float", required=True), Col("Rx (mm)", dtype="float"), Col("Ry (mm)", dtype="float"),
           Col("Dhole (mm)", dtype="float"), Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_2050, required=True)]
        + [Col(f"n{i}", dtype="int", default=0, required=True) for i in range(1, 5)]
        + [Col("aoff", dtype="float", default=0.0),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Panel Buckling Ritz-Autom", tb_in_cell="B11", tb_in_cols=_BO_IN, tb_out=("", "", 0),
    out_names=["RF", "NxU Critical (N/mm)", "NyU Critical (N/mm)", "Nxy Critical (N/mm)", "Hole Reduction Factor"],
    load_col="", res_load_col="NxU", fe_source="shell_avg_buck", fe_key_h5="ELFORCE_SHELL_COMBINED_AVERAGE",
    load_regime="avg_ideal",
    int_cols=[c for c in _BO_IN if (" fx (" in c or " wx (" in c or " fy (" in c or " wy (" in c)] + ["n1", "n2", "n3", "n4"],
    fill_src="web", thk_kind="plies", ply_cols=["n1", "n2", "n3", "n4"],
)

# ----------------------------------------------------------------- Composite Unnotched Strength (UNTCHD - Web)
# new_asc_scr_29.py: ELFORCE_SHELL_COMBINED (ALL), sheet 'Unnotched Strength - Automation', B9, out T9:Y (cols 1..4)
_UNTCHD_IN = (
    ["Material"]
    + [f"n{i} (ply{i})" for i in range(1, 5)]
    + ["ply angle1 (°)", "ply angle2 (°)", "ply angle3 (°)", "ply angle4 (°)",
       "aoff (°)", "Temperature (°C)", "Environment",
       "Nx (N/mm)", "Ny (N/mm)", "Nxy (N/mm)", "Mx (N.mm/mm)", "My (N.mm/mm)", "Mxy (N.mm/mm)"]
)
UNNOTCHED_STRENGTH = Mode(
    key="UNTCHD", title="Unnotched Strength (UNTCHD)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_M91_194, required=True)]
        + _plies()
        + [Col("ply angle1 (°)", dtype="float", default=0.0),
           Col("ply angle2 (°)", dtype="float", default=45.0),
           Col("ply angle3 (°)", dtype="float", default=-45.0),
           Col("ply angle4 (°)", dtype="float", default=90.0),
           Col("aoff (°)", dtype="float", default=0.0),
           Col("Temperature (°C)", dtype="float", tip="Boş: FE'den okunur ve [-55, 130] °C aralığına sınırlandırılır."),
           Col("Environment", choices=("HW", "RTD", "CD"), default="HW", required=True),
           Col("Nx (N/mm)", dtype="float", tip="Boş: FE yükü (ELFORCE_SHELL_COMBINED). Dolu: manuel yük gider."),
           Col("Ny (N/mm)", dtype="float"),
           Col("Nxy (N/mm)", dtype="float"),
           Col("Mx (N.mm/mm)", dtype="float"),
           Col("My (N.mm/mm)", dtype="float"),
           Col("Mxy (N.mm/mm)", dtype="float"),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Unnotched Strength - Automation", tb_in_cell="B9",
    tb_in_cols=_UNTCHD_IN, tb_out=("T", "Y", 9),
    out_names=["RF", "Failure Type", "Cen", "Cbv"],
    out_idx=(1, 2, 3, 4),
    nan_retry_col=1,
    load_col="Nx (N/mm)", fe_source="shell_all", fe_key_h5="ELFORCE_SHELL_COMBINED",
    load_regime="all",
    int_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    thk_kind="plies", ply_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    fill_src="web",
)

# ----------------------------------------------------------------- Composite Edge Residual Strength (ERES - Web)
# new_asc_scr_29.py: ELFORCE_SHELL_COMBINED_AVERAGE (AVG As-Is), sheet 'Edge Residual Str-Autom', B9, out R9:AF
_ERES_IN = (
    ["Material"]
    + [f"n{i} (ply{i})" for i in range(1, 5)]
    + ["ply angle1 (°)", "ply angle2 (°)", "ply angle3 (°)", "ply angle4 (°)",
       "aoff (°)", "Temperature (°C)", "Environment", "Curvature",
       "Nx Average", "Ny Average", "Nxy Average"]
)
EDGE_RESIDUAL_STR = Mode(
    key="ERES", title="Edge Residual Strength (ERES)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_M91_194, required=True)]
        + _plies()
        + [Col("ply angle1 (°)", dtype="float", default=0.0),
           Col("ply angle2 (°)", dtype="float", default=45.0),
           Col("ply angle3 (°)", dtype="float", default=-45.0),
           Col("ply angle4 (°)", dtype="float", default=90.0),
           Col("aoff (°)", dtype="float", default=0.0),
           Col("Temperature (°C)", dtype="float", tip="Boş: FE'den okunur ve [-55, 130] °C aralığına sınırlandırılır."),
           Col("Environment", choices=("HW", "RTD", "CD"), default="HW", required=True),
           Col("Curvature", dtype="float", default=1e7, tip="0 girilirse otomatik 1e7 alınır."),
           Col("Nx Average", dtype="float", tip="Boş: FE yükü (ELFORCE_SHELL_COMBINED_AVERAGE As-Is). Dolu: manuel yük gider."),
           Col("Ny Average", dtype="float"),
           Col("Nxy Average", dtype="float"),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="Edge Residual Str-Autom", tb_in_cell="B9",
    tb_in_cols=_ERES_IN, tb_out=("R", "AF", 9),
    out_names=[
        "RF", "Critical Direction", "Compression Strain Allowable", "Tension Strain Allowable",
        "Cthickness", "Clayup", "Ccurvature", "Cdetectability", "Cen", "Cbv",
        "Applied Strain exx", "Applied Strain eyy", "Applied Strain gxy",
    ],
    out_idx=(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14),
    nan_retry_col=1,
    load_col="Nx Average", fe_source="shell_avg", fe_key_h5="ELFORCE_SHELL_COMBINED_AVERAGE",
    load_regime="avg_asis",
    int_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    thk_kind="plies", ply_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    fill_src="web",
)

# ----------------------------------------------------------------- Composite Transverse Residual Strength (TRES - Web)
# new_asc_scr_29.py: ELFORCE_SHELL_COMBINED_AVERAGE (AVG As-Is), sheet 'TR Residual Str. - Automation', B9, out AA9:AT
_TRES_IN = (
    ["Material"]
    + [f"n{i} (ply{i})" for i in range(1, 5)]
    + ["ply angle1 (°)", "ply angle2 (°)", "ply angle3 (°)", "ply angle4 (°)",
       "aoff (°)", "Temperature (°C)", "Environment",
       "Elastic Modulus", "Panel Width (mm)", "Stiffener Flange Width (mm)",
       "Impactor Diameter (mm)", "Impactor Material", "Impact Energy (J)", "Cut-off Dent Depth (mm)",
       "Nx Average", "Ny Average", "Nxy Average", "Mx Average", "My Average", "Mxy Average"]
)
TRANSVERSE_RESIDUAL_STR = Mode(
    key="TRES", title="Transverse Residual Strength (TRES)",
    cols=(
        [Col("Property ID", "id", "int", required=True),
         Col("Material", choices=tuple(MATERIALS_DEFAULT), default=MAT_M91_194, required=True)]
        + _plies()
        + [Col("ply angle1 (°)", dtype="float", default=0.0),
           Col("ply angle2 (°)", dtype="float", default=45.0),
           Col("ply angle3 (°)", dtype="float", default=-45.0),
           Col("ply angle4 (°)", dtype="float", default=90.0),
           Col("aoff (°)", dtype="float", default=0.0),
           Col("Temperature (°C)", dtype="float", tip="Boş: FE'den okunur ve [-55, 130] °C aralığına sınırlandırılır."),
           Col("Environment", choices=("HW", "RTD", "CD"), default="HW", required=True),
           Col("Elastic Modulus", dtype="float", default=70000.0, required=True),
           Col("Panel Width (mm)", dtype="float", default=200.0, required=True),
           Col("Stiffener Flange Width (mm)", dtype="float", default=30.0, required=True),
           Col("Impactor Diameter (mm)", dtype="float", default=16.0, required=True),
           Col("Impactor Material", choices=("Steel", "Aluminum", "Titanium"), default="Steel", required=True),
           Col("Impact Energy (J)", dtype="float", default=35.0, required=True),
           Col("Cut-off Dent Depth (mm)", dtype="float", default=0.3, required=True),
           Col("Nx Average", dtype="float", tip="Boş: FE yükü (ELFORCE_SHELL_COMBINED_AVERAGE As-Is). Dolu: manuel yük gider."),
           Col("Ny Average", dtype="float"),
           Col("Nxy Average", dtype="float"),
           Col("Mx Average", dtype="float"),
           Col("My Average", dtype="float"),
           Col("Mxy Average", dtype="float"),
           Col("Min RF", "calc", "float"), Col("Kritik Subcase", "calc"), Col("Durum", "calc")]
    ),
    tb_sheet="TR Residual Str. - Automation", tb_in_cell="B9",
    tb_in_cols=_TRES_IN, tb_out=("AA", "AT", 9),
    out_names=["RF", "Failure Direction", "Applied exx", "Applied eyy", "Applied gxy"],
    out_idx=(3, 4, 6, 7, 8),
    nan_retry_col=1,
    load_col="Nx Average", fe_source="shell_avg", fe_key_h5="ELFORCE_SHELL_COMBINED_AVERAGE",
    load_regime="avg_asis",
    int_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    thk_kind="plies", ply_cols=[f"n{i} (ply{i})" for i in range(1, 5)],
    fill_src="web",
)

MODES = {
    m.key: m
    for m in (
        STRESS_CONCENTRATION,
        INTERRIVET_2D,
        BUCKLING_ONSET,
        UNNOTCHED_STRENGTH,
        EDGE_RESIDUAL_STR,
        TRANSVERSE_RESIDUAL_STR,
        INTERRIVET_1D,
        CRIPPLING,
        LOCAL_BUCKLING,
    )
}

# ----------------------------------------------------------------- Summary sayfaları
SUM_MODES = {"web": [k for k, _ in FM_WEB], "bar": [k for k, _ in FM_BAR]}


def summary_cols(kind):
    cols = [Col("Property ID", "calc", "int"), Col("Thickness [mm]", "in", "float"),
            Col("Critical RF", "calc", "float"), Col("Critical Failure Mode", "calc"), Col("Critical Loadcase", "calc"), Col("PSRFC Durum", "calc")]
    for m in SUM_MODES[kind]:
        cols += [Col(f"{m} RF", "calc", "float"), Col(f"{m} Loadcase", "calc"), Col(f"{m} Thickness", "calc", "float")]
    return cols


# ==============================================================================
# 2) STRESS TOOLBOX KÖPRÜSÜ (new_asc_scr_29.py ile hizalı)
# ==============================================================================
class ExcelToolbox:
    def __init__(self, path, fast_calc=False, visible=False, ritz_dir="", read_only=True):
        self.path, self.fast_calc, self.visible = path, fast_calc, visible
        self.ritz_dir, self.read_only = ritz_dir, read_only
        self.app = self.wb = None

    def __enter__(self):
        import xlwings as xw
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass
        self.app = xw.App(visible=self.visible, add_book=False)
        self.app.display_alerts = False
        self.app.screen_updating = False
        if self.fast_calc:
            self.app.api.Calculation = -4135
        self.wb = self.app.books.open(self.path, update_links=False, read_only=self.read_only)
        return self

    def __exit__(self, *exc):
        try:
            if self.fast_calc:
                self.app.api.Calculation = -4105
            self.wb.close()
        finally:
            self.app.quit()

    @staticmethod
    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s).lower())

    def _sheet(self, mode):
        want = self._norm(mode.tb_sheet)
        names = [s.name for s in self.wb.sheets]
        for n in names:
            if self._norm(n) == want:
                return self.wb.sheets[n]
        for n in names:
            nn = self._norm(n)
            if nn.startswith(want) or want.startswith(nn) or (len(want) > 8 and nn[:len(want) - 3] == want[:len(want) - 3]):
                return self.wb.sheets[n]
        raise KeyError(f"Toolbox'ta sheet bulunamadı: '{mode.tb_sheet}'. Mevcut sheet'ler: {names}")

    def run(self, mode, matrix: list, progress=None) -> np.ndarray:
        if mode.key == "BuckOns":
            return self._run_ritz(mode, matrix, progress)
        if mode.key == "StrCon":
            return self._run_strcon(mode, matrix, progress)
        ws = self._sheet(mode)
        c1, c2, r0 = mode.tb_out
        out = []
        n = len(matrix)
        for s in range(0, n, mode.chunk):
            part = matrix[s:s + mode.chunk]
            ws.range(mode.tb_in_cell).value = part
            ws.api.Calculate()
            rng = f"{c1}{r0}:{c2}{r0 + len(part) - 1}"
            vals = ws.range(rng).options(ndim=2).value
            if mode.retry_text:
                for _ in range(10):
                    if not any(mode.retry_text in str(v) for row in vals for v in row if isinstance(v, str)):
                        break
                    ws.api.Calculate()
                    vals = ws.range(rng).options(ndim=2).value
            if mode.nan_retry_col >= 0:
                for _ in range(10):
                    arr_chk = np.array(vals, dtype=object)
                    if arr_chk.ndim == 2 and arr_chk.shape[1] > mode.nan_retry_col:
                        if not pd.isnull(list(arr_chk[:, mode.nan_retry_col])).any():
                            break
                    ws.api.Calculate()
                    vals = ws.range(rng).options(ndim=2).value
            if mode.out_idx:
                vals = [[row[idx] for idx in mode.out_idx] for row in vals]
            out.extend(vals)
            if progress:
                progress(min(s + mode.chunk, n), n)
        return np.array(out, dtype=object)

    def _run_strcon(self, mode, matrix, progress) -> np.ndarray:
        """new_asc_scr_29.py StrCon tek-satır döngüsü: Open Hole Stress Calculation C20..C33 -> AE10, AE11."""
        ws = self._sheet(mode)
        cols = mode.tb_in_cols
        idx_geom = cols.index("Hole Geometry")
        idx_dh1 = cols.index("Dhole")
        idx_dh2 = cols.index("Dhole 2")
        idx_hc = cols.index("Hc / angle")
        idx_len = cols.index("Length")
        idx_wid = cols.index("Width")
        idx_sx = cols.index("Sx")
        idx_sy = cols.index("Sy")
        idx_sxy = cols.index("Sxy")
        idx_allow = cols.index("Allowable") if "Allowable" in cols else -1

        out = []
        n = len(matrix)
        for i, row in enumerate(matrix):
            ws.range("C27").value = row[idx_len]
            ws.range("C28").value = row[idx_wid]
            ws.range("C31").value = row[idx_sx]
            ws.range("C32").value = row[idx_sy]
            ws.range("C33").value = row[idx_sxy]
            ws.range("C20").value = row[idx_geom]
            ws.range("C22").value = row[idx_dh1]
            ws.range("C23").value = row[idx_dh2]
            ws.range("C24").value = row[idx_hc]
            ws.api.Calculate()
            peak_stress = ws.range("AE10").value
            kt_val = ws.range("AE11").value
            allow = row[idx_allow] if idx_allow >= 0 else None
            try:
                ps_f = abs(float(peak_stress))
                al_f = float(allow)
                if np.isfinite(al_f) and al_f > 0 and np.isfinite(ps_f):
                    rf_val = al_f / ps_f if ps_f else np.inf
                else:
                    rf_val = np.nan
            except (TypeError, ValueError):
                rf_val = np.nan
            out.append([rf_val, peak_stress, kt_val, row[idx_sx], row[idx_sy], row[idx_sxy], allow])
            if progress and ((i + 1) % 25 == 0 or i + 1 == n):
                progress(i + 1, n)
        return np.array(out, dtype=object)

    def _run_ritz(self, mode, matrix, progress):
        import subprocess
        wb_path = os.path.normpath(self.path)
        ritz_dir = os.path.normpath(self.ritz_dir) if self.ritz_dir else os.path.dirname(wb_path)
        exe_path = os.path.join(ritz_dir, "Ritz_batch.exe")
        if not os.path.isfile(exe_path):
            raise FileNotFoundError(f"Ritz_batch.exe bulunamadı: {exe_path}")

        ws = self._sheet(mode)
        try:
            stdir = wb_path[:wb_path.rindex("TF-X")]
        except ValueError:
            stdir = os.path.dirname(wb_path) + os.sep

        out, n = [], len(matrix)
        for s in range(0, n, 5000):
            part = matrix[s:s + 5000]
            ws.range("B12", "AX5099").clear_contents()
            ws.range("AY12", "DW5099").clear_contents()
            if len(part) + 8 > 9:
                ws.range("AY11", "DW11").copy(ws.range("AY12", "DW" + str(len(part) + 10)))
            ws.range("M2").value = stdir
            ws.range(mode.tb_in_cell).value = part
            prev_calc = self.app.api.Calculation
            self.app.api.Calculation = -4105
            ws.api.Calculate()
            self.wb.save()
            self.app.api.Calculation = prev_calc

            # Excel dosya kilidini kaldırmak için wb'yi kapat, batch sonrası tekrar aç
            self.wb.close()
            csv_path = os.path.join(ritz_dir, "Ritz_Buckling_Autom.csv")
            old_stamp = os.stat(csv_path).st_mtime_ns if os.path.isfile(csv_path) else None
            try:
                args = [
                    exe_path, wb_path, "8", "Batch",
                    "0", "0", "0", "0", "0", "0", "0", "0", "0",
                    "8", "0", "0", "0", "0", "0",
                ]
                proc = subprocess.run(args, cwd=ritz_dir, capture_output=True, text=True, check=False)
            finally:
                self.wb = self.app.books.open(wb_path, update_links=False, read_only=self.read_only)
                ws = self._sheet(mode)

            if proc.returncode != 0:
                raise RuntimeError(f"Ritz batch başarısız: {proc.returncode}\n{proc.stderr or proc.stdout}")
            if os.path.isfile(csv_path) and os.stat(csv_path).st_mtime_ns == old_stamp:
                raise RuntimeError("Ritz batch yeni çıktı üretmedi.")
            if not os.path.isfile(csv_path):
                err = (proc.stderr or proc.stdout or "").strip()
                raise FileNotFoundError(
                    f"Ritz çıktı dosyası oluşmadı: {csv_path}"
                    + (f"\nRitz_batch çıktısı:\n{err}" if err else "")
                )
            df = pd.read_csv(csv_path, sep=",")
            if len(df) < len(part):
                err = (proc.stderr or proc.stdout or "").strip()
                raise ValueError(
                    f"Ritz çıktısı eksik: {len(df)} satır, beklenen {len(part)} ({csv_path})"
                    + (f"\nRitz_batch çıktısı:\n{err}" if err else "")
                )
            out.extend(df[mode.out_names].iloc[:len(part)].to_numpy(object))
            if progress:
                progress(min(s + 5000, n), n)
        return np.array(out, dtype=object)

    def validation_lists(self, mode) -> dict:
        if mode.key == "StrCon":
            return {}
        ws = self._sheet(mode)
        first = ws.range(mode.tb_in_cell)
        out = {}
        for j, name in enumerate(mode.tb_in_cols):
            try:
                f = ws.cells(first.row, first.column + j).api.Validation.Formula1
            except Exception:
                continue
            vals = self._resolve_list(ws, f)
            if vals:
                out[name] = vals
        return out

    def read_schema(self, mode) -> dict:
        if mode.key == "StrCon":
            return {"labels": [], "out_labels": [], "choices": {}, "header_row": 0}
        ws = self._sheet(mode)
        first = ws.range(mode.tb_in_cell)
        r0, c0, n = first.row, first.column, len(mode.tb_in_cols)
        clean = lambda v: " ".join(str(v).split()) if v not in (None, "") else ""
        best, hdr = -1, max(r0 - 1, 1)
        for k in (1, 2, 3):
            if r0 - k < 1:
                break
            vals = ws.range((r0 - k, c0), (r0 - k, c0 + n - 1)).options(ndim=1).value
            cnt = sum(v not in (None, "") for v in vals)
            if cnt > best:
                best, hdr = cnt, r0 - k
        labels = [clean(v) for v in ws.range((hdr, c0), (hdr, c0 + n - 1)).options(ndim=1).value]
        out_labels = []
        if mode.key not in ("BuckOns", "StrCon") and mode.tb_out[0]:
            c1, c2, _ = mode.tb_out
            raw_out = [clean(v) for v in ws.range(f"{c1}{hdr}:{c2}{hdr}").options(ndim=1).value]
            if mode.out_idx:
                out_labels = [raw_out[idx] for idx in mode.out_idx if idx < len(raw_out)]
            else:
                out_labels = raw_out
        return {"labels": labels, "out_labels": out_labels, "choices": self.validation_lists(mode), "header_row": hdr}

    @staticmethod
    def _resolve_list(ws, f):
        if not f:
            return []
        try:
            if str(f).startswith("="):
                r = ws.api.Evaluate(str(f)[1:])
                v = r.Value if hasattr(r, "Value") else r
                flat = [x for row in v for x in (row if isinstance(row, (tuple, list)) else [row])]
                return [str(x) for x in flat if x not in (None, "")]
            return [s.strip() for s in str(f).split(",") if s.strip()]
        except Exception:
            return []


class FakeToolbox:
    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def validation_lists(self, mode):
        return {}

    def read_schema(self, mode):
        return {"labels": [], "out_labels": [], "choices": {}, "header_row": 0}

    def run(self, mode, matrix, progress=None):
        cols = mode.tb_in_cols
        res = np.empty((len(matrix), len(mode.out_names)), dtype=object)
        if mode.key == "StrCon":
            isx, isy, isxy = cols.index("Sx"), cols.index("Sy"), cols.index("Sxy")
            ial = cols.index("Allowable") if "Allowable" in cols else -1
            for i, row in enumerate(matrix):
                sx, sy, sxy = float(row[isx] or 0), float(row[isy] or 0), float(row[isxy] or 0)
                allow = float(row[ial]) if ial >= 0 and row[ial] is not None else np.nan
                kt = 3.0
                peak = kt * max(abs(sx), abs(sy), abs(sxy), 1.0)
                rf = round(allow / peak, 3)
                res[i, :] = [rf, round(peak, 2), kt, round(sx, 2), round(sy, 2), round(sxy, 2), round(allow, 2)]
            if progress:
                progress(len(matrix), len(matrix))
            return res

        k = cols.index(mode.res_load_col or mode.load_col)
        ti = [cols.index(c) for c in mode.ply_cols] if mode.thk_kind == "plies" else None
        t1 = cols.index("t1 (mm)") if mode.thk_kind == "crpl" else None
        for i, row in enumerate(matrix):
            load = abs(float(row[k] or 0)) + 1.0
            thk = (sum(float(row[j] or 0) for j in ti) / 10 if ti else float(row[t1] or 1) if t1 is not None else 3.0)
            res[i, :] = ""
            res[i, 0] = round(400.0 * thk ** 2 / load, 3)
            for j in range(1, len(mode.out_names)):
                if mode.out_names[j] not in ("Remarks", "Failure Type", "Critical Direction", "Failure Direction"):
                    res[i, j] = round(res[i, 0] * j, 3)
                elif mode.out_names[j] in ("Failure Type", "Critical Direction", "Failure Direction"):
                    res[i, j] = "1-Tension / Compression"
        if progress:
            progress(len(matrix), len(matrix))
        return res


# ==============================================================================
# 3) FE YÜK OKUMA + LOADCASE REDUCTION (new_asc_scr_29.py ile hizalı)
# ==============================================================================
ALIASES = {
    "Subcase_ID": "Subcase ID", "Property_ID": "Property ID", "Element_ID": "Element ID",
    "AF": "Axial Force",
    "MX": "Nx", "MY": "Ny", "MXY": "Nxy",
    "BMX": "Mx", "BMY": "My", "BMXY": "Mxy",
    "TX": "Tx", "TY": "Ty",
    "NX Average": "Nx Average", "NY Average": "Ny Average", "NXY Average": "Nxy Average",
    "MX Average": "Mx Average", "MY Average": "My Average", "MXY Average": "Mxy Average",
}
WANTED = {
    "bar_all": ["Subcase ID", "Element ID", "Property ID", "Axial Force"],
    "bar_avg": ["Subcase ID", "Property ID", "Axial Force"],
    "shell_all": ["Subcase ID", "Element ID", "Property ID", "Nx", "Ny"],
    "shell_all_full": ["Subcase ID", "Element ID", "Property ID", "Nx", "Ny", "Nxy", "Mx", "My", "Mxy"],
    "shell_avg": ["Subcase ID", "Property ID", "Nx Average", "Ny Average", "Nxy Average", "Mx Average",
                  "My Average", "Mxy Average", "Average Von Mises Z1", "Average Von Mises Z2",
                  "N-Sigma Von Mises Z1", "N-Sigma Von Mises Z2"],
    "shell_avg_eres": ["Subcase ID", "Property ID", "Nx Average", "Ny Average", "Nxy Average"],
    "shell_avg_basic": ["Subcase ID", "Property ID", "Nx Average", "Ny Average", "Nxy Average",
                        "Mx Average", "My Average", "Mxy Average"],
    "shell_avg_buck": ["Subcase ID", "Property ID", "Nx Average", "Ny Average", "Nxy Average", "Panel Length X",
                       "Panel Length Y", "Long Edge St. Thickness", "Long Edge St. Width",
                       "Short Edge St. Thickness", "Short Edge St. Width"],
    "bar_avg_full": ["Subcase ID", "Property ID", "Bending Moment A1", "Bending Moment A2", "Bending Moment B1",
                     "Bending Moment B2", "Shear Force 1", "Shear Force 2", "Axial Force", "Torque",
                     "N-Sigma Von Mises", "Average Von Mises"],
}
_FE_CACHE = {}


def parse_pid(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce").astype("Int64")

    def one(x):
        if x is None or (isinstance(x, float) and np.isnan(x)):
            return pd.NA
        st = str(x).strip()
        if st.startswith("[") and st.endswith("]"):
            st = st[1:-1].strip()
        elif "[" in st and "]" in st:
            st = st[st.index("[") + 1:st.index("]")].strip()
        st = st.strip("'\"")
        if not st:
            return pd.NA
        if "," in st:
            st = st.split(",", 1)[0].strip().strip("'\"")
        try:
            return int(float(st))
        except ValueError:
            m = re.search(r"\d+", st)
            return int(m.group(0)) if m else pd.NA

    return s.map(one).astype("Int64")


def _normalize(df: pd.DataFrame, source: str) -> pd.DataFrame:
    df = df.rename(columns=ALIASES)
    if "Angle Btw Material and Idealized CID" in df.columns:
        df = df.drop(columns=["Angle Btw Material and Idealized CID"])
    missing = [c for c in WANTED[source] if c not in df.columns]
    if missing:
        raise ValueError(f"FE dosyasında eksik kolon(lar): {missing}. Mevcut: {list(df.columns)[:15]}")
    keep = list(WANTED[source])
    if "Temperature (C)" in df.columns and "Temperature (C)" not in keep:
        keep.append("Temperature (C)")
    if source in ("shell_avg_basic", "shell_avg_eres"):
        for opt_c in ("Radius of Curvature X", "Radius of Curvature Y"):
            if opt_c in df.columns and opt_c not in keep:
                keep.append(opt_c)
    df = df[keep].copy()
    df["Property ID"] = parse_pid(df["Property ID"])
    df["Subcase ID"] = pd.to_numeric(df["Subcase ID"], errors="coerce").astype("Int64")
    if "Temperature (C)" in df.columns:
        df["Temperature"] = pd.to_numeric(df["Temperature (C)"], errors="coerce").fillna(25.0).round(0)
    return df


def read_fe(source: str, fmt: str, paths: str, h5_key: str) -> pd.DataFrame:
    plist = [p.strip() for p in str(paths).split(",") if p.strip()]
    if not plist:
        raise ValueError("FE yük dosyası yolu boş (Dir sekmesini kontrol et).")
    ck = (source, fmt, h5_key, tuple((p, os.path.getmtime(p)) for p in plist))
    if ck in _FE_CACHE:
        return _FE_CACHE[ck]
    frames = []
    wanted_all = (
        set(WANTED[source])
        | {k for k, v in ALIASES.items() if v in WANTED[source]}
        | {"Temperature (C)", "Radius of Curvature X", "Radius of Curvature Y"}
    )
    skipped = []
    for p in plist:
        if fmt == "csv":
            # Aynı alana farklı tipte dosyalar (bar + shell) yazılabilir: aranan kolonları taşımayanı atla
            head = {ALIASES.get(c, c) for c in pd.read_csv(p, nrows=0).columns}
            if any(c not in head for c in WANTED[source]):
                skipped.append(os.path.basename(p))
                continue
            f = pd.read_csv(p, usecols=lambda c: c in wanted_all, low_memory=False)
        else:
            try:
                f = pd.read_hdf(p, h5_key)
            except KeyError:
                skipped.append(os.path.basename(p))
                continue
        frames.append(_normalize(f, source))
    if not frames:
        raise ValueError(f"Yük dosyalarının hiçbirinde aranan veri yok (kaynak: {source}, anahtar: {h5_key}). "
                         f"Gereken kolonlar: {WANTED[source]}. Kontrol edilen dosyalar: {skipped}")
    out = pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]
    if out.empty:
        raise ValueError("FE yük dosyası boş.")
    _FE_CACHE.clear()
    _FE_CACHE[ck] = out
    return out


def read_temperature(fmt: str, paths: str, key_all) -> pd.DataFrame:
    plist = [p.strip() for p in str(paths).split(",") if p.strip()]
    keep = {"Subcase ID", "Subcase_ID", "Property ID", "Property_ID", "Temperature (C)"}
    frames = []
    for p in plist:
        if fmt == "csv":
            f = pd.read_csv(p, usecols=lambda c: c in keep, low_memory=False)
        else:
            try:
                f = pd.read_hdf(p, key_all)
            except Exception:
                # Fallback: eğer dosyada key_all yoksa mevcut ilk tabloyu dene
                with pd.HDFStore(p, mode="r") as st:
                    avail = [k.lstrip("/") for k in st.keys()]
                if not avail:
                    continue
                f = pd.read_hdf(p, avail[0])
        if "Angle Btw Material and Idealized CID" in f.columns:
            f = f.drop(columns=["Angle Btw Material and Idealized CID"])
        f = f.rename(columns=ALIASES)
        if "Temperature (C)" not in f.columns:
            f["Temperature (C)"] = 23
        frames.append(f[["Property ID", "Subcase ID", "Temperature (C)"]])
    if not frames:
        return pd.DataFrame(columns=["Property ID", "Subcase ID", "Temperature"])
    t = pd.concat(frames, ignore_index=True)
    t["Property ID"] = parse_pid(t["Property ID"])
    t["Subcase ID"] = pd.to_numeric(t["Subcase ID"], errors="coerce").astype("Int64")
    t = t.sort_values("Temperature (C)", ascending=False).drop_duplicates(["Property ID", "Subcase ID"])
    t["Temperature"] = pd.to_numeric(t["Temperature (C)"], errors="coerce").fillna(25).round(0)
    return t[["Property ID", "Subcase ID", "Temperature"]]


# --------------------------------------------------------------- Environment & B-basis KDF (new_asc_scr_29.py)
def c_env_bv(df,mode):
    if mode == 'BOLT-PULL-THROUGH':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.0,0.950,0.893,0.850,0.750,0.735,0.720,0.650]
        c_b = 0.81
    elif mode == 'UNNOTCHED TENSION':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.0,1.0,1.0,1.0,1.0,0.975,0.950,0.920]
        c_b = 0.85
    elif mode == 'UNNOTCHED COMPRESSION':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.828,0.700,0.660,0.635,0.610,0.560]
        c_b = 0.75
    elif mode == 'CAI':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.960,0.930,0.900,0.835,0.770,0.730]
        c_b = 0.87
    elif mode == 'CAI EDGE':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.960,0.930,0.900,0.835,0.770,0.730]
        c_b = 0.85
    df['c_env']=np.interp(df['Temperature'],xp_temp,fp_kdf)
    df['c_b'] = c_b
    return df

# ASC29 active loadcase reduction, original metric sequence and tie behavior.
def loadcase_reduction_asc29(df,failure_type,loadcase_reduction_flag):
    if loadcase_reduction_flag == 1:
        if failure_type=='StrCon':
            metric01 = df.sort_values('Sx', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Sy', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Sxy', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Sx', ascending=True)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            metric05 = df.sort_values('Sy', ascending= True)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            metric06 = df.sort_values('Sxy', ascending= True)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            metric07 = df.sort_values('Principal_Max', ascending= False)
            metric07 = metric07.drop_duplicates(subset='Property ID')
            metric08 = df.sort_values('Principal_Max', ascending= True)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            metric09 = df.sort_values('Von_Misses_Max', ascending= False)
            metric09 = metric09.drop_duplicates(subset='Property ID')
            metric10 = df.sort_values('Von_Misses_Max', ascending= True)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10]
            df = pd.concat(pd_list,axis= 0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='IrB2D':
            Nx_min_metric = df.sort_values('Applied Load [N/mm]',ascending=True)
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            df = Nx_min_metric
            return df
        elif failure_type=='IrB1D':
            df = df.sort_values('Axial Force')
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='BuckOns':
            metric01 = df.sort_values('Nx Average', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Ny Average', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Nx Average')
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Ny Average')
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = df['Nxy Average'].abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            df['metric07'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric07 = df.sort_values('metric07', ascending= False)
            metric07 = metric07.drop_duplicates(subset='Property ID')
            df['metric08'] = (2 * df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric08 = df.sort_values('metric08', ascending= False)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            df['metric09'] = (df['Nx Average'] ** 2 + 2 * df['Ny Average'] ** 2) ** 0.5
            metric09 = df.sort_values('metric09', ascending= False)
            metric09 = metric09.drop_duplicates(subset='Property ID')
            df['metric10'] = (2 * df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + 2 * df['Nxy Average'].abs()
            metric10 = df.sort_values('metric10', ascending= False)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            df['metric11'] = (df['Nx Average'] ** 2 + 2 * df['Ny Average'] ** 2) ** 0.5 + 2 * df['Nxy Average'].abs()
            metric11 = df.sort_values('metric11', ascending= False)
            metric11 = metric11.drop_duplicates(subset='Property ID')
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10,
                metric11]
            df = pd.concat(pd_list,axis= 0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='Crpl':
            metric1 = df.sort_values('Axial Force', ascending=False)
            metric1 = metric1.drop_duplicates(subset='Property ID')
            metric2 = df.sort_values('Axial Force', ascending=True)
            metric2 = metric2.drop_duplicates(subset='Property ID')
            pd_list = [
                metric1,
                metric2]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='LocBuck':
            metric1=df.sort_values("Axial Force",ascending=False)
            metric1=metric1.drop_duplicates(subset="Property ID")
            metric2=df.sort_values("Axial Force",ascending=True)
            metric2=metric2.drop_duplicates(subset="Property ID")
            pd_list=[metric1,metric2]
            df=pd.concat(pd_list,axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='UNTCHD':
            df = c_env_bv(df,'UNNOTCHED COMPRESSION')
            df['C_capt_compression'] = df['c_env']*df['c_b']
            df['VonMisesMetric'] = (df['Nx'] ** 2 + df['Ny'] ** 2 - df['Nx'] * df['Ny'] + 3 * df['Nxy'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            df['Sp1Major1'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            df['Sp1Minor1'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            Nxy_min_metric = df.sort_values('Nxy')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            df['metric01'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + df['Nxy'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            Mx_min_metric = df.sort_values('Mx')
            Mx_min_metric = Mx_min_metric.drop_duplicates(subset='Property ID')
            Mx_max_metric = df.sort_values('Mx', ascending= False)
            Mx_max_metric = Mx_max_metric.drop_duplicates(subset='Property ID')
            My_min_metric = df.sort_values('My')
            My_min_metric = My_min_metric.drop_duplicates(subset='Property ID')
            My_max_metric = df.sort_values('My', ascending= False)
            My_max_metric = My_max_metric.drop_duplicates(subset='Property ID')
            Mxy_min_metric = df.sort_values('Mxy')
            Mxy_min_metric = Mxy_min_metric.drop_duplicates(subset='Property ID')
            Mxy_max_metric = df.sort_values('Mxy', ascending= False)
            Mxy_max_metric = Mxy_max_metric.drop_duplicates(subset='Property ID')
            df['VonMisesMetric_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2 - df['Nx'] * df['Ny'] + 3 * df['Nxy'] ** 2) ** 0.5)*df['C_capt_compression']
            VM_metric_comp = df.sort_values('VonMisesMetric_comp',ascending= False)
            VM_metric_comp = VM_metric_comp.drop_duplicates(subset='Property ID')
            df['Sp1Major1_comp'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major2_comp'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major_comp'] = df[['Sp1Major1_comp','Sp1Major2_comp']].max(axis=1) * df['C_capt_compression']
            Sp1Major_comp = df.sort_values('Sp1Major_comp',ascending= False)
            Sp1Major_comp = Sp1Major_comp.drop_duplicates(subset='Property ID')
            df['Sp1Minor1_comp'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor2_comp'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor_comp'] = df[['Sp1Minor1_comp','Sp1Minor2_comp']].max(axis=1) * df['C_capt_compression']
            Sp1Minor_comp = df.sort_values('Sp1Minor_comp',ascending= False)
            Sp1Minor_comp = Sp1Minor_comp.drop_duplicates(subset='Property ID')
            Nxy_min_metric_comp = df.sort_values('Nxy')
            Nxy_min_metric_comp = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric_comp = df.sort_values('Nxy', ascending=False)
            Nxy_max_metric_comp = Nxy_max_metric.drop_duplicates(subset='Property ID')
            df['metric01_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5)*df['C_capt_compression']
            metric01_comp = df.sort_values('metric01_comp', ascending= False)
            metric01_comp = metric01_comp.drop_duplicates(subset='Property ID')
            df['metric02_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + df['Nxy'].abs())*df['C_capt_compression']
            metric02_comp = df.sort_values('metric02_comp', ascending= False)
            metric02_comp = metric02_comp.drop_duplicates(subset='Property ID')
            df['metric03_comp'] = ((2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 )*df['C_capt_compression']
            metric03_comp = df.sort_values('metric03_comp', ascending= False)
            metric03_comp = metric03_comp.drop_duplicates(subset='Property ID')
            df['metric04_comp'] = ((df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 )*df['C_capt_compression']
            metric04_comp = df.sort_values('metric04_comp', ascending= False)
            metric04_comp = metric04_comp.drop_duplicates(subset='Property ID')
            df['metric05_comp'] = ((2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs())*df['C_capt_compression']
            metric05_comp = df.sort_values('metric05_comp', ascending= False)
            metric05_comp = metric05_comp.drop_duplicates(subset='Property ID')
            df['metric06_comp'] = ((df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs())*df['C_capt_compression']
            metric06_comp = df.sort_values('metric06_comp', ascending= False)
            metric06_comp = metric06_comp.drop_duplicates(subset='Property ID')
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                VM_metric_comp,
                Sp1Major_comp,
                Sp1Minor_comp,
                Nxy_min_metric_comp,
                Nxy_max_metric_comp,
                metric01_comp,
                metric02_comp,
                metric03_comp,
                metric04_comp,
                metric05_comp,
                metric06_comp,
                Mx_min_metric,
                Mx_max_metric,
                My_min_metric,
                My_max_metric,
                Mxy_min_metric,
                Mxy_max_metric]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='ERES':
            df = c_env_bv(df,'CAI EDGE')
            df['C_capt_compression'] = df['c_env']*df['c_b']
            df['VonMisesMetric'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            df['Sp1Major1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            df['Sp1Minor1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            df['metric01'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            Nx_min_metric = df.sort_values('Nx Average')
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            Ny_min_metric = df.sort_values('Ny Average')
            Ny_min_metric = Ny_min_metric.drop_duplicates(subset='Property ID')
            Nxy_min_metric = df.sort_values('Nxy Average')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nx_max_metric = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric = Nx_max_metric.drop_duplicates(subset='Property ID')
            Ny_max_metric = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric = Ny_max_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            df['VonMisesMetric_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5)/df['C_capt_compression']
            VM_metric_kdf = df.sort_values('VonMisesMetric_kdf',ascending= False)
            VM_metric_kdf = VM_metric_kdf.drop_duplicates(subset='Property ID')
            df['Sp1Major1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major_kdf'] = (df[['Sp1Major1_kdf','Sp1Major2_kdf']].max(axis=1)) /df['C_capt_compression']
            Sp1Major_kdf = df.sort_values('Sp1Major_kdf',ascending= False)
            Sp1Major_kdf = Sp1Major_kdf.drop_duplicates(subset='Property ID')
            df['Sp1Minor1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor_kdf'] =( df[['Sp1Minor1_kdf','Sp1Minor2_kdf']].min(axis=1)) /df['C_capt_compression']
            Sp1Minor_kdf = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor_kdf = Sp1Minor_kdf.drop_duplicates(subset='Property ID')
            df['metric01_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5) /df['C_capt_compression']
            metric01_kdf = df.sort_values('metric01_kdf', ascending= False)
            metric01_kdf = metric01_kdf.drop_duplicates(subset='Property ID')
            df['metric02_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()) /df['C_capt_compression']
            metric02_kdf = df.sort_values('metric02_kdf', ascending= False)
            metric02_kdf = metric02_kdf.drop_duplicates(subset='Property ID')
            df['metric03_kdf'] =( (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric03_kdf = df.sort_values('metric03_kdf', ascending= False)
            metric03_kdf = metric03_kdf.drop_duplicates(subset='Property ID')
            df['metric04_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric04_kdf = df.sort_values('metric04_kdf', ascending= False)
            metric04_kdf = metric04_kdf.drop_duplicates(subset='Property ID')
            df['metric05_kdf'] = ((2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric05_kdf = df.sort_values('metric05_kdf', ascending= False)
            metric05_kdf = metric05_kdf.drop_duplicates(subset='Property ID')
            df['metric06_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric06_kdf = df.sort_values('metric06_kdf', ascending= False)
            metric06_kdf = metric06_kdf.drop_duplicates(subset='Property ID')
            Nx_min_metric_kdf = df.sort_values('Nx Average')
            Nx_min_metric_kdf = Nx_min_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_min_metric_kdf = df.sort_values('Ny Average')
            Ny_min_metric_kdf = Ny_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_min_metric_kdf = df.sort_values('Nxy Average')
            Nxy_min_metric_kdf = Nxy_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nx_max_metric_kdf = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric_kdf = Nx_max_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_max_metric_kdf = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric_kdf = Ny_max_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_max_metric_kdf = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric_kdf = Nxy_max_metric_kdf.drop_duplicates(subset='Property ID')
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                Nx_min_metric,
                Ny_min_metric,
                Nxy_min_metric,
                Nx_max_metric,
                Ny_max_metric,
                Nxy_max_metric,
                VM_metric_kdf,
                Sp1Major_kdf,
                Sp1Minor_kdf,
                Nxy_min_metric_kdf,
                Nxy_max_metric_kdf,
                metric01_kdf,
                metric02_kdf,
                metric03_kdf,
                metric04_kdf,
                metric05_kdf,
                metric06_kdf,
                Nx_min_metric_kdf,
                Ny_min_metric_kdf,
                Nxy_min_metric_kdf,
                Nx_max_metric_kdf,
                Ny_max_metric_kdf,
                Nxy_max_metric_kdf]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='TRES':
            df = c_env_bv(df,'CAI')
            df['C_capt_compression'] = df['c_env']*df['c_b']
            df['VonMisesMetric'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            df['Sp1Major1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            df['Sp1Minor1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            df['metric01'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            Nx_min_metric = df.sort_values('Nx Average')
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            Ny_min_metric = df.sort_values('Ny Average')
            Ny_min_metric = Ny_min_metric.drop_duplicates(subset='Property ID')
            Nxy_min_metric = df.sort_values('Nxy Average')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nx_max_metric = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric = Nx_max_metric.drop_duplicates(subset='Property ID')
            Ny_max_metric = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric = Ny_max_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            Mx_min_metric = df.sort_values('Mx Average')
            Mx_min_metric = Mx_min_metric.drop_duplicates(subset='Property ID')
            Mx_max_metric = df.sort_values('Mx Average', ascending= False)
            Mx_max_metric = Mx_max_metric.drop_duplicates(subset='Property ID')
            My_min_metric = df.sort_values('My Average')
            My_min_metric = My_min_metric.drop_duplicates(subset='Property ID')
            My_max_metric = df.sort_values('My Average', ascending= False)
            My_max_metric = My_max_metric.drop_duplicates(subset='Property ID')
            Mxy_min_metric = df.sort_values('Mxy Average')
            Mxy_min_metric = Mxy_min_metric.drop_duplicates(subset='Property ID')
            Mxy_max_metric = df.sort_values('Mxy Average', ascending= False)
            Mxy_max_metric = Mxy_max_metric.drop_duplicates(subset='Property ID')
            df['VonMisesMetric_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5)/df['C_capt_compression']
            VM_metric_kdf = df.sort_values('VonMisesMetric_kdf',ascending= False)
            VM_metric_kdf = VM_metric_kdf.drop_duplicates(subset='Property ID')
            df['Sp1Major1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major_kdf'] = (df[['Sp1Major1_kdf','Sp1Major2_kdf']].max(axis=1)) /df['C_capt_compression']
            Sp1Major_kdf = df.sort_values('Sp1Major_kdf',ascending= False)
            Sp1Major_kdf = Sp1Major_kdf.drop_duplicates(subset='Property ID')
            df['Sp1Minor1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor_kdf'] =( df[['Sp1Minor1_kdf','Sp1Minor2_kdf']].min(axis=1)) /df['C_capt_compression']
            Sp1Minor_kdf = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor_kdf = Sp1Minor_kdf.drop_duplicates(subset='Property ID')
            df['metric01_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5) /df['C_capt_compression']
            metric01_kdf = df.sort_values('metric01_kdf', ascending= False)
            metric01_kdf = metric01_kdf.drop_duplicates(subset='Property ID')
            df['metric02_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()) /df['C_capt_compression']
            metric02_kdf = df.sort_values('metric02_kdf', ascending= False)
            metric02_kdf = metric02_kdf.drop_duplicates(subset='Property ID')
            df['metric03_kdf'] =( (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric03_kdf = df.sort_values('metric03_kdf', ascending= False)
            metric03_kdf = metric03_kdf.drop_duplicates(subset='Property ID')
            df['metric04_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric04_kdf = df.sort_values('metric04_kdf', ascending= False)
            metric04_kdf = metric04_kdf.drop_duplicates(subset='Property ID')
            df['metric05_kdf'] = ((2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric05_kdf = df.sort_values('metric05_kdf', ascending= False)
            metric05_kdf = metric05_kdf.drop_duplicates(subset='Property ID')
            df['metric06_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric06_kdf = df.sort_values('metric06_kdf', ascending= False)
            metric06_kdf = metric06_kdf.drop_duplicates(subset='Property ID')
            Nx_min_metric_kdf = df.sort_values('Nx Average')
            Nx_min_metric_kdf = Nx_min_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_min_metric_kdf = df.sort_values('Ny Average')
            Ny_min_metric_kdf = Ny_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_min_metric_kdf = df.sort_values('Nxy Average')
            Nxy_min_metric_kdf = Nxy_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nx_max_metric_kdf = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric_kdf = Nx_max_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_max_metric_kdf = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric_kdf = Ny_max_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_max_metric_kdf = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric_kdf = Nxy_max_metric_kdf.drop_duplicates(subset='Property ID')
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                Nx_min_metric,
                Ny_min_metric,
                Nxy_min_metric,
                Nx_max_metric,
                Ny_max_metric,
                Nxy_max_metric,
                VM_metric_kdf,
                Sp1Major_kdf,
                Sp1Minor_kdf,
                Nxy_min_metric_kdf,
                Nxy_max_metric_kdf,
                metric01_kdf,
                metric02_kdf,
                metric03_kdf,
                metric04_kdf,
                metric05_kdf,
                metric06_kdf,
                Nx_min_metric_kdf,
                Ny_min_metric_kdf,
                Nxy_min_metric_kdf,
                Nx_max_metric_kdf,
                Ny_max_metric_kdf,
                Nxy_max_metric_kdf,
                Mx_min_metric,
                Mx_max_metric,
                My_min_metric,
                My_max_metric,
                Mxy_min_metric,
                Mxy_max_metric]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
    elif loadcase_reduction_flag==0:
        return df


def c_env_bv_series(temp_series: pd.Series, mode_name: str) -> pd.Series:
    """ASC29 KDF table; use default temperature only when it is unavailable."""
    if mode_name not in ("BOLT-PULL-THROUGH", "UNNOTCHED TENSION", "UNNOTCHED COMPRESSION", "CAI", "CAI EDGE"):
        return pd.Series(1.0, index=temp_series.index)
    temp = pd.to_numeric(temp_series, errors="coerce").fillna(23.0)
    frame = c_env_bv(pd.DataFrame({"Temperature": temp}), mode_name)
    return frame["c_env"] * frame["c_b"]


def reduce_asc29(df, key, enabled=True):
    """ASC29 reduction with an isolated scratch frame and unchanged row schema."""
    if not enabled or df.empty:
        return df.copy()
    source = df.copy()
    if key == "IrB2D":
        source["Applied Load [N/mm]"] = source["Applied"]
    if key in ("UNTCHD", "ERES", "TRES"):
        # The reference calculates KDF after temperature normalization.
        temperature = source.get("Temperature (°C)", source.get("Temperature", 23.0))
        source["Temperature"] = temperature
        source["Temperature"] = pd.to_numeric(source["Temperature"], errors="coerce").fillna(23.0).clip(-55, 130)
    if key == "Crpl" and "Axial Load on the Section (N)" in source:
        source["Axial Force"] = source["Axial Load on the Section (N)"]
    selected = loadcase_reduction_asc29(source, key, 1)
    return selected.loc[:, df.columns].copy()


def reduce_crpl(df):
    return reduce_asc29(df, "Crpl")


def reduce_locbuck(df):
    return reduce_asc29(df, "LocBuck")


def reduce_irb1d(df):
    return reduce_asc29(df, "IrB1D")


def reduce_irb2d(df):
    source = df.assign(Applied=np.where(df["Nx"] < df["Ny"], df["Nx"], df["Ny"]))
    return reduce_asc29(source, "IrB2D")


def reduce_buckons(df):
    return reduce_asc29(df, "BuckOns")


def reduce_strcon(df):
    return reduce_asc29(df, "StrCon")


def reduce_untchd(df):
    return reduce_asc29(df, "UNTCHD")


def reduce_eres(df):
    return reduce_asc29(df, "ERES")


def reduce_tres(df):
    return reduce_asc29(df, "TRES")


# ==============================================================================
# 4) HESAP MOTORU (new_asc_scr_29.py H5/CSV YÜK EŞLEMESİ: ALL / AVG AS-IS / AVG IDEALIZED)
# ==============================================================================
DIR_KEYS = [
    "load_format", "all_load", "avg_asis_load", "avg_ideal_load",
    "toolbox_path", "output_dir", "ritz_dir",
]


def empty_table(cols, initial_rows: int = 0) -> pd.DataFrame:
    if initial_rows > 0:
        return coerce_table(pd.DataFrame([new_row(cols) for _ in range(initial_rows)]), cols)
    return coerce_table(pd.DataFrame(columns=[c.name for c in cols]), cols)


def coerce_table(df: pd.DataFrame, cols) -> pd.DataFrame:
    df = df.copy()
    fm_names = {k for k, _ in (FM_WEB + FM_BAR)}
    for c in cols:
        if c.name not in df.columns:
            df[c.name] = np.nan if c.dtype != "str" else (c.default if c.name in fm_names else "")
        s = df[c.name]
        if c.dtype == "int":
            num = pd.to_numeric(s, errors="coerce")
            valid = np.isfinite(num) & (num % 1 == 0) & (num >= -(2**63)) & (num < 2**63)
            df[c.name] = num.where(valid).astype("Int64")
        elif c.dtype == "float":
            df[c.name] = pd.to_numeric(s, errors="coerce").astype("float64")
        else:
            s_obj = s.where(s.notna(), "").astype(object)
            if c.name in fm_names:
                s_obj = s_obj.apply(lambda v: c.default if str(v).strip() == "" else str(v).strip())
            df[c.name] = s_obj
    return df[[c.name for c in cols]].reset_index(drop=True)


def new_row(cols) -> dict:
    return {c.name: (c.default if c.kind != "calc" else (np.nan if c.dtype == "float" else "")) for c in cols}


def _missing(s: pd.Series) -> pd.Series:
    return s.isna() | (s.astype(str).str.strip() == "")


def load_path_for(dirs: dict, regime: str) -> str:
    """new_asc_scr_29.py yük eşlemesi:
    - 'all'       -> all_load (StrCon, IrB2D, UNTCHD, IrB1D, Crpl, Temperature)
    - 'avg_asis'  -> avg_asis_load (ERES, TRES)
    - 'avg_ideal' -> avg_ideal_load (MtrStr, BarStr, BuckOns, LocBuck)
    Eski v10 JSON anahtarları (idealized_load, asis_load) için otomatik geri dönüş (fallback) içerir.
    """
    all_p = str(dirs.get("all_load") or dirs.get("all_h5") or dirs.get("asis_load")
                or dirs.get("all_bar_csv") or dirs.get("all_shell_csv") or "").strip()
    asis_p = str(dirs.get("avg_asis_load") or dirs.get("avg_asis_h5") or dirs.get("asis_load")
                 or dirs.get("avg_shell_csv") or all_p).strip()
    ideal_p = str(dirs.get("avg_ideal_load") or dirs.get("avg_ideal_h5") or dirs.get("idealized_load")
                  or dirs.get("avg_shell_csv") or asis_p or all_p).strip()
    if regime == "all":
        return all_p or asis_p or ideal_p
    if regime == "avg_asis":
        return asis_p or ideal_p or all_p
    return ideal_p or asis_p or all_p


def _pick_col(cols, *candidates):
    norm_map = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in cols}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    return None


def _iter_h5_tables(path: str, preferred_keys=()):
    with pd.HDFStore(path, mode="r") as store:
        keys = [k.lstrip("/") for k in store.keys()]
    ordered = []
    for pk in preferred_keys:
        for k in keys:
            if k.lower() == pk.lower() and k not in ordered:
                ordered.append(k)
    for k in keys:
        if k not in ordered:
            ordered.append(k)
    for k in ordered:
        try:
            df = pd.read_hdf(path, k)
            if isinstance(df, pd.DataFrame) and not df.empty:
                yield k, df
        except Exception:
            continue


def read_properties_from_h5(paths: str, kind: str) -> pd.DataFrame:
    """H5 dosyasından Web veya Bar Property_ID değerlerini (köşeli parantezleri kaldırarak)
    ve Web için Panel average thickness, Panel Length X/Y, Radius of Curvature X/Y kolonlarını otomatik okur."""
    plist = [p.strip() for p in str(paths).split(",") if p.strip()]
    if not plist:
        raise ValueError("H5 dosya yolu boş.")
    target_cols = WEB_INPUT if kind == "web" else BAR_INPUT
    pref = (
        ("ELFORCE_SHELL_COMBINED_AVERAGE", "ELFORCE_SHELL_COMBINED")
        if kind == "web"
        else ("ELFORCE_BAR_COMBINED_AVERAGE", "ELFORCE_BAR_COMBINED")
    )
    collected = []
    for p in plist:
        if not os.path.isfile(p):
            raise FileNotFoundError(f"H5 dosyası bulunamadı: {p}")
        found_in_file = False
        for key, df in _iter_h5_tables(p, pref):
            kl = key.lower()
            if kind == "web" and "bar" in kl and "shell" not in kl:
                continue
            if kind == "bar" and "shell" in kl and "bar" not in kl:
                continue
            pid_col = _pick_col(df.columns, "Property_ID", "Property ID", "PID")
            if pid_col is None:
                continue
            pids = parse_pid(df[pid_col])
            valid_mask = pids.notna()
            if not valid_mask.any():
                continue
            sub = pd.DataFrame({"Property ID": pids[valid_mask].astype("int64")})
            if kind == "web":
                thk_c = _pick_col(
                    df.columns,
                    "Panel average thickness",
                    "Panel Average Thickness",
                    "Panel_average_thickness",
                    "Panel_Average_Thickness",
                    "Average Thickness",
                    "t [mm]",
                    "Thickness",
                )
                if thk_c is not None:
                    sub["t [mm]"] = pd.to_numeric(df.loc[valid_mask, thk_c], errors="coerce").values
                geo_specs = [
                    ("Panel Length X", ("Panel Length X", "Panel_Length_X", "Length X", "a")),
                    ("Panel Length Y", ("Panel Length Y", "Panel_Length_Y", "Length Y", "b")),
                    ("Radius of Curvature X", ("Radius of Curvature X", "Radius_of_Curvature_X", "Curvature X", "Rx")),
                    ("Radius of Curvature Y", ("Radius of Curvature Y", "Radius_of_Curvature_Y", "Curvature Y", "Ry")),
                ]
                for target_name, cands in geo_specs:
                    src_c = _pick_col(df.columns, *cands)
                    if src_c is not None:
                        sub[target_name] = pd.to_numeric(df.loc[valid_mask, src_c], errors="coerce").values
                agg = sub.groupby("Property ID", as_index=False, sort=False).first()
            else:
                w_col = _pick_col(df.columns, "Width [mm]", "Width", "Bar Width", "w")
                t_col = _pick_col(df.columns, "t [mm]", "Thickness", "Bar Thickness", "t")
                if w_col is not None:
                    sub["Width [mm]"] = pd.to_numeric(df.loc[valid_mask, w_col], errors="coerce").values
                if t_col is not None:
                    sub["t [mm]"] = pd.to_numeric(df.loc[valid_mask, t_col], errors="coerce").values
                agg = sub.groupby("Property ID", as_index=False, sort=False).first()
            collected.append(agg)
            found_in_file = True
            if kind == "bar" or any(
                c in agg.columns for c in ("t [mm]", "Panel Length X", "Radius of Curvature X")
            ):
                break
        if not found_in_file:
            raise ValueError(f"H5 dosyasında {kind.upper()} Property_ID tablosu bulunamadı: {p}")

    merged = pd.concat(collected, ignore_index=True)
    merged = merged.groupby("Property ID", as_index=False, sort=False).first()
    out = coerce_table(merged, target_cols)
    if kind == "web":
        out = apply_web_material_ply_rules(out)
    return out


def merge_h5_properties(existing_df: pd.DataFrame, h5_df: pd.DataFrame, kind: str) -> pd.DataFrame:
    """Mevcut kullanıcı girdilerini koruyarak H5'ten gelen Property ID'leri, kalınlık ve geometri değerlerini birleştirir."""
    cols = WEB_INPUT if kind == "web" else BAR_INPUT
    cur = coerce_table(existing_df, cols)
    cur = cur[cur["Property ID"].notna()].copy()
    if cur.empty:
        out_empty = coerce_table(h5_df, cols)
        return apply_web_material_ply_rules(out_empty) if kind == "web" else out_empty
    pos = {int(p): idx for idx, p in zip(cur.index, cur["Property ID"])}
    new_rows = []
    geo_cols = ["Panel Length X", "Panel Length Y", "Radius of Curvature X", "Radius of Curvature Y"] if kind == "web" else []
    for _, r in h5_df.iterrows():
        pid = int(r["Property ID"])
        if pid in pos:
            if not force and snap.get(sk) == r["key"]:
                continue
            i = pos[pid]
            for gc in geo_cols:
                if pd.notna(r[gc]):
                    cur.at[i, gc] = r[gc]
            if kind == "web":
                if pd.notna(r["t [mm]"]):
                    cur.at[i, "t [mm]"] = r["t [mm]"]
            elif kind == "bar":
                for bc in ("Width [mm]", "t [mm]"):
                    if pd.notna(r[bc]) and pd.isna(cur.at[i, bc]):
                        cur.at[i, bc] = r[bc]
        else:
            new_rows.append(r.to_dict())
    if new_rows:
        cur = pd.concat([cur, pd.DataFrame(new_rows)], ignore_index=True)
    out = coerce_table(cur, cols)
    if kind == "web":
        out = apply_web_material_ply_rules(out)
    return out


def load_property_table(path: str, kind: str, sheet_name=None) -> pd.DataFrame:
    """Harici Excel (.xlsx/.xlsm) veya CSV dosyasından Bar Input veya Web Input tablosu okur."""
    target_cols = BAR_INPUT if kind == "bar" else WEB_INPUT
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        raw = pd.read_csv(path)
    elif ext in (".xlsx", ".xlsm", ".xls"):
        sh = pd.read_excel(path, sheet_name=sheet_name if sheet_name is not None else 0)
        raw = next(iter(sh.values())) if isinstance(sh, dict) else sh
    else:
        raise ValueError(f"Desteklenmeyen dosya uzantısı: {ext}")

    col_map = {
        "Property_ID": "Property ID", "PID": "Property ID", "Prop ID": "Property ID",
        "Panel average thickness": "t [mm]", "Panel Average Thickness": "t [mm]",
        "Panel_average_thickness": "t [mm]", "Panel_Average_Thickness": "t [mm]",
        "t": "t [mm]", "Thickness": "t [mm]", "Thickness [mm]": "t [mm]",
        "w": "Width [mm]", "Width": "Width [mm]", "b1": "Width [mm]", "b1 (mm)": "Width [mm]",
        "Bar Profile": "Bar profile", "Profile": "Bar profile",
        "X1": "X1 Bar", "X2": "X2 Bar", "Y1": "Y1 Bar", "Y2": "Y2 Bar",
    }
    df = raw.rename(columns={k: v for k, v in col_map.items() if k in raw.columns and v not in raw.columns})
    out = coerce_table(df, target_cols)
    out = out[out["Property ID"].notna()].drop_duplicates("Property ID", keep="last").reset_index(drop=True)
    if kind == "web":
        out = apply_web_material_ply_rules(out)
    return out


def _lookup_allowable(df: pd.DataFrame, matdb: dict, warns: list) -> pd.DataFrame:
    """MATERIAL_DATABASE tablosundan Material + Temperature eşlemesi (lineer interpolasyon destekli) ile Allowable getirir."""
    db = (matdb or {}).get("strength")
    if db is None or db.empty:
        if "Allowable" in df:
            out = df.copy()
            allow = pd.to_numeric(out["Allowable"], errors="coerce")
            out["Allowable"] = allow.where(np.isfinite(allow) & (allow > 0))
            if out["Allowable"].isna().any():
                warns.append("Malzeme DB boş ve bazı Allowable değerleri eksik.")
            return out
        raise ValueError("Malzeme DB boş. 'Malzeme DB' sekmesinden Excel'den yükle.")
    out = df.copy()
    out["_mat_key"] = out["Material"].map(_norm_mat)
    db_clean = db.copy()
    db_clean["_mat_key"] = db_clean["Material"].map(_norm_mat)
    db_clean["Allowable"] = pd.to_numeric(db_clean["Allowable"], errors="coerce")
    db_clean["Temperature"] = pd.to_numeric(db_clean["Temperature"], errors="coerce")
    db_clean = db_clean[db_clean["_mat_key"] != ""].dropna(subset=["Allowable", "Temperature"])
    db_clean = db_clean.sort_values(["_mat_key", "Temperature"]).drop_duplicates(["_mat_key", "Temperature"], keep="first")

    out["Temperature"] = pd.to_numeric(out["Temperature"], errors="coerce").fillna(25.0)
    merged = out.merge(
        db_clean[["_mat_key", "Temperature", "Allowable"]].rename(columns={"Allowable": "_db_allow"}),
        how="left",
        on=["_mat_key", "Temperature"],
    )
    missing_mask = merged["_db_allow"].isna()
    if missing_mask.any():
        allow_map = {}
        for mkey, grp in db_clean.groupby("_mat_key", sort=False):
            xs = grp["Temperature"].to_numpy(dtype=float)
            ys = grp["Allowable"].to_numpy(dtype=float)
            if len(xs) > 0:
                allow_map[mkey] = (xs, ys)
        for idx in merged.index[missing_mask]:
            mkey = merged.at[idx, "_mat_key"]
            t_val = float(merged.at[idx, "Temperature"])
            if mkey in allow_map:
                xs, ys = allow_map[mkey]
                merged.at[idx, "_db_allow"] = float(np.interp(t_val, xs, ys))
    if "Allowable" in merged.columns:
        merged["Allowable"] = pd.to_numeric(merged["Allowable"], errors="coerce").fillna(merged["_db_allow"])
    else:
        merged["Allowable"] = merged["_db_allow"]
    merged = merged.drop(columns=["_mat_key", "_db_allow"], errors="ignore")
    noall = sorted(int(x) for x in merged.loc[merged["Allowable"].isna(), "Property ID"].unique())
    if noall:
        warns.append(f"Allowable bulunamadı (Material/Temperature DB'de yok) -> {noall}")
    return merged


def _strcon_shell_stresses(df: pd.DataFrame) -> pd.DataFrame:
    """new_asc_scr_29.py methods(..., 'StrCon', 'load import') + Z1/Z2 kritik yüzey seçimi."""
    nx = pd.to_numeric(df["Nx"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    ny = pd.to_numeric(df["Ny"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    nxy = pd.to_numeric(df["Nxy"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    mx = pd.to_numeric(df["Mx"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    my = pd.to_numeric(df["My"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    mxy = pd.to_numeric(df["Mxy"], errors="coerce").fillna(0.0).to_numpy(dtype=float)
    t = pd.to_numeric(df["t [mm]"], errors="coerce").to_numpy(dtype=float)

    with np.errstate(all="ignore"):
        S = 1 / 6 * t ** 2
        sx1, sy1, sxy1 = nx / t + mx / S, ny / t + my / S, nxy / t + mxy / S
        sx2, sy2, sxy2 = nx / t - mx / S, ny / t - my / S, nxy / t - mxy / S

        svm1 = (sx1 ** 2 + sy1 ** 2 - sx1 * sy1 + 3.0 * sxy1 ** 2) ** 0.5
        svm2 = (sx2 ** 2 + sy2 ** 2 - sx2 * sy2 + 3.0 * sxy2 ** 2) ** 0.5

        r1 = (((sx1 - sy1) / 2.0) ** 2 + sxy1 ** 2) ** 0.5
        r2 = (((sx2 - sy2) / 2.0) ** 2 + sxy2 ** 2) ** 0.5
        sp1_max = (sx1 + sy1) / 2.0 + r1
        sp1_min = (sx1 + sy1) / 2.0 - r1
        sp2_max = (sx2 + sy2) / 2.0 + r2
        sp2_min = (sx2 + sy2) / 2.0 - r2

        vm_max = np.maximum(np.abs(svm1), np.abs(svm2))
        pr_max = np.maximum.reduce([np.abs(sp1_max), np.abs(sp2_max), np.abs(sp1_min), np.abs(sp2_min)])
        use_z1 = (np.abs(sp1_max) == pr_max) | (np.abs(sp1_min) == pr_max)

        sx = np.where(use_z1, sx1, sx2)
        sy = np.where(use_z1, sy1, sy2)
        sxy = np.where(use_z1, sxy1, sxy2)

    out = df.copy()
    out["Von_Misses_Max"] = vm_max
    out["Principal_Max"] = pr_max
    out["Sx"] = sx
    out["Sy"] = sy
    out["Sxy"] = sxy
    return out


# ------------------------------------------------------------------ ana akış
def build_frame(mode: Mode, table: pd.DataFrame, bar_input: pd.DataFrame, dirs: dict, reduce_loads: bool,
                log=print, matdb=None):
    warns = []
    tbl = coerce_table(table, mode.cols)
    tbl = tbl[tbl["Property ID"].notna()]
    dup = tbl["Property ID"].duplicated(keep="last")
    if dup.any():
        warns.append(f"Tekrarlanan Property ID (son satır kullanıldı): {sorted(tbl.loc[dup, 'Property ID'].unique())}")
        tbl = tbl[~dup]

    bad = []
    for c in mode.cols:
        if c.required and c.kind != "calc":
            m = _missing(tbl[c.name])
            for pid in tbl.loc[m, "Property ID"]:
                bad.append((int(pid), c.name))
    if bad:
        by = {}
        for pid, cn in bad:
            by.setdefault(pid, []).append(cn)
        for pid, cns in by.items():
            warns.append(f"Property {pid}: eksik girdi {cns} -> atlandı")
        tbl = tbl[~tbl["Property ID"].isin(by)]
    if tbl.empty:
        return None, warns + ["Hesaplanacak geçerli satır yok."]

    bi = coerce_table(bar_input, _bar_cols()) if bar_input is not None else None
    if mode.load_col and mode.load_col in tbl.columns:
        manual = tbl[tbl[mode.load_col].notna()].copy()
        auto = tbl[tbl[mode.load_col].isna()].copy()
    else:
        manual = tbl.iloc[0:0].copy()
        auto = tbl.copy()

    frames = []
    if not auto.empty:
        frames += _fe_frames(mode, auto, bi, dirs, reduce_loads, warns, log, matdb=matdb)
    if not manual.empty:
        manual["Subcase ID"] = "MANUEL"
        manual["Element ID"] = pd.NA
        manual = _apply_mode_rules(mode, manual, fe_derived=False, matdb=matdb, warns=warns)
        frames.append(manual)
    frames = [f for f in frames if f is not None and not f.empty]
    if not frames:
        return None, warns + ["Hiç yük satırı oluşmadı."]
    frame = pd.concat(frames, ignore_index=True)
    frame["Subcase ID"] = frame["Subcase ID"].astype(object)
    return frame, warns


def run_frame(mode: Mode, frame: pd.DataFrame, toolbox, progress=None, log=print) -> pd.DataFrame:
    mat = frame[mode.tb_in_cols].copy()
    for c in mode.int_cols:
        mat[c] = pd.to_numeric(mat[c], errors="coerce").round().astype("Int64")
    mat = mat.astype(object).where(mat.notna(), None)
    log(f"{mode.title}: {len(mat)} satır toolbox'a gönderiliyor")
    out = toolbox.run(mode, mat.values.tolist(), progress)
    res_out = pd.DataFrame(out, columns=mode.out_names)
    ids = frame[["Property ID", "Subcase ID", "Element ID"]].reset_index(drop=True)
    if mode.key == "StrCon":
        base_cols = [c for c in ("Material", "t [mm]", "Hole Geometry", "Dhole", "Dhole 2", "Hc / angle", "Length", "Width") if c in frame.columns]
        inputs = frame[base_cols].reset_index(drop=True)
    else:
        inputs = frame[mode.tb_in_cols].reset_index(drop=True)
    results = pd.concat([ids, inputs, res_out], axis=1)
    results["RF_num"] = pd.to_numeric(results["RF"], errors="coerce")
    high = results["RF_num"].isna() & results["RF"].astype(str).str.contains("HIGH", case=False)
    results["RF_sz"] = results["RF_num"].where(~high, np.inf)
    if mode.key == "StrCon":
        allow = pd.to_numeric(frame["Allowable"], errors="coerce").to_numpy(float)
        results.loc[~np.isfinite(allow) | (allow <= 0), ["RF_num", "RF_sz"]] = np.nan
    return results


def run_mode(mode: Mode, table: pd.DataFrame, bar_input: pd.DataFrame, dirs: dict,
             reduce_loads: bool, toolbox, progress=None, log=print, matdb=None):
    frame, warns = build_frame(mode, table, bar_input, dirs, reduce_loads, log, matdb=matdb)
    if frame is None:
        return pd.DataFrame(), pd.DataFrame(), warns
    results = run_frame(mode, frame, toolbox, progress, log)
    return results, summarize(results), warns


def summarize(results: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for pid, g in results.groupby("Property ID", sort=False):
        rf, subcase = governing_result(g, "RF_sz")
        if pd.isna(rf):
            status = "HATA: Eksik/geçersiz RF"
        elif np.isposinf(rf):
            status = "OK (RF HIGH)"
        else:
            status = "OK" if rf >= 1.0 else "RF < 1"
        rows.append({"Property ID": pid, "Min RF": rf, "Kritik Subcase": str(subcase), "Durum": status})
    return pd.DataFrame(rows)


# ------------------------------------------------------------------ FE'den satır üretimi (new_asc_scr_29.py hizalı)
def _bar_cols():
    return BAR_INPUT


def _fe_frames(mode, auto, bi, dirs, reduce_loads, warns, log, matdb=None):
    out = []
    fmt = dirs.get("load_format", "csv")
    cache = {}

    def fe(source, key, regime):
        ck = (source, key, regime)
        if ck not in cache:
            path = load_path_for(dirs, regime)
            log(f"FE okunuyor ({regime}, {source}, {fmt})...")
            cache[ck] = read_fe(source, fmt, path, key)
        return cache[ck]

    regime = mode.load_regime
    if mode.key == "Crpl":
        d = fe("bar_all", "ELFORCE_BAR_COMBINED", regime)
        out.append(_attach(mode, d, auto, "Axial Force", warns))
    elif mode.key == "LocBuck":
        d = fe("bar_avg", "ELFORCE_BAR_COMBINED_AVERAGE", regime)
        d = d.assign(**{"Element ID": pd.NA})
        out.append(_attach(mode, d, auto, "Axial Force", warns))
    elif mode.key == "BuckOns":
        d = fe("shell_avg_buck", "ELFORCE_SHELL_COMBINED_AVERAGE", regime)
        d = d.assign(**{"Element ID": pd.NA})
        extra = [c for c in WANTED["shell_avg_buck"] if c not in ("Subcase ID", "Property ID", "Nx Average")]
        out.append(_attach(mode, d, auto, "Nx Average", warns, extra))
    elif mode.key == "IrB1D":
        if bi is None or bi.empty:
            warns.append("IrB 1D için Bar Input (Width, Bar profile) gerekli -> satırlar atlandı")
        else:
            miss = set(auto["Property ID"]) - set(bi["Property ID"])
            if miss:
                warns.append(f"IrB 1D: Bar Input'ta yok -> atlandı: {sorted(int(x) for x in miss)}")
                auto = auto[~auto["Property ID"].isin(miss)]
            if not auto.empty:
                d = fe("bar_all", "ELFORCE_BAR_COMBINED", regime)
                f1 = _attach(mode, d, auto, "Axial Force", warns)
                if f1 is not None and not f1.empty:
                    f1 = f1.merge(bi[["Property ID", "Width [mm]", "Bar profile"]], on="Property ID", how="left")
                    f1["_fe_load"] = f1["Axial Force"] / f1["Width [mm]"]
                    f1.loc[f1["Bar profile"] == "Double sided", "_fe_load"] /= 2
                    f1[mode.load_col] = f1["_fe_load"]
                    out.append(f1)
    elif mode.key == "IrB2D":
        d = fe("shell_all", "ELFORCE_SHELL_COMBINED", regime)
        d = d.assign(Applied=np.where(d["Nx"] < d["Ny"], d["Nx"], d["Ny"]))
        f2 = _attach(mode, d, auto, "Applied", warns)
        if f2 is not None and not f2.empty:
            f2[mode.load_col] = f2["Applied"]
            out.append(f2)
    elif mode.key == "StrCon":
        d = fe("shell_all_full", "ELFORCE_SHELL_COMBINED", regime)
        extra = ["Ny", "Nxy", "Mx", "My", "Mxy"] + (["Temperature"] if "Temperature" in d.columns else [])
        f_sc = _attach(mode, d, auto, "Nx", warns, extra)
        if f_sc is not None and not f_sc.empty:
            f_sc = _strcon_shell_stresses(f_sc)
            f_sc = _apply_mode_rules(mode, f_sc, fe_derived=True, matdb=matdb, warns=warns)
            out.append(reduce_asc29(f_sc, mode.key, reduce_loads))
        return out
    elif mode.key == "UNTCHD":
        d = fe("shell_all_full", "ELFORCE_SHELL_COMBINED", regime)
        extra = ["Ny", "Nxy", "Mx", "My", "Mxy"] + (["Temperature"] if "Temperature" in d.columns else [])
        out.append(_attach(mode, d, auto, "Nx", warns, extra))
    elif mode.key == "ERES":
        d = fe("shell_avg_eres", "ELFORCE_SHELL_COMBINED_AVERAGE", regime)
        d = d.assign(**{"Element ID": pd.NA})
        extra = [c for c in ("Ny Average", "Nxy Average", "Temperature", "Radius of Curvature X", "Radius of Curvature Y") if c in d.columns]
        out.append(_attach(mode, d, auto, "Nx Average", warns, extra))
    elif mode.key == "TRES":
        d = fe("shell_avg_basic", "ELFORCE_SHELL_COMBINED_AVERAGE", regime)
        d = d.assign(**{"Element ID": pd.NA})
        extra = [c for c in ("Ny Average", "Nxy Average", "Mx Average", "My Average", "Mxy Average", "Temperature") if c in d.columns]
        out.append(_attach(mode, d, auto, "Nx Average", warns, extra))
    prepared = []
    for f in out:
        if f is None or f.empty:
            continue
        if mode.key not in ("IrB1D", "IrB2D"):
            f = _apply_mode_rules(mode, f, fe_derived=True, matdb=matdb, warns=warns)
        if mode.key in ("Crpl", "LocBuck", "IrB1D"):
            # ASC29 concatenates single-sided rows before double-sided rows.
            double = f["Bar profile"] == "Double sided"
            f = pd.concat([f.loc[~double], f.loc[double]], ignore_index=True)
        if mode.key == "BuckOns":
            from_fe = f["Web geometrisi"] == FE_WEB
            f = pd.concat([f.loc[from_fe], f.loc[~from_fe]], ignore_index=True)
        prepared.append(reduce_asc29(f, mode.key, reduce_loads))
    return prepared


def _attach(mode, fe_df, tbl, load_src, warns, extra=()):
    if "Element ID" not in fe_df.columns:
        fe_df = fe_df.assign(**{"Element ID": pd.NA})
    cols = ["Property ID", "Subcase ID", "Element ID", load_src] + list(extra)
    drop = [c.name for c in mode.cols if c.kind == "calc"] + [c for c in cols if c != "Property ID" and c in tbl.columns]
    inputs = tbl.drop(columns=list(dict.fromkeys(drop)))
    if mode.key == "StrCon":
        f = inputs.merge(fe_df[cols], on="Property ID", how="inner")
    else:
        f = fe_df[cols].merge(inputs, on="Property ID", how="inner")
    missing = set(tbl["Property ID"]) - set(f["Property ID"])
    if missing:
        warns.append(f"{mode.title}: FE'de yük bulunamadı -> {sorted(int(x) for x in missing)}")
    return f


def _buckons_finalize(f, from_fe):
    nx, ny, nxy = f["Nx Average"], f["Ny Average"], f["Nxy Average"]
    f["Load Case Name"] = f["Subcase ID"]
    m = f["Web geometrisi"] == FE_WEB
    if m.any():
        lx, ly = f["Panel Length X"], f["Panel Length Y"]
        xl, yl = lx > ly, ly > lx
        ser = lambda cond, a, b: pd.Series(np.where(cond, f[a], f[b]), index=f.index)
        f.loc[m, "X Web Width (mm)"] = ser(xl, "Long Edge St. Width", "Short Edge St. Width")[m]
        f.loc[m, "Y Web Width (mm)"] = ser(yl, "Long Edge St. Width", "Short Edge St. Width")[m]
        xn = np.round(ser(xl, "Long Edge St. Thickness", "Short Edge St. Thickness") * 10 / 4, 0)
        yn = np.round(ser(yl, "Long Edge St. Thickness", "Short Edge St. Thickness") * 10 / 4, 0)
        for i in range(1, 5):
            f.loc[m, f"n{i} wx (ply{i})"] = xn[m]
            f.loc[m, f"n{i} wy (ply{i})"] = yn[m]
    f["NxU"], f["NxL"], f["NyU"], f["NyL"], f["Nxy"] = nx, nx, ny, ny, nxy
    return f


def _apply_mode_rules(mode, f, fe_derived, matdb=None, warns=None):
    f = f.copy()
    warns = warns if warns is not None else []
    if mode.key == "BuckOns":
        return _buckons_finalize(f, fe_derived)
    if mode.key == "StrCon":
        if "Temperature" not in f.columns:
            f["Temperature"] = 23.0
        t_man = pd.to_numeric(f.get("Temperature (°C)", pd.Series(np.nan, index=f.index)), errors="coerce")
        f["Temperature"] = t_man.where(t_man.notna(), pd.to_numeric(f["Temperature"], errors="coerce").fillna(23.0))
        if not fe_derived:
            for c in ("Sy", "Sxy"):
                if c in f.columns:
                    f[c] = pd.to_numeric(f[c], errors="coerce").fillna(0.0)
        f = _lookup_allowable(f, matdb, warns)
        return f.reset_index(drop=True)
    if mode.key == "UNTCHD":
        t_fe = pd.to_numeric(f["Temperature"], errors="coerce").fillna(23.0) if "Temperature" in f.columns else pd.Series(23.0, index=f.index)
        t_man = pd.to_numeric(f["Temperature (°C)"], errors="coerce")
        t_fin = t_man.where(t_man.notna(), t_fe).clip(-55.0, 130.0)
        f["Temperature (°C)"] = t_fin
        f["Environment"] = f["Environment"].replace("", "HW").fillna("HW")
        if fe_derived:
            f["Nx (N/mm)"] = f["Nx"]
            f["Ny (N/mm)"] = f["Ny"]
            f["Nxy (N/mm)"] = f["Nxy"]
            f["Mx (N.mm/mm)"] = f["Mx"]
            f["My (N.mm/mm)"] = f["My"]
            f["Mxy (N.mm/mm)"] = f["Mxy"]
        else:
            for c in ("Ny (N/mm)", "Nxy (N/mm)", "Mx (N.mm/mm)", "My (N.mm/mm)", "Mxy (N.mm/mm)"):
                if c in f.columns:
                    f[c] = pd.to_numeric(f[c], errors="coerce").fillna(0.0)
        return f
    if mode.key == "ERES":
        t_fe = pd.to_numeric(f["Temperature"], errors="coerce").fillna(23.0) if "Temperature" in f.columns else pd.Series(23.0, index=f.index)
        t_man = pd.to_numeric(f["Temperature (°C)"], errors="coerce")
        t_fin = t_man.where(t_man.notna(), t_fe).clip(-55.0, 130.0)
        f["Temperature (°C)"] = t_fin
        f["Environment"] = f["Environment"].replace("", "HW").fillna("HW")
        curv = pd.to_numeric(f["Curvature"], errors="coerce").fillna(0.0)
        f["Curvature"] = np.where(curv == 0.0, 1e7, curv)
        if fe_derived:
            f["Nx Average"] = f["Nx Average"]
            f["Ny Average"] = f["Ny Average"]
            f["Nxy Average"] = f["Nxy Average"]
        else:
            for c in ("Ny Average", "Nxy Average"):
                if c in f.columns:
                    f[c] = pd.to_numeric(f[c], errors="coerce").fillna(0.0)
        return f
    if mode.key == "TRES":
        t_fe = pd.to_numeric(f["Temperature"], errors="coerce").fillna(23.0) if "Temperature" in f.columns else pd.Series(23.0, index=f.index)
        t_man = pd.to_numeric(f["Temperature (°C)"], errors="coerce")
        t_fin = t_man.where(t_man.notna(), t_fe).clip(-55.0, 130.0)
        f["Temperature (°C)"] = t_fin
        f["Environment"] = f["Environment"].replace("", "HW").fillna("HW")
        if not fe_derived:
            for c in ("Ny Average", "Nxy Average", "Mx Average", "My Average", "Mxy Average"):
                if c in f.columns:
                    f[c] = pd.to_numeric(f[c], errors="coerce").fillna(0.0)
        return f

    dbl = f.get("Bar profile", pd.Series("", index=f.index)) == "Double sided"
    if mode.key == "Crpl":
        if fe_derived:
            f[mode.load_col] = f["Axial Force"]
            f.loc[dbl, mode.load_col] /= 2
        f.loc[dbl, "b1 (mm)"] /= 2
    elif mode.key == "LocBuck":
        ax = f["Axial Force"] if fe_derived else f[mode.load_col]
        auto_nx = ax / f["b (mm)"]
        auto_nx = auto_nx.where(~dbl, auto_nx / 2)
        f["Nx, flange (N/mm)"] = f["Nx, flange (N/mm)"].where(f["Nx, flange (N/mm)"].notna(), auto_nx)
        f.loc[dbl, "b (mm)"] /= 2
        f[mode.load_col] = ax
    return f


# ------------------------------------------------------------------ Web/Bar Input -> mod tabloları (otomatik senkron)
def total_plies(material, t):
    """Metalik: 10 ply/mm (3 mm -> 30 -> 8/8/7/7). Kompozit: ceil(t / ply kalınlığı)."""
    pt = _ply_t_mm(material)
    return int(np.ceil(float(t) / pt - 1e-9)) if pt else int(round(10.0 * float(t)))


def thk_from_plies(material, n_total):
    pt = _ply_t_mm(material)
    return float(n_total) * (pt if pt is not None else 0.1)


def apply_web_material_ply_rules(web_df: pd.DataFrame) -> pd.DataFrame:
    """Web kalınlık (t [mm] / Panel average thickness) ve ply1..ply4 dizilimini senkronlar."""
    df = coerce_table(web_df, WEB_INPUT)
    ply_names = ["ply1", "ply2", "ply3", "ply4"]
    for idx, r in df.iterrows():
        mat = r["Material"]
        p_vals = [int(r[c]) if pd.notna(r[c]) else 0 for c in ply_names]
        t_val = r["t [mm]"]
        if is_composite_material(mat):
            pt = _ply_t_mm(mat)
            if pt is not None and sum(p_vals) > 0:
                df.at[idx, "t [mm]"] = round(sum(p_vals) * pt, 4)
            elif pd.notna(t_val) and float(t_val) > 0:
                splits = ply_split(total_plies(mat, float(t_val)))
                for col_n, sp_v in zip(ply_names, splits):
                    df.at[idx, col_n] = sp_v
                if pt is not None:
                    df.at[idx, "t [mm]"] = round(sum(splits) * pt, 4)
        else:
            if pd.notna(t_val):
                n_plies = int(round(10.0 * float(t_val)))
                splits = ply_split(n_plies)
                for col_n, sp_v in zip(ply_names, splits):
                    df.at[idx, col_n] = sp_v
    return df


def apply_input_thickness(df, mask, values, kind):
    """Apply a sized physical thickness and update composite ply inputs together."""
    df.loc[mask, "t [mm]"] = values
    if kind == "web":
        for i in df.index[mask]:
            mat, thickness = df.at[i, "Material"], df.at[i, "t [mm]"]
            if is_composite_material(mat) and pd.notna(thickness):
                for group, count in enumerate(ply_split(total_plies(mat, thickness)), 1):
                    df.at[i, f"ply{group}"] = count


def _key(vals):
    out = []
    for v in vals:
        if v is None or v is pd.NA or (isinstance(v, float) and np.isnan(v)):
            out.append(None)
        elif isinstance(v, (int, float, np.integer, np.floating)):
            out.append(round(float(v), 6))
        else:
            out.append(str(v))
    return out


def _neighbor_geom(ids, bar):
    """Komşu bar'ların ortalama genişliği / kalınlığı (doğrudan Bar Input'tan)."""
    ws, ts, used, mat = [], [], [], None
    for pid in ids:
        r = bar[bar["Property ID"] == pid]
        if r.empty:
            continue
        r = r.iloc[0]
        if pd.isna(r["Width [mm]"]) or pd.isna(r["t [mm]"]):
            continue
        ws.append(float(r["Width [mm]"]))
        ts.append(float(r["t [mm]"]))
        used.append((int(pid), ws[-1], ts[-1]))
        mat = mat or r["Material"]
    if not ws:
        return None
    return float(np.mean(ws)), float(np.mean(ts)), mat, used


def _src_map(key, kind, r, bar):
    """Bir Web/Bar Input satırından mod tablosu sütunlarına gidecek değerler: (mapping, defaults)."""
    mat = r["Material"] if (pd.notna(r["Material"]) and str(r["Material"]).strip() != "") else MAT_2050
    if kind == "web" and is_composite_material(mat):
        sp = [int(r[f"ply{i + 1}"]) if pd.notna(r.get(f"ply{i + 1}", np.nan)) else 0 for i in range(4)]
        t_val = r["t [mm]"] if pd.notna(r["t [mm]"]) else np.nan
    else:
        t = r["t [mm]"]
        ok = pd.notna(t)
        sp = ply_split(total_plies(mat, float(t))) if ok else [0, 0, 0, 0]
        t_val = float(t) if ok else np.nan

    w_val = float(r["Width [mm]"]) if pd.notna(r.get("Width [mm]", np.nan)) else np.nan
    prof = r.get("Bar profile", "Single sided") or "Single sided"

    if key == "Crpl":
        return {"Bar profile": prof, "Material": mat, "b1 (mm)": w_val, "t1 (mm)": t_val}, {}
    if key == "LocBuck":
        return {"Bar profile": prof, "Material 1": mat,
                **{f"n{i + 1} (ply{i + 1})": sp[i] for i in range(4)}}, {}
    if key in ("IrB1D", "IrB2D"):
        if not is_composite_material(mat) and pd.notna(t_val):
            sp = [int(float(t_val) * 10 + 1e-9), 0, 0, 0]
        m = {"Plate Material": mat, **{f"n{i + 1} (ply{i + 1})": sp[i] for i in range(4)}}
        d = ({"Pin Specification": "NAS1151E-1158E", "Strength Calculation": "Tail side"} if key == "IrB1D"
             else {"Pin Specification": "HST 756", "Strength Calculation": "Head side"})
        return m, d
    if key == "StrCon":
        m = {"Material": mat, "t [mm]": t_val}
        return m, {"Hole Geometry": "Open Hole", "Dhole": 6.35, "Dhole 2": 0.0, "Hc / angle": 0.0, "Length": 200.0, "Width": 100.0}
    if key == "BuckOns":
        m = {"Material": mat, **{f"n{i + 1}": sp[i] for i in range(4)}}
        for src_col, dst_col in (
            ("Panel Length X", "a (mm)"),
            ("Panel Length Y", "b (mm)"),
            ("Radius of Curvature X", "Rx (mm)"),
            ("Radius of Curvature Y", "Ry (mm)"),
        ):
            val = r.get(src_col, np.nan)
            if pd.notna(val):
                m[dst_col] = float(val)
        for ax in ("X", "Y"):
            ids = [int(x) for x in (r[f"{ax}1 Bar"], r[f"{ax}2 Bar"]) if pd.notna(x)]
            g = _neighbor_geom(ids, bar) if ids else None
            if g:
                w, tt, bm, _ = g
                spx = ply_split(int(round(10.0 * float(tt))))
                m[f"{ax} Web Width (mm)"] = w
                for i in range(4):
                    m[f"n{i + 1} w{ax.lower()} (ply{i + 1})"] = spx[i]
        return m, {}
    if key in ("UNTCHD", "ERES", "TRES"):
        m = {"Material": mat, **{f"n{i + 1} (ply{i + 1})": sp[i] for i in range(4)}}
        if key == "ERES":
            rx = r.get("Radius of Curvature X", np.nan)
            if pd.notna(rx) and float(rx) != 0.0:
                m["Curvature"] = float(rx)
        elif key == "TRES":
            py = r.get("Panel Length Y", np.nan)
            if pd.notna(py) and float(py) > 0.0:
                m["Panel Width (mm)"] = float(py)
        return m, {}
    return {}, {}


def source_rows(key, web, bar):
    web, bar = coerce_table(web, WEB_INPUT), coerce_table(bar, BAR_INPUT)
    rows = []
    if key in ("Crpl", "LocBuck", "IrB1D"):
        for _, r in bar[bar["Property ID"].notna()].iterrows():
            m, d = _src_map(key, "bar", r, bar)
            rows.append(dict(pid=int(r["Property ID"]), kind="bar", fm=key, mapping=m, defaults=d))
    if key in ("StrCon", "IrB2D", "BuckOns", "UNTCHD", "ERES", "TRES"):
        for _, r in web[web["Property ID"].notna()].iterrows():
            m, d = _src_map(key, "web", r, bar)
            rows.append(dict(pid=int(r["Property ID"]), kind="web", fm=key, mapping=m, defaults=d))
    for r in rows:
        r["key"] = _key(list(r["mapping"].values()))
    return rows


def sync_mode_table(mode, tbl, rows, enabled, snap, force=None):
    """Kaynak satırları mod tablosuna her zaman güncel şekilde yansıtır."""
    tbl, snap, changed, add = coerce_table(tbl, mode.cols), dict(snap), False, []
    source_ids = {str(r["pid"]) for r in rows}
    orphan_ids = set(snap) - source_ids
    if orphan_ids:
        orphan_mask = tbl["Property ID"].map(lambda p: pd.notna(p) and str(int(p)) in orphan_ids)
        tbl = tbl.loc[~orphan_mask].reset_index(drop=True)
        for pid in orphan_ids:
            snap.pop(pid, None)
        changed = True
    pos = {int(p): i for i, p in zip(tbl.index, tbl["Property ID"]) if pd.notna(p)}
    for r in rows:
        pid, sk = r["pid"], str(r["pid"])
        if pid in pos:
            i = pos[pid]
            row_changed = False
            for k, v in r["mapping"].items():
                cur_v = tbl.at[i, k]
                same = (pd.isna(cur_v) and pd.isna(v)) or (
                    not pd.isna(cur_v) and not pd.isna(v) and str(cur_v) == str(v)
                )
                if not same:
                    tbl.at[i, k] = v
                    row_changed = True
            if row_changed:
                changed = True
            snap[sk] = r["key"]
        elif enabled(r["kind"], r["fm"], pid):
            row = new_row(mode.cols)
            row["Property ID"] = pid
            row.update(r["defaults"])
            row.update(r["mapping"])
            add.append(row)
            snap[sk] = r["key"]
            changed = True
    if add:
        tbl = pd.concat([tbl, pd.DataFrame(add)], ignore_index=True)
    return coerce_table(tbl, mode.cols), snap, changed


def fm_sync(fm_df, pids, cols):
    names = [c.name for c in cols if c.name != "Property ID"]
    old = {}
    if len(fm_df):
        for p, row in zip(fm_df["Property ID"], fm_df[names].to_dict("records")):
            if pd.notna(p):
                old[int(p)] = row
    seen, rows = set(), []
    for p in pids:
        if p in seen:
            continue
        seen.add(p)
        r = old.get(p, {})
        rows.append({"Property ID": p, **{n: (r.get(n) or FM_YES) for n in names}})
    new = coerce_table(pd.DataFrame(rows, columns=["Property ID"] + names), cols)
    return new, not new.equals(coerce_table(fm_df, cols))


def fm_lookup(fm_df, col):
    if fm_df is None or fm_df.empty or col not in fm_df.columns:
        return {}
    return {int(p): v for p, v in zip(fm_df["Property ID"], fm_df[col]) if pd.notna(p)}


def thickness_per_pid(mode, results):
    r = results.groupby("Property ID", sort=False).first()
    if mode.thk_kind == "crpl":
        return r["t1 (mm)"].astype(float)
    if mode.thk_kind == "strcon":
        return r["t [mm]"].astype(float)
    matcol = {"LocBuck": "Material 1", "IrB1D": "Plate Material", "IrB2D": "Plate Material",
              "BuckOns": "Material", "UNTCHD": "Material", "ERES": "Material", "TRES": "Material"}[mode.key]
    return pd.Series({pid: thk_from_plies(row[matcol], sum(float(row[c]) for c in mode.ply_cols))
                      for pid, row in r.iterrows()})


def critical_summary(df, kind):
    """ASC29 backend: only RFs evaluated at the governing thickness compete."""
    df = coerce_table(df, summary_cols(kind))
    modes = SUM_MODES[kind]
    th = df[[f"{m} Thickness" for m in modes]].to_numpy(float)
    rf = df[[f"{m} RF" for m in modes]].to_numpy(float)
    valid_th = np.isfinite(th) & (th > 0)
    max_th = np.max(np.where(valid_th, th, -np.inf), axis=1)
    valid = (valid_th & np.isclose(th, max_th[:, None], rtol=1e-5, atol=1e-8)
             & ~np.isnan(rf) & (rf >= 0))
    df["Thickness [mm]"] = np.where(np.isfinite(max_th), max_th, np.nan)
    df["Critical RF"] = np.nan
    df["Critical Failure Mode"] = ""
    df["Critical Loadcase"] = ""
    for i in np.flatnonzero(valid.any(axis=1)):
        eligible = np.flatnonzero(valid[i])
        j = eligible[np.argmin(rf[i, eligible])]
        key = modes[j]
        df.at[i, "Critical RF"] = rf[i, j]
        df.at[i, "Critical Failure Mode"] = key
        df.at[i, "Critical Loadcase"] = df.at[i, f"{key} Loadcase"]
    return df


def summary_update(df, kind, mode_name, per, overwrite=False):
    cols = summary_cols(kind)
    df = coerce_table(df, cols)
    if mode_name not in SUM_MODES[kind]:
        return df
    df = df.drop_duplicates("Property ID", keep="last").reset_index(drop=True)
    for r in per.to_dict("records"):
        if pd.isna(r["Property ID"]):
            continue
        pid = int(r["Property ID"])
        idx = df.index[df["Property ID"] == pid]
        if len(idx) == 0:
            df = coerce_table(pd.concat([df, pd.DataFrame([dict(new_row(cols), **{"Property ID": pid})])],
                                        ignore_index=True), cols)
            i = df.index[-1]
        else:
            i = idx[0]
        df.at[i, "PSRFC Durum"] = ""
        df.at[i, f"{mode_name} RF"] = r["RF"]
        df.at[i, f"{mode_name} Loadcase"] = "" if pd.isna(r["Loadcase"]) else str(r["Loadcase"])
        df.at[i, f"{mode_name} Thickness"] = r["Thickness"]
    df = critical_summary(df, kind)
    incomplete = df["PSRFC Durum"].astype(str).str.startswith(("Eksik/hatalı RF", "Sizing sonucu eksik"))
    df.loc[incomplete, ["Critical RF", "Critical Failure Mode", "Critical Loadcase"]] = [np.nan, "", ""]
    return df


def summary_per(mode, results, summary):
    th = thickness_per_pid(mode, results)
    s = summary.copy()
    return pd.DataFrame({"Property ID": s["Property ID"], "RF": s["Min RF"], "Loadcase": s["Kritik Subcase"],
                         "Thickness": s["Property ID"].map(th)})


# ------------------------------------------------------------------ Eski Excel'den içe aktarma (new_asc_scr_29.py dir/sheets)
def legacy_import(path: str) -> dict:
    sheets = pd.read_excel(path, sheet_name=None)
    out = {"dirs": {}, "bar": None, "web": None, "matdb": None, "tables": {}, "settings": {}, "info": []}

    if "dir" in sheets:
        d = sheets["dir"]
        a = d["address"]
        g = lambda i: "" if i >= len(a) or pd.isna(a.iloc[i]) else str(a.iloc[i])
        fmt = _fmt_flag(d["format flag"].iloc[0]) if "format flag" in d.columns else "csv"
        if fmt == "h5":
            all_val = g(6)
            asis_val = g(7)
            ideal_val = g(8)
        else:
            all_val = ",".join(x for x in (g(0), g(2)) if x)
            asis_val = g(1)
            ideal_val = g(1)
        out["dirs"] = {
            "all_load": all_val,
            "avg_asis_load": asis_val,
            "avg_ideal_load": ideal_val,
            "toolbox_path": g(12), "output_dir": g(13), "ritz_dir": g(14),
            "load_format": fmt,
        }
        out["info"].append("dir sayfası okundu (ALL / AVG As-Is / AVG Idealized yük alanlarına eşlendi)")

    if "Input Settings" in sheets:
        try:
            out["settings"] = _legacy_settings(sheets["Input Settings"])
            out["info"].append("Input Settings okundu")
        except Exception as e:
            out["info"].append(f"Input Settings okunamadı: {e}")

    prof = {}
    for sn in ("Crippling", "Local Buckling", "Interrivet Buckling(1D)"):
        if sn in sheets and "Bar profile" in sheets[sn].columns:
            for p, v in zip(sheets[sn]["Property ID"], sheets[sn]["Bar profile"]):
                prof.setdefault(p, v)

    if "Bar Strength" in sheets:
        b = sheets["Bar Strength"]
        bar = pd.DataFrame({"Property ID": b["Property ID"], "Material": b["Material"],
                            "Width [mm]": b["w"], "t [mm]": b["t"]})
        bar["Bar profile"] = bar["Property ID"].map(prof).fillna("Single sided")
        out["bar"] = coerce_table(bar, BAR_INPUT)
        out["info"].append(f"Bar Input: {len(bar)} satır")

    if "Material Strength" in sheets and {"Property ID", "Material", "t [mm]"} <= set(sheets["Material Strength"].columns):
        web = coerce_table(sheets["Material Strength"][["Property ID", "Material", "t [mm]"]], WEB_INPUT)
        out["web"] = apply_web_material_ply_rules(web)
        out["info"].append(f"Web Input: {len(out['web'])} satır")

    if "MATERIAL_DATABASE" in sheets:
        mdb = empty_matdb()
        sn = "MATERIAL_DATABASE"
        if set(MATDB_COLS["strength"]) <= set(sheets[sn].columns):
            mdb["strength"] = sheets[sn][MATDB_COLS["strength"]].dropna(subset=["Material"]).reset_index(drop=True)
        out["matdb"] = mdb
        out["info"].append(f"Malzeme DB (Strength): {len(mdb['strength'])} satır")

    if "Open Hole Stress Calculation" in sheets:
        s = sheets["Open Hole Stress Calculation"]
        t_map = dict(zip(out["web"]["Property ID"], out["web"]["t [mm]"])) if out["web"] is not None else {}
        t = pd.DataFrame({
            "Property ID": s["Property ID"],
            "Material": s["Material"],
            "t [mm]": s["Property ID"].map(t_map),
            "Hole Geometry": s.get("Hole Geometry"),
            "Dhole": s.get("Dhole"),
            "Dhole 2": s.get("Dhole 2"),
            "Hc / angle": s.get("Hc / angle"),
            "Length": s.get("Length"),
            "Width": s.get("Width"),
        })
        out["tables"]["StrCon"] = _with_defaults(STRESS_CONCENTRATION, t)
    if "Crippling" in sheets:
        s = sheets["Crippling"]
        t = pd.DataFrame({"Property ID": s["Property ID"], "Bar profile": s.get("Bar profile"),
                          "Material": s["Material"], "b1 (mm)": s["b1 (mm)"], "t1 (mm)": s["t1 (mm)"]})
        out["tables"]["Crpl"] = _with_defaults(CRIPPLING, t)
    if "Local Buckling" in sheets:
        s = sheets["Local Buckling"]
        t = pd.DataFrame({"Property ID": s["Property ID"], "Bar profile": s.get("Bar profile"),
                          "a (mm)": s["a(mm)"], "b (mm)": s["b(mm)"], "Material 1": s["Material"],
                          **{f"n{i} (ply{i})": s[f"n{i}"] for i in range(1, 5)}})
        out["tables"]["LocBuck"] = _with_defaults(LOCAL_BUCKLING, t)
    try:
        bo = pd.read_excel(path, sheet_name="Buckling Onset", header=2)
        if "Property ID" in bo.columns:
            bo = bo[bo["Property ID"].notna()].copy()
            bo["Web geometrisi"] = np.where(bo.get("n1 wx (ply1)") == 9999, FE_WEB, "Girdi")
            keep = bo["Web geometrisi"] == FE_WEB
            for c in [c for c in bo.columns if " wx (" in c or " wy (" in c]:
                bo.loc[keep, c] = 0
            out["tables"]["BuckOns"] = _with_defaults(BUCKLING_ONSET, bo)
    except Exception:
        pass
    if "Interrivet Buckling(1D)" in sheets:
        s = sheets["Interrivet Buckling(1D)"]
        t = pd.DataFrame({"Property ID": s["Property ID"], "Plate Material": s["Material"],
                          **{f"n{i + 1} (ply{i + 1})": (10 * s["t"]).fillna(0).astype(int) if i == 0 else 0 for i in range(4)},
                          "Pin Specification": s["Pin Specification"],
                          "Strength Calculation": s["Strength Calculation"], "Rivet pitch (mm)": s["Rivet pitch"]})
        out["tables"]["IrB1D"] = _with_defaults(INTERRIVET_1D, t)
    if "Interrivet Buckling(2D)" in sheets:
        s = sheets["Interrivet Buckling(2D)"].copy()
        metal = s["n1"].isna()
        s.loc[metal, "n1"] = (10 * s.loc[metal, "t"]).astype(int)
        s.loc[metal, ["n2", "n3", "n4"]] = 0
        s[["n2", "n3", "n4"]] = s[["n2", "n3", "n4"]].fillna(0)
        t = pd.DataFrame({"Property ID": s["Property ID"], "Plate Material": s["Material"],
                          **{f"n{i} (ply{i})": s[f"n{i}"] for i in range(1, 5)},
                          "Pin Specification": s["Pin Specification"],
                          "Strength Calculation": s["Strength Calculation"], "Rivet pitch (mm)": s["Rivet pitch"]})
        out["tables"]["IrB2D"] = _with_defaults(INTERRIVET_2D, t)
    if "Composite Unnotched Strength" in sheets:
        s = sheets["Composite Unnotched Strength"]
        t = pd.DataFrame({"Property ID": s["Property ID"], "Material": s["Material"],
                          **{f"n{i} (ply{i})": s[f"n{i}"] for i in range(1, 5)}})
        out["tables"]["UNTCHD"] = _with_defaults(UNNOTCHED_STRENGTH, t)
    if "Composite Edge Residual Str" in sheets:
        s = sheets["Composite Edge Residual Str"]
        t = pd.DataFrame({"Property ID": s["Property ID"], "Material": s["Material"],
                          "Curvature": s.get("Curvature", 1e7),
                          **{f"n{i} (ply{i})": s[f"n{i}"] for i in range(1, 5)}})
        out["tables"]["ERES"] = _with_defaults(EDGE_RESIDUAL_STR, t)
    if "Composite Tr. Residual Str" in sheets:
        s = sheets["Composite Tr. Residual Str"]
        t = pd.DataFrame({
            "Property ID": s["Property ID"], "Material": s["Material"],
            **{f"n{i} (ply{i})": s[f"n{i}"] for i in range(1, 5)},
            "Elastic Modulus": s.get("Elastic Modulus"),
            "Panel Width (mm)": s.get("Panel Width (mm)"),
            "Stiffener Flange Width (mm)": s.get("Stiffener Flange Width (mm)"),
            "Impactor Diameter (mm)": s.get("Impactor Diameter (mm)"),
            "Impactor Material": s.get("Impactor Material"),
            "Impact Energy (J)": s.get("Impact Energy (J)"),
            "Cut-off Dent Depth (mm)": s.get("Cut-off Dent Depth (mm)"),
        })
        out["tables"]["TRES"] = _with_defaults(TRANSVERSE_RESIDUAL_STR, t)

    for k, v in out["tables"].items():
        out["info"].append(f"{k}: {len(v)} satır")
    return out


def _fmt_flag(v) -> str:
    s = str(v).strip().lower()
    if s in ("csv", "h5"):
        return s
    try:
        return "h5" if int(float(s)) == 1 else "csv"
    except ValueError:
        return "csv"


def _legacy_settings(sheet: pd.DataFrame) -> dict:
    d = sheet.iloc[:, :8].copy()
    d.columns = [str(i) for i in range(1, d.shape[1] + 1)]
    names = d["2"].dropna()

    def col(c, drop0=True):
        s = d[c].dropna()
        return s.drop(labels=[0], errors="ignore") if drop0 else s

    cols = {"run": col("3"), "source": col("4"), "sizing": col("5"), "reduction": col("6"),
            "sizing_src": col("7"), "rfcheck_src": col("8")}
    res = {}
    valid_keys = set(MODES) | set(AMODES)
    for i, name in enumerate(names):
        raw_k = str(name).strip()
        key = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
        if key not in valid_keys:
            continue
        vals = {}
        for opt, s in cols.items():
            if i < len(s):
                try:
                    vals[opt] = int(float(s.iloc[i]))
                except (TypeError, ValueError):
                    pass
        cur = res.setdefault(key, {})
        for opt, v in vals.items():
            cur[opt] = max(cur.get(opt, v), v) if opt == "run" else cur.get(opt, v)
    return res


def _with_defaults(mode, partial: pd.DataFrame) -> pd.DataFrame:
    df = partial.copy()
    for c in mode.cols:
        if c.name not in df.columns or df[c.name].isna().all():
            if c.kind != "calc" and c.default != "":
                df[c.name] = c.default
    return coerce_table(df, mode.cols)


# ------------------------------------------------------------------ toolbox modları için boyutlandırma
SIZE_COL_MAT = {
    "Crpl": "Material", "LocBuck": "Material 1", "IrB1D": "Plate Material", "IrB2D": "Plate Material",
    "UNTCHD": "Material", "ERES": "Material", "TRES": "Material", "StrCon": "Material", "BuckOns": "Material",
}
SIZING_TB_DEFAULTS = dict(t0=1.2, t1=10.0, dt=0.1, target=1.0, rf_min=1.0, rf_max=1.25, rule="min_area")


def _set_thk(mode, df, t, round_up=False):
    t = np.broadcast_to(np.asarray(t, float), (len(df),))
    if not (np.isfinite(t) & (t > 0)).all():
        raise ValueError("Kalınlık pozitif ve sonlu olmalı.")
    if mode.thk_kind == "crpl":
        df["t1 (mm)"] = t
    elif mode.thk_kind == "strcon":
        df["t [mm]"] = t
        if {"Nx", "Ny", "Nxy", "Mx", "My", "Mxy"} <= set(df.columns):
            fe = df[["Nx", "Ny", "Nxy", "Mx", "My", "Mxy"]].notna().any(axis=1)
            st = _strcon_shell_stresses(df.loc[fe])
            df.loc[fe, ["Sx", "Sy", "Sxy"]] = st[["Sx", "Sy", "Sxy"]]
    else:
        units = np.array([_ply_t_mm(m) or 0.1 for m in df[SIZE_COL_MAT[mode.key]]])
        count = np.ceil(t / units - 1e-9) if round_up else np.rint(t / units)
        count = np.maximum(count, 1).astype(int)
        groups = ply_split_arr(count)
        if mode.key in ("IrB1D", "IrB2D"):
            metal = ~df[SIZE_COL_MAT[mode.key]].map(is_composite_material).to_numpy(bool)
            groups = [np.where(metal, count if i == 0 else 0, values)
                      for i, values in enumerate(groups)]
        for c, values in zip(mode.ply_cols, groups):
            df[c] = values


def _cur_thk(mode, f):
    if mode.thk_kind == "crpl":
        return f["t1 (mm)"].astype(float)
    if mode.thk_kind == "strcon":
        return f["t [mm]"].astype(float)
    units = f[SIZE_COL_MAT[mode.key]].map(lambda m: _ply_t_mm(m) or 0.1)
    return f[mode.ply_cols].astype(float).sum(axis=1) * units


def sizing_grid(p, unit=None):
    T = _grid(float(p["t0"]), float(p["t1"]), float(p["dt"]))
    if not (np.isfinite(T) & (T > 0)).all():
        raise ValueError("Kalınlık aralığı pozitif ve sonlu olmalı.")
    if unit:
        T = np.unique(np.ceil(T / unit - 1e-9) * unit)
        T = T[T <= float(p["t1"]) + 1e-8]
    if not len(T):
        raise ValueError("Aralıkta üretilebilir kalınlık yok.")
    return T


def governing_result(results, rf_col):
    values = pd.to_numeric(results[rf_col], errors="coerce").to_numpy(float)
    invalid = np.isnan(values) | (values < 0)
    if not len(values) or invalid.any():
        return np.nan, ""
    j = int(np.argmin(values))
    return float(values[j]), results["Subcase ID"].iloc[j]


def sizing_status(rf, p):
    if pd.isna(rf):
        return "HATA: RF hesaplanamadı"
    lower = float(p.get("rf_min", p["target"]))
    upper = float(p.get("rf_max", 0))
    if rf < lower:
        return "RF alt sınırın altında"
    if upper > 0 and rf > upper:
        return "OK (RF aralığın üstünde)"
    return "OK (RF hedefi sağlandı)"


def size_toolbox_frame(mode, frame, toolbox, p, progress=None, log=print):
    base = run_frame(mode, frame, toolbox, None, log)
    rows = []
    for pid, g in frame.groupby("Property ID", sort=False):
        g = g.reset_index(drop=True)
        mat = g[SIZE_COL_MAT[mode.key]].iloc[0]
        unit = (_ply_t_mm(mat) or 0.1) if mode.thk_kind == "plies" else None
        T = sizing_grid(p, unit)
        rf_old, _ = governing_result(base[base["Property ID"] == pid], "RF_sz")
        rf_grid, subcases = [], []
        for start in range(0, len(T), max(1, 5000 // len(g))):
            ts = T[start:start + max(1, 5000 // len(g))]
            cand = pd.concat([g] * len(ts), ignore_index=True)
            _set_thk(mode, cand, np.repeat(ts, len(g)))
            result = run_frame(mode, cand, toolbox, None, log)
            for i in range(len(ts)):
                rf, sub = governing_result(result.iloc[i * len(g):(i + 1) * len(g)], "RF_sz")
                rf_grid.append(rf)
                subcases.append(sub)
        rf_grid = np.asarray(rf_grid)
        good = np.flatnonzero(~np.isnan(rf_grid))
        if len(good):
            K, _ = _select(rf_grid[good], T[good], p["target"], p["rule"],
                           rf_min=p.get("rf_min"), rf_max=p.get("rf_max"))
            k = good[K]
            t_new, rf_new, sub = T[k], rf_grid[k], subcases[k]
        else:
            t_new, rf_new, sub = np.nan, np.nan, ""
        row = {"Property ID": int(pid), "Material": mat, "t eski [mm]": float(_cur_thk(mode, g).iloc[0]),
               "t yeni [mm]": t_new, "RF eski": rf_old, "RF yeni": rf_new,
               "Kritik Subcase": sub, "Durum": sizing_status(rf_new, p)}
        if unit and pd.notna(t_new):
            row["Ply eski"] = "/".join(str(int(g[c].iloc[0])) for c in mode.ply_cols)
            selected_stack = g.iloc[[0]].copy()
            _set_thk(mode, selected_stack, t_new)
            row["Ply yeni"] = "/".join(str(int(selected_stack[c].iloc[0])) for c in mode.ply_cols)
        rows.append(row)
    return pd.DataFrame(rows)


def size_toolbox(mode, table, bar_input, dirs, reduce_loads, toolbox, p, progress=None, log=print, matdb=None):
    if not mode.thk_kind:
        raise ValueError(f"{mode.title} için boyutlandırma tanımlı değil.")
    frame, warns = build_frame(mode, table, bar_input, dirs, False, log, matdb=matdb)
    if frame is None:
        return pd.DataFrame(), warns
    return size_toolbox_frame(mode, frame, toolbox, p, progress, log), warns


# ==============================================================================
# 4b) ANALİTİK MODLAR (new_asc_scr_29.py: MtrStr & BarStr; DaDTS_W / DaDTS_B kaldırıldı)
# ==============================================================================
AMODES = {
    "MtrStr": dict(title="Material Strength (Web)", kind="web", regime="avg_ideal",
                   key_avg="ELFORCE_SHELL_COMBINED_AVERAGE", key_all="ELFORCE_SHELL_COMBINED",
                   temp=True, db="strength", active=True),
    "BarStr": dict(title="Bar Strength", kind="bar", regime="avg_ideal",
                   key_avg="ELFORCE_BAR_COMBINED_AVERAGE", key_all="ELFORCE_BAR_COMBINED",
                   temp=True, db="strength", active=True),
}
SIZING_RULES = [
    ("min_area", "En küçük kalınlık/alan – RF ≥ hedef (güvenli, önerilen)"),
    ("closest_above", "RF hedefe en yakın – RF ≥ hedef şartıyla"),
    ("closest_any", "RF hedefe en yakın – hedefin altı da olabilir"),
]
SIZING_DEFAULTS = {
    "bar": dict(t0=1.2, t1=20.0, dt=0.05, size_w=False, w0=10.0, w1=100.0, dw=1.0, target=1.0, rf_min=1.0, rf_max=1.25, rule="min_area"),
    "web": dict(t0=1.0, t1=10.0, dt=0.05, size_w=False, w0=0.0, w1=0.0, dw=0.0, target=1.0, rf_min=1.0, rf_max=1.25, rule="min_area"),
}
MATDB_COLS = {"strength": ["Temperature", "Material", "Allowable"]}


def empty_matdb():
    return {k: pd.DataFrame(columns=v) for k, v in MATDB_COLS.items()}


def analytic_data(key, dirs, inp, matdb, log=print):
    am, warns = AMODES[key], []
    fmt = dirs.get("load_format", "csv")
    path = load_path_for(dirs, am["regime"])
    log(f"{am['title']}: FE okunuyor ({am['regime']}, {fmt})...")
    df = read_fe("shell_avg" if am["kind"] == "web" else "bar_avg_full", fmt, path, am["key_avg"])
    if am["temp"]:
        temp_path = load_path_for(dirs, "all") or path
        fe_t = df["Temperature"] if "Temperature" in df.columns else None     # FE'nin kendi sıcaklığı (yedek)
        df = df.drop(columns=["Temperature"], errors="ignore").merge(
            read_temperature(fmt, temp_path, am["key_all"]), how="left", on=["Property ID", "Subcase ID"])
        if fe_t is not None:                  # 'all' dosyasından gelen sıcaklık öncelikli, yoksa FE'dekini kullan
            df["Temperature"] = df["Temperature"].where(df["Temperature"].notna(), fe_t.to_numpy())
    cols = ["Property ID", "Material", "t [mm]"] + (["Width [mm]"] if am["kind"] == "bar" else [])
    inp = coerce_table(inp, BAR_INPUT if am["kind"] == "bar" else WEB_INPUT)[cols]
    inp = inp[inp["Property ID"].notna()].drop_duplicates("Property ID", keep="last")
    bad = inp[inp[[c for c in cols if c != "Property ID"]].isna().any(axis=1)
              | (inp["Material"].astype(str).str.strip() == "")]
    if len(bad):
        warns.append(f"Eksik girdi -> atlandı: {sorted(int(x) for x in bad['Property ID'])}")
        inp = inp[~inp["Property ID"].isin(bad["Property ID"])]
    inp = inp.assign(**{"Property ID": inp["Property ID"].astype("int64")})
    miss = set(inp["Property ID"]) - set(df["Property ID"])
    if miss:
        warns.append(f"FE'de yük yok -> {sorted(int(x) for x in miss)}")
    df = df.merge(inp, on="Property ID", how="inner")
    df = _lookup_allowable(df, matdb, warns)
    return df.reset_index(drop=True), warns


def _ratio(avg, ns):
    with np.errstate(all="ignore"):
        r = np.asarray(avg, float) / np.asarray(ns, float)
    r = np.where(np.isnan(r), 1.0, r)
    return np.where(r < 0, np.nan, r)


def _loads(df, kind):
    f = lambda c: df[c].to_numpy(float)[:, None]
    if kind == "web":
        return dict(Nx=f("Nx Average"), Ny=f("Ny Average"), Nxy=f("Nxy Average"), Mx=f("Mx Average"),
                    My=f("My Average"), Mxy=f("Mxy Average"), allow=f("Allowable"),
                    r1=_ratio(df["Average Von Mises Z1"], df["N-Sigma Von Mises Z1"])[:, None],
                    r2=_ratio(df["Average Von Mises Z2"], df["N-Sigma Von Mises Z2"])[:, None])
    return dict(Fa=f("Axial Force"), Ma1=f("Bending Moment A1"), Ma2=f("Bending Moment A2"),
                Mb1=f("Bending Moment B1"), Mb2=f("Bending Moment B2"), S1=f("Shear Force 1"),
                S2=f("Shear Force 2"), Tq=f("Torque"), allow=f("Allowable"),
                r=_ratio(df["Average Von Mises"], df["N-Sigma Von Mises"])[:, None])


def _web_calc(L, t):
    with np.errstate(all="ignore"):
        S = t ** 2 / 6
        out = {}
        for z, sg in ((1, 1.0), (2, -1.0)):
            sx, sy, sxy = L["Nx"] / t + sg * L["Mx"] / S, L["Ny"] / t + sg * L["My"] / S, L["Nxy"] / t + sg * L["Mxy"] / S
            svm = (sx ** 2 + sy ** 2 - sx * sy + 3 * sxy ** 2) ** 0.5
            rf = L["allow"] / svm
            ns = np.divide(svm, L[f"r{z}"])
            rf_ns = L["allow"] / ns
            out[z] = (svm, rf, rf_ns, ns)
        rfs = np.stack(np.broadcast_arrays(out[1][1], out[2][1], out[1][2], out[2][2]), axis=0)
        crit = np.min(rfs, axis=0)
        valid = (t > 0) & np.isfinite(t) & (L["allow"] > 0) & np.isfinite(L["allow"])
        crit = np.where(valid, crit, np.nan)
    return out, crit


def _bar_calc(L, d1, d2):
    with np.errstate(all="ignore"):
        t, w = np.minimum(d1, d2), np.maximum(d1, d2)
        I11, I22 = t * w ** 3 / 12, w * t ** 3 / 12
        sa = L["Fa"] / (t * w)
        b1a, b2a = L["Ma1"] * w / (2 * I11), L["Ma2"] * t / (2 * I22)
        b1b, b2b = L["Mb1"] * w / (2 * I11), L["Mb2"] * t / (2 * I22)
        comb = [sa + s1 * b1 + s2 * b2 for b1, b2 in ((b1a, b2a), (b1b, b2b)) for s1, s2 in ((1, 1), (-1, 1), (1, -1), (-1, -1))]
        sm = np.max(np.abs(np.stack(np.broadcast_arrays(*comb), 0)), axis=0)
        a = 1 / (3 + 1.8 / (w / t))
        tt = L["Tq"] / (a * w * t ** 2)
        tau = ((L["S1"] / (t * w)) ** 2 + (L["S2"] / (t * w)) ** 2 + tt ** 2) ** 0.5
        vm = (sm ** 2 + 3 * tau ** 2) ** 0.5
        ns = vm / L["r"]
        rf_vm = L["allow"] / vm
        rf_ns = L["allow"] / ns
        crit = np.minimum(rf_vm, rf_ns)
        valid = (d1 > 0) & (d2 > 0) & np.isfinite(d1) & np.isfinite(d2) & (L["allow"] > 0) & np.isfinite(L["allow"])
        crit = np.where(valid, crit, np.nan)
    return (vm, ns, rf_vm, rf_ns), crit


def analytic_rf(key, data):
    kind = AMODES[key]["kind"]
    if data.empty:
        return pd.DataFrame(), pd.DataFrame()
    L = _loads(data, kind)
    ids = data[["Property ID", "Subcase ID", "Material"] + (["Temperature"] if "Temperature" in data else [])
               + ["Allowable"]].copy()
    if kind == "web":
        t = data["t [mm]"].to_numpy(float)[:, None]
        o, crit = _web_calc(L, t)
        ids["t [mm]"] = t[:, 0]
        for z in (1, 2):
            ids[f"Average Von Mises Z{z}"], ids[f"RF Average Von Mises Z{z}"] = o[z][0][:, 0], o[z][1][:, 0]
            ids[f"N-Sigma Von Mises Z{z}"], ids[f"RF N-Sigma Von Mises Z{z}"] = o[z][3][:, 0], o[z][2][:, 0]
    else:
        d1 = data["t [mm]"].to_numpy(float)[:, None]
        d2 = data["Width [mm]"].to_numpy(float)[:, None]
        (vm, ns, rvm, rns), crit = _bar_calc(L, d1, d2)
        ids["t [mm]"], ids["Width [mm]"] = d1[:, 0], d2[:, 0]
        ids["Average Von Mises"], ids["N-Sigma Von Mises"] = vm[:, 0], ns[:, 0]
        ids["RF Average Von Mises"], ids["RF N-Sigma Von Mises"] = rvm[:, 0], rns[:, 0]
    ids["RF_Most_Critical"] = crit[:, 0]
    res = ids.sort_values("RF_Most_Critical", na_position="first", kind="stable")
    res = res.drop_duplicates(["Property ID", "Subcase ID"]).reset_index(drop=True)
    rows = []
    for pid, g in res.groupby("Property ID", sort=False):
        rf, sub = governing_result(g, "RF_Most_Critical")
        row = {"Property ID": pid, "Material": g["Material"].iloc[0], "t [mm]": g["t [mm]"].iloc[0],
               "Min RF": rf, "Kritik Subcase": sub,
               "Durum": "HATA: Eksik RF" if pd.isna(rf) else "OK" if rf >= 1.0 else "RF < 1"}
        if kind == "bar":
            row["Width [mm]"] = g["Width [mm]"].iloc[0]
        rows.append(row)
    summ = pd.DataFrame(rows)
    return res, summ


def _grid(a, b, s):
    if not all(np.isfinite([a, b, s])) or s <= 0 or b < a:
        raise ValueError("Geçersiz sizing aralığı/adımı.")
    n = int(np.floor((b - a) / s + 1e-9)) + 1
    return np.round(a + s * np.arange(n), 6)


def _select(rf, area, target, rule, rf_min=None, rf_max=None):
    rf = np.where(np.isnan(rf), -np.inf, rf)
    rmin = float(target if rf_min is None else rf_min)
    rmax = float(0.0 if rf_max is None else rf_max)
    if rmax >= rmin and rmax > 0:
        in_band = np.flatnonzero((rf >= rmin) & (rf <= rmax))
        mid = 0.5 * (rmin + rmax)
        if len(in_band) > 0:
            b_idx = in_band[np.lexsort((np.abs(np.where(np.isinf(rf[in_band]), 1e18, rf[in_band]) - mid),
                                         np.round(area[in_band], 9)))]
            return int(b_idx[0]), None
        above = np.flatnonzero(rf >= rmin)
        if len(above) > 0:
            a_idx = above[np.argsort(np.where(np.isinf(rf[above]), 1e18, rf[above]), kind="stable")]
            return int(a_idx[0]), "Aralıkta sağlanamadı"
        return int(np.argmax(rf)), "Aralıkta sağlanamadı"
    feas = np.flatnonzero(rf >= target)
    if rule == "closest_any":
        return int(np.argmin(np.abs(np.where(np.isinf(rf), 1e18, rf) - target))), None
    if len(feas) == 0:
        return int(np.argmax(rf)), "Aralıkta sağlanamadı"
    if rule == "closest_above":
        return int(feas[np.argmin(np.where(np.isinf(rf[feas]), 1e18, rf[feas]))]), None
    order = np.lexsort((np.where(np.isinf(rf[feas]), 1e18, rf[feas]), np.round(area[feas], 9)))
    return int(feas[order[0]]), None


def analytic_size(key, data, p, log=print):
    kind = AMODES[key]["kind"]
    T = sizing_grid(p)
    rows = []
    for pid, g in data.groupby("Property ID", sort=False):
        L = _loads(g, kind)
        T = sizing_grid(p, _ply_t_mm(g["Material"].iloc[0]))
        t_old = float(g["t [mm]"].iloc[0])
        w_old = float(g["Width [mm]"].iloc[0]) if kind == "bar" else np.nan
        if kind == "bar":
            W = _grid(p["w0"], p["w1"], p["dw"]) if p["size_w"] else np.array([w_old])
            TT, WW = [a.ravel() for a in np.meshgrid(T, W, indexing="ij")]
            M = _bar_calc(L, TT[None, :], WW[None, :])[1]
            rf_old = np.min(_bar_calc(L, np.array([[t_old]]), np.array([[w_old]]))[1], axis=0)[0]
            area = TT * WW
        else:
            TT, WW = T, None
            M = _web_calc(L, TT[None, :])[1]
            rf_old = np.min(_web_calc(L, np.array([[t_old]]))[1], axis=0)[0]
            area = TT
        rf_g = np.min(M, axis=0)
        rf_min = float(p.get("rf_min", p["target"]))
        rf_max = float(p.get("rf_max", 0.0))
        use_band = rf_max >= rf_min and rf_max > 0
        valid = np.flatnonzero(~np.isnan(rf_g) & (rf_g >= 0))
        if len(valid):
            candidate, why = _select(rf_g[valid], area[valid], p["target"], p["rule"], rf_min=rf_min, rf_max=rf_max)
            k = valid[candidate]
        else:
            k, why = 0, "HATA: RF hesaplanamadı"
        t_new = float(TT[k])
        w_new = float(WW[k]) if kind == "bar" else np.nan
        Mk = (_bar_calc(L, np.array([[t_new]]), np.array([[w_new]]))[1] if kind == "bar"
              else _web_calc(L, np.array([[t_new]]))[1])[:, 0]
        j = int(np.argmin(np.where(np.isnan(Mk), np.inf, Mk)))
        rf_new = float(rf_g[k])
        status = sizing_status(rf_new, p)
        row = {"Property ID": int(pid), "Material": g["Material"].iloc[0], "t eski [mm]": t_old, "t yeni [mm]": t_new}
        if kind == "bar":
            row.update({"w eski [mm]": w_old, "w yeni [mm]": w_new})
        if np.isnan(rf_new):
            status = "HATA: RF hesaplanamadı"
            t_new = w_new = np.nan
        row["t yeni [mm]"] = t_new
        if kind == "bar":
            row["w yeni [mm]"] = w_new
        row.update({"RF eski": float(rf_old), "RF yeni": rf_new, "Kritik Subcase": g["Subcase ID"].iloc[j] if pd.notna(rf_new) else "",
                    "Alan oranı (yeni/eski)": float(area[k] / (t_old * (w_old if kind == "bar" else 1.0))),
                    "Durum": status})
        rows.append(row)
    return pd.DataFrame(rows)


def sizing_per(rows):
    if rows.empty:
        return pd.DataFrame(columns=["Property ID", "RF", "Loadcase", "Thickness"])
    return rows[["Property ID", "RF yeni", "Kritik Subcase", "t yeni [mm]"]].rename(
        columns={"RF yeni": "RF", "Kritik Subcase": "Loadcase", "t yeni [mm]": "Thickness"})


def psrfc(kind, proposals, frames, expected, params, factories, log=print):
    """Check every enabled mode at the same property thickness and every available load row."""
    final = empty_table(summary_cols(kind))
    thickness = proposals.set_index("Property ID")["Thickness [mm]"].to_dict()
    # Round up once to a physical stack if any enabled mode uses plies.
    for key, frame in frames.items():
        if key in MODES and MODES[key].thk_kind == "plies":
            for pid, g in frame.groupby("Property ID"):
                t = thickness.get(pid, np.nan)
                if pd.notna(t):
                    unit = _ply_t_mm(g[SIZE_COL_MAT[key]].iloc[0]) or 0.1
                    thickness[pid] = float(np.ceil(t / unit - 1e-9) * unit)
    missing = {pid: [] for pids in expected.values() for pid in pids}
    status = {}
    for key, pids in expected.items():
        frame = frames.get(key)
        checked = []
        for pid in sorted(pids):
            t = thickness.get(pid, np.nan)
            g = frame[frame["Property ID"] == pid] if frame is not None else None
            if pd.isna(t) or g is None or g.empty:
                missing[pid].append(key)
        if frame is None or frame.empty:
            continue
        check = frame[frame["Property ID"].map(thickness).notna()].copy()
        if check.empty:
            continue
        t = check["Property ID"].map(thickness).to_numpy(float)
        log(f"PSRFC {key}: {len(check)} yük satırı")
        if key in AMODES:
            check["t [mm]"] = t
            L = _loads(check, kind)
            if kind == "web":
                rf = _web_calc(L, t[:, None])[1]
            else:
                rf = _bar_calc(L, t[:, None], check["Width [mm]"].to_numpy(float)[:, None])[1]
            check["_check_rf"] = rf[:, 0]
        else:
            mode = MODES[key]
            _set_thk(mode, check, t, round_up=True)
            actual = _cur_thk(mode, check).to_numpy(float)
            if not np.all(np.isclose(actual, t)):
                raise ValueError(f"{key}: ortak kalınlıkta uyumsuz stack.")
            with factories[key]() as toolbox:
                result = run_frame(mode, check, toolbox, None, log)
            check["_check_rf"] = result["RF_sz"].to_numpy(float)
        for pid, g in check.groupby("Property ID", sort=False):
            rf, sub = governing_result(g, "_check_rf")
            if pd.isna(rf):
                missing[pid].append(key)
            checked.append({"Property ID": pid, "RF": rf, "Loadcase": sub, "Thickness": thickness[pid]})
        final = summary_update(final, kind, key, pd.DataFrame(checked))
    for pid, bad in missing.items():
        if pid not in set(final["Property ID"]):
            row = dict(new_row(summary_cols(kind)), **{"Property ID": pid, "Thickness [mm]": thickness.get(pid, np.nan)})
            final = coerce_table(pd.concat([final, pd.DataFrame([row])], ignore_index=True), summary_cols(kind))
        idx = final.index[final["Property ID"] == pid][0]
        rf = final.at[idx, "Critical RF"]
        if bad:
            status[pid] = "Eksik/hatalı RF: " + ", ".join(sorted(set(bad)))
            final.loc[idx, ["Critical RF", "Critical Failure Mode", "Critical Loadcase"]] = [np.nan, "", ""]
        elif thickness.get(pid, np.inf) > params["t1"] + 1e-8:
            status[pid] = "Nihai kalınlık sizing aralığı dışında"
        else:
            status[pid] = sizing_status(rf, params)
    final["PSRFC Durum"] = final["Property ID"].map(status)
    return final


def detailed_sizing(kind, tables, expected, params, dirs, bar, matdb, factories, log=print):
    """Size each enabled failure mode and check all modes on the largest required thickness."""
    proposal = empty_table(summary_cols(kind))
    frames, sizes, warnings = {}, {}, []
    for key, table in tables.items():
        if not expected[key]:
            continue
        log(f"Detailed sizing: {key}")
        if key in AMODES:
            frame, warns = analytic_data(key, dirs, table, matdb, log)
        else:
            frame, warns = build_frame(MODES[key], table, bar, dirs, False, log, matdb=matdb)
        warnings.extend(warns)
        if frame is None or frame.empty:
            continue
        frames[key] = frame
        if key in AMODES:
            sizes[key] = analytic_size(key, frame, params, log)
        else:
            with factories[key]() as toolbox:
                sizes[key] = size_toolbox_frame(MODES[key], frame, toolbox, params, log=log)
        if not sizes[key].empty:
            proposal = summary_update(proposal, kind, key, sizing_per(sizes[key]))
    final = psrfc(kind, proposal, frames, expected, params, factories, log)
    # An unavailable sizing result must not be reported as an optimized design.
    for key, pids in expected.items():
        valid = set(sizes[key].loc[sizes[key]["t yeni [mm]"].notna(), "Property ID"]) if key in sizes else set()
        for pid in pids - valid:
            mask = final["Property ID"] == pid
            final.loc[mask, "PSRFC Durum"] = "Sizing sonucu eksik: " + key
            final.loc[mask, ["Critical RF", "Critical Failure Mode", "Critical Loadcase"]] = [np.nan, "", ""]
    return proposal, final, sizes, warnings


# ==============================================================================
# 5) DEMO VERİSİ (ALL + AVG As-Is + AVG Idealized)
# ==============================================================================
def make_fe(d):
    rng = np.random.default_rng(1)
    rows = [(sc, el, pid, float(rng.normal(-3000, 1500))) for pid in (1001, 1002, 1003, 1004)
            for el in range(pid * 10, pid * 10 + 5) for sc in range(1, 5)]
    bar_all = pd.DataFrame(rows, columns=["Subcase_ID", "Element_ID", "Property_ID", "AF"])
    p1 = os.path.join(d, "bar_all.csv")
    bar_all.to_csv(p1, index=False)

    avg = bar_all.groupby(["Property_ID", "Subcase_ID"], as_index=False)["AF"].mean().rename(columns={"AF": "Axial Force"})
    n = len(avg)
    avg["Temperature (C)"] = rng.choice([23.0, 70.0], n)
    for c, s in (("Bending Moment A1", 4000), ("Bending Moment A2", 800), ("Bending Moment B1", 4000),
                 ("Bending Moment B2", 800), ("Shear Force 1", 500), ("Shear Force 2", 300), ("Torque", 2000)):
        avg[c] = rng.normal(0, s, n)
    avg["Average Von Mises"] = rng.uniform(40, 90, n)
    avg["N-Sigma Von Mises"] = avg["Average Von Mises"] * rng.uniform(1.1, 1.4, n)
    p2 = os.path.join(d, "bar_avg.csv")
    avg.to_csv(p2, index=False)

    m = [(pid, sc) for pid in (3001, 3002) for sc in range(1, 7)]
    sa = pd.DataFrame(m, columns=["Property_ID", "Subcase_ID"])
    for c, mu, s in (("NX Average", -120, 60), ("NY Average", -60, 40), ("NXY Average", 0, 50),
                     ("MX Average", 0, 20), ("MY Average", 0, 20), ("MXY Average", 0, 20)):
        sa[c] = rng.normal(mu, s, len(sa))
    for z in (1, 2):
        sa[f"Average Von Mises Z{z}"] = rng.uniform(30, 80, len(sa))
        sa[f"N-Sigma Von Mises Z{z}"] = sa[f"Average Von Mises Z{z}"] * rng.uniform(1.1, 1.4, len(sa))
    sa["Temperature (C)"] = rng.choice([23.0, 70.0], len(sa))
    sa["Panel Length X"], sa["Panel Length Y"] = 400.0, 250.0
    sa["Long Edge St. Thickness"], sa["Long Edge St. Width"] = 2.0, 35.0
    sa["Short Edge St. Thickness"], sa["Short Edge St. Width"] = 1.6, 28.0
    p4 = os.path.join(d, "shell_avg.csv")
    sa.to_csv(p4, index=False)

    sh_rows = []
    for pid in (3001, 3002):
        for el in range(pid * 10, pid * 10 + 4):
            for sc in range(1, 7):
                sh_rows.append((
                    sc, el, pid,
                    float(rng.normal(-120, 60)), float(rng.normal(-60, 40)), float(rng.normal(0, 50)),
                    float(rng.normal(0, 20)), float(rng.normal(0, 20)), float(rng.normal(0, 20)),
                    float(rng.choice([23.0, 70.0])),
                ))
    sh = pd.DataFrame(
        sh_rows,
        columns=["Subcase_ID", "Element_ID", "Property_ID", "MX", "MY", "MXY", "BMX", "BMY", "BMXY", "Temperature (C)"],
    )
    p3 = os.path.join(d, "shell_all.csv")
    sh.to_csv(p3, index=False)

    return dict(
        load_format="csv",
        all_load=f"{p1},{p3}",
        avg_asis_load=p4,
        avg_ideal_load=f"{p2},{p4}",
    )


def demo_bar():
    return pd.DataFrame({"Property ID": [1001, 1002, 1003], "Material": [MAT_2050] * 3,
                         "Width [mm]": [40.0, 50.0, 60.0], "t [mm]": [2.0, 3.0, 4.0],
                         "Bar profile": ["Single sided", "Double sided", "Single sided"]})


# ==============================================================================
# 6) ARAYÜZ
# ==============================================================================
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QAction, QBrush, QColor, QKeySequence, QFont
from PySide6.QtWidgets import (QApplication, QCheckBox, QComboBox, QDoubleSpinBox, QFileDialog,
                               QFormLayout, QGridLayout, QGroupBox, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
                               QPushButton, QSplitter, QStyledItemDelegate, QTableView, QTableWidget,
                               QTabWidget, QVBoxLayout, QWidget)


GREY, RED = QBrush(QColor("#eeeeee")), QBrush(QColor("#ffd6d6"))


class DFModel(QAbstractTableModel):
    changed = Signal()

    def __init__(self, df, cols, editable=True, labels=None):
        super().__init__()
        self.df, self.cols, self.editable = df, {c.name: c for c in cols}, editable
        self.labels = labels or {}

    def rowCount(self, parent=QModelIndex()):
        return len(self.df)

    def columnCount(self, parent=QModelIndex()):
        return self.df.shape[1]

    def _name(self, i):
        return self.df.columns[i]

    def data(self, idx, role=Qt.DisplayRole):
        if not idx.isValid():
            return None
        name, v = self._name(idx.column()), self.df.iat[idx.row(), idx.column()]
        c = self.cols.get(name)
        if role in (Qt.DisplayRole, Qt.EditRole):
            if v is None or v is pd.NA or (isinstance(v, float) and np.isnan(v)):
                return ""
            if isinstance(v, (float, np.floating)):
                return f"{v:.4g}" if role == Qt.DisplayRole else repr(float(v))
            return str(v)
        if role == Qt.BackgroundRole and c is not None:
            if c.kind == "calc":
                return GREY
            if c.required and (pd.isna(v) or str(v).strip() == ""):
                return RED
        if role == Qt.ToolTipRole and c is not None and c.tip:
            return c.tip
        return None

    def flags(self, idx):
        if not idx.isValid():
            return Qt.NoItemFlags
        f = Qt.ItemIsEnabled | Qt.ItemIsSelectable
        c = self.cols.get(self._name(idx.column()))
        if self.editable and c is not None and c.kind != "calc":
            f |= Qt.ItemIsEditable
        return f

    def headerData(self, sec, orient, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            if orient != Qt.Horizontal:
                return str(sec + 1)
            name = self.df.columns[sec]
            c = self.cols.get(name)
            return str(c.label if (c is not None and c.label) else self.labels.get(name, name))
        return None

    def _parse(self, name, text):
        c = self.cols.get(name)
        text = str(text).strip()
        if c is None or c.dtype == "str":
            return text
        if text == "":
            return pd.NA if c.dtype == "int" else np.nan
        try:
            x = float(text.replace(",", "."))
        except ValueError:
            return None
        if not np.isfinite(x):
            return None
        if c.dtype == "int":
            if not x.is_integer() or not -(2**63) <= x < 2**63:
                return None
            return int(x)
        return x

    def setData(self, idx, value, role=Qt.EditRole):
        if role != Qt.EditRole or not idx.isValid() or not (self.flags(idx) & Qt.ItemIsEditable):
            return False
        name = self._name(idx.column())
        val = self._parse(name, value)
        if val is None:
            return False
        self.df.iat[idx.row(), idx.column()] = val
        self.dataChanged.emit(idx, idx)
        self.changed.emit()
        return True

    def replace(self, df):
        self.beginResetModel()
        self.df = df
        self.endResetModel()
        self.changed.emit()

    def add_row(self, row: dict):
        self.beginResetModel()
        self.df = coerce_table(pd.concat([self.df, pd.DataFrame([row])], ignore_index=True), list(self.cols.values()))
        self.endResetModel()
        self.changed.emit()

    def remove_rows(self, rows):
        self.beginResetModel()
        self.df = self.df.drop(index=list(rows)).reset_index(drop=True)
        self.endResetModel()
        self.changed.emit()

    def assign(self, rows, name, text):
        j = list(self.df.columns).index(name)
        val = self._parse(name, text)
        if val is None:
            raise ValueError(f"'{text}' sayısal değil")
        editable_rows = [r for r in rows if self.flags(self.index(r, j)) & Qt.ItemIsEditable]
        if not editable_rows:
            raise ValueError("Seçilen hücreler düzenlenebilir değil.")
        self.blockSignals(True)
        try:
            for r in editable_rows:
                self.setData(self.index(r, j), text)
        finally:
            self.blockSignals(False)
        self.dataChanged.emit(self.index(min(editable_rows), 0), self.index(max(editable_rows), self.columnCount()-1))
        self.changed.emit()


class WebInputModel(DFModel):
    """Kompozit malzemede t [mm] pasif ve ply1..ply4 aktif; metalde t [mm] aktif ve ply1..ply4 pasif."""

    def setData(self, idx, value, role=Qt.EditRole):
        if role != Qt.EditRole or not idx.isValid():
            return False
        name = self._name(idx.column())
        old_material = self.df.at[idx.row(), "Material"]
        if name in ("ply1", "ply2", "ply3", "ply4"):
            parsed = self._parse(name, value)
            if parsed is None or (pd.notna(parsed) and parsed < 0):
                return False
        ok = super().setData(idx, value, role)
        if not ok:
            return False
        if name == "Material" and old_material != value and is_composite_material(value):
            thickness = self.df.at[idx.row(), "t [mm]"]
            if pd.notna(thickness) and thickness > 0:
                apply_input_thickness(self.df, self.df.index == idx.row(), thickness, "web")
        elif name in ("ply1", "ply2", "ply3", "ply4"):
            pt = _ply_t_mm(self.df.at[idx.row(), "Material"])
            if pt:
                count = pd.to_numeric(self.df.loc[idx.row(), ["ply1", "ply2", "ply3", "ply4"]], errors="coerce").sum()
                self.df.at[idx.row(), "t [mm]"] = round(float(count) * pt, 4)
        self.dataChanged.emit(self.index(idx.row(), 0), self.index(idx.row(), self.columnCount()-1))
        return True

    def flags(self, idx):
        f = super().flags(idx)
        if not idx.isValid() or "Material" not in self.df.columns:
            return f
        col_name = self._name(idx.column())
        mat = self.df.iat[idx.row(), list(self.df.columns).index("Material")]
        comp = is_composite_material(mat)
        if col_name == "t [mm]" and comp:
            return f & ~Qt.ItemIsEditable
        if col_name in ("ply1", "ply2", "ply3", "ply4") and not comp:
            return f & ~Qt.ItemIsEditable
        return f

    def data(self, idx, role=Qt.DisplayRole):
        if idx.isValid() and role == Qt.BackgroundRole and "Material" in self.df.columns:
            col_name = self._name(idx.column())
            mat = self.df.iat[idx.row(), list(self.df.columns).index("Material")]
            comp = is_composite_material(mat)
            if (col_name == "t [mm]" and comp) or (col_name in ("ply1", "ply2", "ply3", "ply4") and not comp):
                return GREY
        return super().data(idx, role)


class ComboDelegate(QStyledItemDelegate):
    def __init__(self, choices, parent=None):
        super().__init__(parent)
        self.choices = list(choices)

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.setEditable(True)
        cb.addItems(self.choices)
        return cb

    def setEditorData(self, editor, index):
        editor.setCurrentText(index.data(Qt.EditRole) or "")

    def setModelData(self, editor, model, index):
        model.setData(index, editor.currentText())


class ExcelTableView(QTableView):
    """Excel benzeri tablo görünümü: tek tık/doğrudan yazma, Ctrl+C/X/V, Ctrl+D (aşağı doldur),
    Ctrl+R (sağa doldur), Enter ile alt satıra geçiş, otomatik boş satır ekleme ve sağ tık menüsü."""

    def __init__(self, cols, allow_add_rows=True, spreadsheet_mode=False, parent=None):
        super().__init__(parent)
        self._cols = cols
        self._allow_add_rows = allow_add_rows
        self._spreadsheet_mode = spreadsheet_mode
        if spreadsheet_mode:
            self.setEditTriggers(
                QTableView.DoubleClicked
                | QTableView.EditKeyPressed
                | QTableView.AnyKeyPressed
                | QTableView.SelectedClicked
            )
            self.setShowGrid(True)
            self.setStyleSheet(
                "QTableView { gridline-color: #c8d0d8; selection-background-color: #cce4ff; selection-color: #000000; }"
                "QHeaderView::section { background-color: #e9eef3; font-weight: bold; padding: 4px; border: 1px solid #c8d0d8; }"
            )
            self.verticalHeader().setDefaultSectionSize(24)
            self.setContextMenuPolicy(Qt.CustomContextMenu)
            self.customContextMenuRequested.connect(self._open_context_menu)

    def _open_context_menu(self, pos):
        from PySide6.QtWidgets import QMenu
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable:
            return
        menu = QMenu(self)
        act_paste = menu.addAction("Yapıştır (Ctrl+V)")
        act_copy = menu.addAction("Kopyala (Ctrl+C)")
        act_cut = menu.addAction("Kes (Ctrl+X)")
        menu.addSeparator()
        act_fill_down = menu.addAction("Aşağı Doldur (Ctrl+D)")
        act_fill_right = menu.addAction("Sağa Doldur (Ctrl+R)")
        menu.addSeparator()
        act_ins_above = menu.addAction("Üste Satır Ekle")
        act_ins_below = menu.addAction("Alta Satır Ekle")
        act_del = menu.addAction("Seçili Satırları Sil")
        act_clear = menu.addAction("Hücre İçeriğini Temizle (Del)")
        chosen = menu.exec(self.viewport().mapToGlobal(pos))
        if chosen == act_paste:
            self.paste_from_clipboard()
        elif chosen == act_copy:
            self.copy_to_clipboard()
        elif chosen == act_cut:
            self.cut_to_clipboard()
        elif chosen == act_fill_down:
            self.fill_down()
        elif chosen == act_fill_right:
            self.fill_right()
        elif chosen == act_ins_above:
            self.insert_row_at(offset=0)
        elif chosen == act_ins_below:
            self.insert_row_at(offset=1)
        elif chosen == act_del:
            rows = selected_rows(self)
            if rows:
                m.remove_rows(rows)
        elif chosen == act_clear:
            self.clear_selected()

    def ensure_trailing_blank_rows(self, min_blank=5):
        if not self._spreadsheet_mode or not self._allow_add_rows:
            return
        m = self.model()
        if not isinstance(m, DFModel) or "Property ID" not in m.df.columns:
            return
        pids = m.df["Property ID"]
        trailing_blanks = 0
        for v in reversed(pids.tolist()):
            if pd.isna(v):
                trailing_blanks += 1
            else:
                break
        if trailing_blanks < min_blank:
            add_n = min_blank - trailing_blanks
            extra_df = pd.DataFrame([new_row(self._cols) for _ in range(add_n)])
            m.beginResetModel()
            m.df = coerce_table(pd.concat([m.df, extra_df], ignore_index=True), self._cols)
            m.endResetModel()

    def insert_row_at(self, offset=0):
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable or not self._allow_add_rows:
            return
        cur = self.currentIndex()
        pos = (cur.row() + offset) if cur.isValid() else m.rowCount()
        pos = max(0, min(pos, m.rowCount()))
        top = m.df.iloc[:pos]
        bot = m.df.iloc[pos:]
        mid = pd.DataFrame([new_row(self._cols)])
        m.beginResetModel()
        m.df = coerce_table(pd.concat([top, mid, bot], ignore_index=True), self._cols)
        m.endResetModel()
        m.changed.emit()

    def keyPressEvent(self, event):
        if event.matches(QKeySequence.Paste):
            self.paste_from_clipboard()
            return
        if event.matches(QKeySequence.Copy):
            self.copy_to_clipboard()
            return
        if event.matches(QKeySequence.Cut):
            self.cut_to_clipboard()
            return
        if (event.modifiers() & Qt.ControlModifier) and event.key() == Qt.Key_D:
            self.fill_down()
            return
        if (event.modifiers() & Qt.ControlModifier) and event.key() == Qt.Key_R:
            self.fill_right()
            return
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace) and self.state() != QTableView.EditingState:
            self.clear_selected()
            return
        if event.key() in (Qt.Key_Return, Qt.Key_Enter) and self.state() != QTableView.EditingState:
            cur = self.currentIndex()
            if cur.isValid():
                nxt = cur.row() + 1
                if nxt >= self.model().rowCount() and self._allow_add_rows:
                    self.ensure_trailing_blank_rows(min_blank=5)
                if nxt < self.model().rowCount():
                    self.setCurrentIndex(self.model().index(nxt, cur.column()))
            return
        super().keyPressEvent(event)

    def copy_to_clipboard(self):
        sel = self.selectionModel().selectedIndexes()
        if not sel:
            return
        rows = sorted({i.row() for i in sel})
        cols = sorted({i.column() for i in sel})
        grid = {(i.row(), i.column()): (i.data(Qt.EditRole) or "") for i in sel}
        lines = ["\t".join(str(grid.get((r, c), "")) for c in cols) for r in rows]
        QApplication.clipboard().setText("\n".join(lines))

    def cut_to_clipboard(self):
        self.copy_to_clipboard()
        self.clear_selected()

    def fill_down(self):
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable:
            return
        sel = self.selectionModel().selectedIndexes()
        if not sel:
            return
        by_col = {}
        for idx in sel:
            by_col.setdefault(idx.column(), []).append(idx.row())
        m.blockSignals(True)
        try:
            for c, rlist in by_col.items():
                rlist = sorted(set(rlist))
                if len(rlist) == 1 and rlist[0] > 0:
                    src_val = m.index(rlist[0] - 1, c).data(Qt.EditRole) or ""
                    dst_rows = rlist
                elif len(rlist) > 1:
                    src_val = m.index(rlist[0], c).data(Qt.EditRole) or ""
                    dst_rows = rlist[1:]
                else:
                    continue
                for r in dst_rows:
                    idx = m.index(r, c)
                    if m.flags(idx) & Qt.ItemIsEditable:
                        m.setData(idx, src_val, Qt.EditRole)
        finally:
            m.blockSignals(False)
        m.layoutChanged.emit()
        m.changed.emit()

    def fill_right(self):
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable:
            return
        sel = self.selectionModel().selectedIndexes()
        if not sel:
            return
        by_row = {}
        for idx in sel:
            by_row.setdefault(idx.row(), []).append(idx.column())
        m.blockSignals(True)
        try:
            for r, clist in by_row.items():
                clist = sorted(set(clist))
                if len(clist) == 1 and clist[0] > 0:
                    src_val = m.index(r, clist[0] - 1).data(Qt.EditRole) or ""
                    dst_cols = clist
                elif len(clist) > 1:
                    src_val = m.index(r, clist[0]).data(Qt.EditRole) or ""
                    dst_cols = clist[1:]
                else:
                    continue
                for c in dst_cols:
                    idx = m.index(r, c)
                    if m.flags(idx) & Qt.ItemIsEditable:
                        m.setData(idx, src_val, Qt.EditRole)
        finally:
            m.blockSignals(False)
        m.layoutChanged.emit()
        m.changed.emit()

    def clear_selected(self):
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable:
            return
        m.blockSignals(True)
        try:
            for idx in self.selectionModel().selectedIndexes():
                if m.flags(idx) & Qt.ItemIsEditable:
                    m.setData(idx, "", Qt.EditRole)
        finally:
            m.blockSignals(False)
        m.layoutChanged.emit()
        m.changed.emit()

    def paste_from_clipboard(self):
        m = self.model()
        if not isinstance(m, DFModel) or not m.editable:
            return
        text = QApplication.clipboard().text()
        if not text:
            return
        raw_lines = [ln for ln in text.splitlines() if ln != ""]
        if not raw_lines:
            return
        parsed_rows = [line.split("\t") for line in raw_lines]

        # Eğer ilk satır kolon başlıklarını içeriyorsa otomatik tespit edip eşleştir
        col_names_norm = {c.name.strip().lower(): j for j, c in enumerate(self._cols)}
        col_labels_norm = {(c.label or c.name).strip().lower(): j for j, c in enumerate(self._cols)}
        first_row_norm = [cell.strip().lower() for cell in parsed_rows[0]]
        header_matches = [col_names_norm.get(h, col_labels_norm.get(h)) for h in first_row_norm]
        has_header = sum(x is not None for x in header_matches) >= 2

        sel = self.selectionModel().selectedIndexes()
        cur = self.currentIndex()
        if has_header:
            parsed_rows = parsed_rows[1:]
            start_row = min((i.row() for i in sel), default=(cur.row() if cur.isValid() else 0))
            col_map = header_matches
        else:
            start_row = min((i.row() for i in sel), default=(cur.row() if cur.isValid() else 0))
            start_col = min((i.column() for i in sel), default=(cur.column() if cur.isValid() else 0))
            col_map = [start_col + k for k in range(max(len(r) for r in parsed_rows))]

        if not parsed_rows:
            return

        need_rows = start_row + len(parsed_rows) + (5 if self._spreadsheet_mode else 0)
        if need_rows > m.rowCount():
            if not self._allow_add_rows:
                parsed_rows = parsed_rows[:max(0, m.rowCount() - start_row)]
            else:
                extra = need_rows - m.rowCount()
                new_df = pd.DataFrame([new_row(self._cols) for _ in range(extra)])
                m.beginResetModel()
                m.df = coerce_table(pd.concat([m.df, new_df], ignore_index=True), self._cols)
                m.endResetModel()

        m.blockSignals(True)
        try:
            for r_off, cells in enumerate(parsed_rows):
                r = start_row + r_off
                for c_off, val in enumerate(cells):
                    if c_off >= len(col_map) or col_map[c_off] is None:
                        continue
                    c = col_map[c_off]
                    if 0 <= c < m.columnCount():
                        idx = m.index(r, c)
                        if m.flags(idx) & Qt.ItemIsEditable:
                            m.setData(idx, val, Qt.EditRole)
        finally:
            m.blockSignals(False)
        m.layoutChanged.emit()
        m.changed.emit()


def make_view(model, cols, materials=None, allow_add_rows=True, spreadsheet_mode=False):
    v = ExcelTableView(cols, allow_add_rows=allow_add_rows, spreadsheet_mode=spreadsheet_mode)
    v.setModel(model)
    v.setAlternatingRowColors(True)
    v.setSelectionBehavior(QTableView.SelectItems)
    v.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
    v.horizontalHeader().setDefaultSectionSize(110)
    for j, c in enumerate(cols):
        if c.kind != "calc" and c.choices:
            ch = list(materials) if (materials and "Material" in c.name) else list(c.choices)
            v.setItemDelegateForColumn(j, ComboDelegate(ch, v))
    return v


def selected_rows(view):
    rows = {i.row() for i in view.selectionModel().selectedIndexes()}
    return sorted(rows)


class InputSizingBox(QGroupBox):
    """Web Input ve Bar Input sekmelerinde yer alan boyutlandırma aralığı ve RF hedef/aralık paneli."""
    changed = Signal()

    def __init__(self, kind: str, parent=None):
        super().__init__(parent)
        self.kind = kind
        d = SIZING_DEFAULTS[kind]
        self.setTitle(
            ("Bar" if kind == "bar" else "Web")
            + " Boyutlandırma Aralığı ve RF Hedef / Aralığı"
        )
        g = QGridLayout(self)

        self.t0 = _spin(d["t0"], 3, 0.05)
        self.t1 = _spin(d["t1"], 3, 0.1)
        self.dt = _spin(d["dt"], 4, 0.01)
        for j, w in enumerate((self.t0, self.t1, self.dt), start=1):
            w.valueChanged.connect(lambda *_: self.changed.emit())

        # Layout row 0: t0, t1, dt across cols 1..3; row 1: optional Width w for bar
        g.addWidget(QLabel("Başlangıç [mm]"), 0, 1)
        g.addWidget(QLabel("Bitiş [mm]"), 0, 2)
        g.addWidget(QLabel("Adım [mm]"), 0, 3)
        g.addWidget(self.t0, 1, 1)
        g.addWidget(self.t1, 1, 2)
        g.addWidget(self.dt, 1, 3)
        g.addWidget(QLabel("t [mm] Aralığı"), 1, 0)

        self.size_w = QCheckBox("Genişlik w [mm] taranır")
        self.w0 = _spin(d["w0"], 3, 1.0)
        self.w1 = _spin(d["w1"], 3, 1.0)
        self.dw = _spin(d["dw"], 3, 0.5)
        if kind == "bar":
            self.size_w.setChecked(bool(d["size_w"]))
            self.size_w.toggled.connect(lambda *_: self.changed.emit())
            self.size_w.toggled.connect(lambda enabled: [w.setEnabled(enabled) for w in (self.w0, self.w1, self.dw)])
            g.addWidget(self.size_w, 2, 0)
            for j, w in enumerate((self.w0, self.w1, self.dw), start=1):
                w.valueChanged.connect(lambda *_: self.changed.emit())
                w.setEnabled(self.size_w.isChecked())
                g.addWidget(w, 2, j)

        rf_row = 3 if kind == "bar" else 2
        g.addWidget(QLabel("RF Aralığı [Min, Max]"), rf_row, 0)
        self.rf_min = _spin(d["rf_min"], 3, 0.05)
        self.rf_max = _spin(d["rf_max"], 3, 0.05)
        self.rf_min.setToolTip("RF alt sınırı (ör. 1.00)")
        self.rf_max.setToolTip("RF üst sınırı (ör. 1.25; 0 ise üst sınır uygulanmaz)")
        self.rf_min.valueChanged.connect(self._on_rf_min_changed)
        self.rf_max.valueChanged.connect(lambda *_: self.changed.emit())
        g.addWidget(self.rf_min, rf_row, 1)
        g.addWidget(self.rf_max, rf_row, 2)

        g.addWidget(QLabel("Seçim Kuralı"), rf_row, 3)
        self.rule = QComboBox()
        for k, text in SIZING_RULES:
            self.rule.addItem(text, k)
        self.rule.currentIndexChanged.connect(lambda *_: self.changed.emit())
        g.addWidget(self.rule, rf_row, 4, 1, 2)

    def _on_rf_min_changed(self, val):
        if self.rf_max.value() > 0 and self.rf_max.value() < val:
            self.rf_max.setValue(val)
        self.changed.emit()

    def get_params(self) -> dict:
        rmin = float(self.rf_min.value())
        rmax = float(self.rf_max.value())
        return dict(
            t0=float(self.t0.value()),
            t1=float(self.t1.value()),
            dt=float(self.dt.value()),
            size_w=bool(self.size_w.isChecked()) if self.kind == "bar" else False,
            w0=float(self.w0.value()),
            w1=float(self.w1.value()),
            dw=float(self.dw.value()),
            target=rmin,
            rf_min=rmin,
            rf_max=rmax,
            rule=self.rule.currentData(),
        )

    def set_params(self, p: dict):
        if not p:
            return
        for k, w in (
            ("t0", self.t0), ("t1", self.t1), ("dt", self.dt),
            ("w0", self.w0), ("w1", self.w1), ("dw", self.dw),
            ("rf_min", self.rf_min), ("rf_max", self.rf_max),
        ):
            if k in p and p[k] is not None:
                w.setValue(float(p[k]))
        if "rf_min" not in p and "target" in p and p["target"] is not None:
            self.rf_min.setValue(float(p["target"]))
        if self.kind == "bar" and "size_w" in p:
            self.size_w.setChecked(bool(p["size_w"]))
        if "rule" in p:
            idx = self.rule.findData(p["rule"])
            if idx >= 0:
                self.rule.setCurrentIndex(idx)




class TableTab(QWidget):
    def __init__(self, cols, win, title="", derived=False, prop_kind=None, model=None):
        super().__init__()
        self.cols, self.win, self.prop_kind = cols, win, prop_kind
        is_sheet = prop_kind in ("web", "bar")
        init_rows = 25 if is_sheet else 0
        self.model = model if model is not None else DFModel(empty_table(cols, initial_rows=init_rows), cols, editable=not derived)
        self.view = make_view(self.model, cols, win.materials, allow_add_rows=not derived, spreadsheet_mode=is_sheet)
        if is_sheet:
            self.model.changed.connect(lambda: self.view.ensure_trailing_blank_rows(5))
        self.lay = QVBoxLayout(self)

        bar1 = QHBoxLayout()
        for text, fn in (("Satır ekle", self.on_add), ("Satır sil", self.on_delete)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            bar1.addWidget(b)
            b.setVisible(not derived)
        if not derived:
            b_paste = QPushButton("Yapıştır (Ctrl+V)")
            b_paste.setToolTip("Excel'de seçip kopyaladığınız hücreleri/satırları seçili hücreden itibaren yapıştırır (başlık satırı varsa otomatik tanır).")
            b_paste.clicked.connect(self.view.paste_from_clipboard)
            bar1.addWidget(b_paste)
            b_copy = QPushButton("Kopyala (Ctrl+C)")
            b_copy.clicked.connect(self.view.copy_to_clipboard)
            bar1.addWidget(b_copy)
            if prop_kind in ("web", "bar"):
                b_fd = QPushButton("Aşağı Doldur (Ctrl+D)")
                b_fd.clicked.connect(self.view.fill_down)
                bar1.addWidget(b_fd)
                b_fr = QPushButton("Sağa Doldur (Ctrl+R)")
                b_fr.clicked.connect(self.view.fill_right)
                bar1.addWidget(b_fr)
        if prop_kind in ("bar", "web"):
            b_h5 = QPushButton("H5'ten Çek")
            b_h5.setToolTip(
                "Dir sekmesindeki H5 dosyasından (veya seçeceğiniz H5'ten) Property ID'leri"
                + (" ile Panel Length X/Y ve Radius of Curvature X/Y değerlerini otomatik çeker."
                   if prop_kind == "web" else " otomatik çeker.")
            )
            b_h5.clicked.connect(self.on_import_h5)
            bar1.addWidget(b_h5)
            b_imp = QPushButton("Excel / CSV yükle")
            b_imp.clicked.connect(self.on_import_file)
            bar1.addWidget(b_imp)
        self.extra_bar = bar1
        bar1.addStretch()
        self.lay.addLayout(bar1)

        bar2 = QHBoxLayout()
        bar2.addWidget(QLabel("Ata:"))
        self.cb_col = QComboBox()
        for c in cols:
            if c.kind not in ("calc", "id"):
                self.cb_col.addItem(c.label or c.name, c.name)
        self.cb_col.currentIndexChanged.connect(lambda _: self._col_changed(self.cb_col.currentData()))
        self.cb_val = QComboBox()
        self.cb_val.setEditable(True)
        self.cb_val.setMinimumWidth(220)
        b1 = QPushButton("Seçilene ata")
        b1.clicked.connect(lambda: self.on_assign(False))
        b2 = QPushButton("Tümüne ata")
        b2.clicked.connect(lambda: self.on_assign(True))
        for w in (self.cb_col, self.cb_val, b1, b2):
            bar2.addWidget(w)
        bar2.addStretch()
        if derived:
            for w in (self.cb_col, self.cb_val, b1, b2):
                w.setEnabled(False)
            for i in range(bar2.count()):
                w = bar2.itemAt(i).widget()
                if w:
                    w.hide()
        self.lay.addLayout(bar2)
        self._col_changed(self.cb_col.currentData())
        self.lay.addWidget(self.view, 1)
        self.sizing_box = None
        if prop_kind in ("bar", "web"):
            self.sizing_box = InputSizingBox(prop_kind, self)
            self.lay.addWidget(self.sizing_box)

    def _col_changed(self, name):
        self.cb_val.clear()
        if not name:
            return
        c = next(c for c in self.cols if c.name == name)
        ch = self.win.materials if "Material" in c.name else list(c.choices)
        self.cb_val.addItems(ch)
        self.cb_val.setCurrentText("" if c.default in (None, "") else str(c.default))

    def refresh_choices(self):
        for j, c in enumerate(self.cols):
            if c.kind != "calc" and (c.choices or "Material" in c.name):
                ch = list(self.win.materials) if "Material" in c.name else list(c.choices)
                self.view.setItemDelegateForColumn(j, ComboDelegate(ch, self.view))
        k = 0
        for c in self.cols:
            if c.kind not in ("calc", "id"):
                self.cb_col.setItemText(k, c.label or c.name)
                k += 1
        self.model.headerDataChanged.emit(Qt.Horizontal, 0, max(self.model.columnCount() - 1, 0))
        self._col_changed(self.cb_col.currentData())

    def on_import_h5(self):
        dirs = self.win.dir_tab.get()
        cands = []
        if dirs.get("load_format") == "h5":
            keys = ("avg_ideal_load", "avg_asis_load", "all_load") if self.prop_kind == "web" else ("all_load", "avg_ideal_load", "avg_asis_load")
            for k in keys:
                v = dirs.get(k, "").strip()
                if v and v not in cands:
                    cands.append(v)
        if cands:
            path_str = cands[0]
        else:
            ps, _ = QFileDialog.getOpenFileNames(
                self, f"{self.prop_kind.upper()} için H5 Dosyası Seç", "", "H5 (*.h5 *.hdf5);;Tüm Dosyalar (*)"
            )
            if not ps:
                return
            path_str = ",".join(ps)
        try:
            h5_df = read_properties_from_h5(path_str, self.prop_kind)
            merged = merge_h5_properties(self.get_df(), h5_df, self.prop_kind)
            self.set_df(merged)
            self.win.do_sync()
            self.win.log(f"{self.prop_kind.upper()} Input H5'ten çekildi ({len(h5_df)} property): {path_str}")
        except Exception as e:
            QMessageBox.warning(self, "H5 Okuma Hatası", str(e))

    def on_import_file(self):
        p, _ = QFileDialog.getOpenFileName(
            self, f"{self.prop_kind.upper()} Property Yükle", "",
            "Excel ve CSV (*.xlsx *.xlsm *.xls *.csv);;CSV (*.csv);;Excel (*.xlsx *.xlsm)"
        )
        if not p:
            return
        try:
            df = load_property_table(p, self.prop_kind)
            self.set_df(df)
            self.win.do_sync()
            self.win.log(f"{self.prop_kind.upper()} Input yüklendi ({len(df)} satır): {p}")
        except Exception as e:
            QMessageBox.warning(self, "Dosya Yükleme", str(e))

    def on_add(self):
        self.model.add_row(new_row(self.cols))

    def on_delete(self):
        rows = selected_rows(self.view)
        if rows:
            self.model.remove_rows(rows)

    def on_assign(self, everything):
        rows = list(range(len(self.model.df))) if everything else selected_rows(self.view)
        if not rows:
            self.win.log("Atama için satır seçilmedi.")
            return
        try:
            self.model.assign(rows, self.cb_col.currentData(), self.cb_val.currentText())
            self.win.log(f"'{self.cb_col.currentText()}' = '{self.cb_val.currentText()}' -> {len(rows)} satır")
        except ValueError as e:
            QMessageBox.warning(self, "Atama", str(e))

    def get_df(self):
        return self.model.df

    def set_df(self, df):
        coerced = coerce_table(df, self.cols)
        if self.prop_kind == "web":
            coerced = apply_web_material_ply_rules(coerced)
        self.model.replace(coerced)
        if self.prop_kind in ("web", "bar"):
            self.view.ensure_trailing_blank_rows(5)
        self.view.resizeColumnsToContents()


class Worker(QThread):
    progress = Signal(int, int)
    msg = Signal(str)
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn(self.progress.emit, self.msg.emit))
        except Exception:
            self.failed.emit(traceback.format_exc())


def _spin(v, dec=3, step=0.05, mx=100000.0):
    s = QDoubleSpinBox()
    s.setDecimals(dec)
    s.setRange(0, mx)
    s.setSingleStep(step)
    s.setValue(v)
    return s


class ModeTab(TableTab):
    def __init__(self, mode, win):
        super().__init__(mode.cols, win)
        self.mode = mode
        self.snap = {}
        self.results = self.summary = self.sizing = pd.DataFrame()
        self.sizing_stamp = None
        b = QPushButton("Input'tan yenile (seçili / tümü)")
        b.setToolTip("Web/Bar Input'tan gelen değerleri (malzeme, kalınlık->ply, komşu bar ölçüleri) zorla yeniden yazar.")
        b.clicked.connect(self.on_fill_bar)
        self.extra_bar.insertWidget(2, b)

        run = QHBoxLayout()
        b_sel = QPushButton("Hesapla (seçili)")
        b_sel.clicked.connect(lambda: self.on_run(False))
        b_all = QPushButton("Hesapla (tümü)")
        b_all.clicked.connect(lambda: self.on_run(True))
        b_csv = QPushButton("Sonuçları CSV'ye aktar")
        b_csv.clicked.connect(self.on_export)
        self.chk_sel = QCheckBox("Sonuçta sadece seçili property")
        self.chk_sel.toggled.connect(self.show_results)
        self.pb = QProgressBar()
        self.pb.setMaximumWidth(200)
        for w in (b_sel, b_all, b_csv, self.chk_sel, self.pb):
            run.addWidget(w)
        run.addStretch()
        self.lay.addLayout(run)

        if mode.thk_kind:
            self._build_sizing_box()

        self.sub = QTabWidget()
        self.res_model = DFModel(pd.DataFrame(), [], editable=False)
        self.res_view = QTableView()
        self.res_view.setModel(self.res_model)
        self.res_view.setAlternatingRowColors(True)
        self.sub.addTab(self.res_view, "Hesap sonuçları (toolbox çıktıları)")
        if mode.thk_kind:
            self.size_model = DFModel(pd.DataFrame(), [], editable=False)
            self.size_view = QTableView()
            self.size_view.setModel(self.size_model)
            self.size_view.setAlternatingRowColors(True)
            self.sub.addTab(self.size_view, "Boyutlandırma sonucu")
        self.lay.addWidget(self.sub, 1)
        self.view.selectionModel().selectionChanged.connect(lambda *_: self.chk_sel.isChecked() and self.show_results())

    def _build_sizing_box(self):
        m, d = self.mode, SIZING_TB_DEFAULTS
        if m.thk_kind == "crpl":
            title = "Boyutlandırma: t1 [mm] taranır"
        elif m.thk_kind == "strcon":
            title = "Boyutlandırma: kalınlık t [mm] taranır (Sx, Sy, Sxy otomatik güncellenir)"
        elif m.key in ("IrB1D", "IrB2D"):
            title = "Boyutlandırma: metalik n1 = 10·t; kompozit malzeme ply kalınlığı"
        else:
            title = ("Boyutlandırma: toplam kalınlık t taranır; malzeme ply kalınlığına çevrilir "
                     "ve 4 gruba bölünür (30 -> 8/8/7/7)")
        grp = QGroupBox(title)
        g = QGridLayout(grp)
        for j, h in enumerate(("Başlangıç [mm]", "Bitiş [mm]", "Adım [mm]", "Hedef RF", "Final boyut seçimi")):
            g.addWidget(QLabel(h), 0, j)
        self.s_t0, self.s_t1, self.s_dt = _spin(d["t0"]), _spin(d["t1"]), _spin(d["dt"], 3, 0.1)
        self.s_target = _spin(d["target"])
        self.s_rule = QComboBox()
        for k, text in SIZING_RULES:
            self.s_rule.addItem(text, k)
        for j, w in enumerate((self.s_t0, self.s_t1, self.s_dt, self.s_target, self.s_rule)):
            g.addWidget(w, 1, j)
        row = QHBoxLayout()
        for text, fn in (("Boyutlandır (seçili)", lambda: self.on_size(False)),
                         ("Boyutlandır (tümü)", lambda: self.on_size(True)),
                         ("Yeni değerleri tabloya uygula", self.on_apply_size)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch()
        for w in (self.s_t0, self.s_t1, self.s_dt, self.s_target, self.s_rule):
            w.hide()
        for j in range(5):
            item = g.itemAtPosition(0, j)
            if item and item.widget():
                item.widget().hide()
        settings_button = QPushButton("Sizing ayarlarını aç")
        settings_button.clicked.connect(lambda: self.win.tabs.setCurrentWidget(
            self.win.bar_tab if self.mode.fill_src == "bar" else self.win.web_tab))
        row.insertWidget(0, settings_button)
        g.addLayout(row, 2, 0, 1, 5)
        self.lay.addWidget(grp)

    def get_params(self):
        return dict(t0=self.s_t0.value(), t1=self.s_t1.value(), dt=self.s_dt.value(),
                    target=self.s_target.value(), rule=self.s_rule.currentData())

    def set_params(self, p):
        if not self.mode.thk_kind:
            return
        for k, w in (("t0", self.s_t0), ("t1", self.s_t1), ("dt", self.s_dt), ("target", self.s_target)):
            if k in p:
                w.setValue(float(p[k]))
        i = self.s_rule.findData(p.get("rule"))
        if i >= 0:
            self.s_rule.setCurrentIndex(i)

    def _rows_df(self, everything):
        rows = selected_rows(self.view) if not everything else []
        selected_ids = set(self.model.df.iloc[rows]["Property ID"].dropna()) if rows else set()
        self.win.do_sync()
        df = self.model.df
        if not everything:
            if not rows:
                self.win.log("Satır seçilmedi.")
                return None
            df = df[df["Property ID"].isin(selected_ids)]
        return df.copy()

    def on_size(self, everything):
        df = self._rows_df(everything)
        if df is not None:
            p = self.get_params()
            inp_box = self.win.bar_tab.sizing_box if self.mode.fill_src == "bar" else self.win.web_tab.sizing_box
            if inp_box is not None:
                ip = inp_box.get_params()
                p.update({
                    "t0": ip["t0"], "t1": ip["t1"], "dt": ip["dt"],
                    "target": ip["rf_min"], "rf_min": ip["rf_min"], "rf_max": ip["rf_max"],
                    "rule": ip["rule"],
                })
            self.win.start_size(self, df, p)

    def set_sizing(self, sizing):
        self.sizing = sizing
        self.size_model.replace(sizing)
        self.size_view.resizeColumnsToContents()
        self.sub.setCurrentWidget(self.size_view)

    def on_apply_size(self):
        if self.win._busy() or self.sizing_stamp is None or self.sizing_stamp != self.win.sizing_stamp(self.mode.key):
            self.win.log("Güncel bağımsız sizing sonucu gerekli. Ortak sizing için Summary'den PSRFC geçenleri uygulayın.")
            return
        if self.sizing.empty:
            self.win.log("Önce 'Boyutlandır'.")
            return
        rows = sorted({i.row() for i in self.size_view.selectionModel().selectedIndexes()})
        s = self.sizing.iloc[rows] if rows else self.sizing
        s = s[s["t yeni [mm]"].notna() & (s["t yeni [mm]"] > 0) & s["RF yeni"].notna() & s["Durum"].astype(str).str.startswith("OK")]
        if s.empty:
            self.win.log("Uygulanabilir sizing sonucu yok.")
            return
        df, n = self.model.df.copy(), 0
        for _, r in s.iterrows():
            if pd.isna(r["t yeni [mm]"]):
                continue
            m = df["Property ID"] == r["Property ID"]
            if self.mode.thk_kind == "crpl":
                df.loc[m, "t1 (mm)"] = r["t yeni [mm]"]
            elif self.mode.thk_kind == "strcon":
                df.loc[m, "t [mm]"] = r["t yeni [mm]"]
            else:
                for c, v in zip(self.mode.ply_cols, map(int, str(r["Ply yeni"]).split("/"))):
                    df.loc[m, c] = v
            n += int(m.sum())
        self.set_df(df)
        self.win.log(f"{n} satır tabloya uygulandı ({'seçili' if rows else 'tümü'}).")
        self.win.push_summary(self.mode.key, pd.DataFrame({
            "Property ID": s["Property ID"].to_numpy(), "RF": s["RF yeni"].to_numpy(),
            "Loadcase": s["Kritik Subcase"].to_numpy(), "Thickness": s["t yeni [mm]"].to_numpy()}), overwrite=True)

    def on_fill_bar(self):
        self.win.sync_one(self, force=True)
        self.win.log(f"{self.mode.title}: Input'tan yenilendi.")

    def on_run(self, everything):
        df = self._rows_df(everything)
        if df is not None:
            self.win.start_run(self, df)

    def set_outputs(self, results, summary):
        self.results, self.summary = results, summary
        df = self.model.df
        for _, s in summary.iterrows():
            m = df["Property ID"] == s["Property ID"]
            df.loc[m, "Min RF"] = s["Min RF"]
            df.loc[m, "Kritik Subcase"] = s["Kritik Subcase"]
            df.loc[m, "Durum"] = s["Durum"]
        self.model.layoutChanged.emit()
        self.show_results()

    def show_results(self, *_):
        r = self.results
        if r.empty:
            self.res_model.replace(pd.DataFrame())
            return
        if self.chk_sel.isChecked():
            rows = selected_rows(self.view)
            pids = set(self.model.df.iloc[rows]["Property ID"].dropna()) if rows else set()
            r = r[r["Property ID"].isin(pids)]
        if self.mode.key == "StrCon":
            want = ["Property ID", "Subcase ID", "Element ID", "Material", "t [mm]",
                    "Hole Geometry", "Dhole", "Length", "Width",
                    "Sx", "Sy", "Sxy", "Peak Stress", "Kt", "Allowable", "RF"]
            cols = [c for c in want if c in r.columns]
        else:
            cols = ["Property ID", "Subcase ID", "Element ID", self.mode.res_load_col or self.mode.load_col] + self.mode.out_names
            cols = [c for c in dict.fromkeys(cols) if c in r.columns]
        self.res_model.labels = self.mode.out_labels
        self.res_model.replace(r[cols].reset_index(drop=True))
        self.res_view.resizeColumnsToContents()

    def on_export(self):
        if self.results.empty:
            self.win.log("Önce hesapla.")
            return
        p, _ = QFileDialog.getSaveFileName(self, "CSV kaydet", f"{self.mode.key}_results.csv", "CSV (*.csv)")
        if p:
            self.results.drop(columns=["RF_num", "RF_sz"], errors="ignore").to_csv(p, index=False, encoding="utf-8")
            self.win.log(f"Kaydedildi: {p}")


class SummaryTab(TableTab):
    def __init__(self, kind, win):
        super().__init__(summary_cols(kind), win, derived=True)
        self.kind = kind
        b_exp = QPushButton("Summary CSV / Excel'e aktar")
        b_exp.clicked.connect(self.on_export_summary)
        self.extra_bar.insertWidget(0, b_exp)

    def update_mode(self, mode_name, per, overwrite=False):
        self.set_df(summary_update(self.get_df(), self.kind, mode_name, per, overwrite))

    def on_export_summary(self):
        df = self.get_df()
        if df.empty:
            self.win.log("Summary tablosu boş.")
            return
        p, _ = QFileDialog.getSaveFileName(
            self, "Summary kaydet", f"{self.kind}_rf_summary.xlsx",
            "Excel (*.xlsx);;CSV (*.csv)"
        )
        if not p:
            return
        if p.lower().endswith(".csv"):
            df.to_csv(p, index=False, encoding="utf-8")
        else:
            df.to_excel(p, sheet_name=f"{self.kind.capitalize()} RF Summary", index=False)
        self.win.log(f"Summary kaydedildi: {p}")


class MatDBTab(QWidget):
    def __init__(self, win):
        super().__init__()
        self.win = win
        lay = QVBoxLayout(self)
        b = QPushButton("Excel'den yükle (MATERIAL_DATABASE sayfası)")
        b.clicked.connect(self.on_load)
        lay.addWidget(b)
        self.models, row = {}, QHBoxLayout()
        for k, title in (("strength", "Strength (Temperature, Material, Allowable)"),):
            col = QVBoxLayout()
            col.addWidget(QLabel(title))
            m = DFModel(empty_matdb()[k], [], editable=False)
            v = QTableView()
            v.setModel(m)
            v.setAlternatingRowColors(True)
            col.addWidget(v)
            row.addLayout(col)
            self.models[k] = m
        lay.addLayout(row, 1)

    def get(self):
        return {k: m.df for k, m in self.models.items()}

    def set(self, d):
        for k, m in self.models.items():
            if k in d and d[k] is not None:
                df = pd.DataFrame(d[k])
                for c in MATDB_COLS[k]:
                    if c not in df.columns:
                        df[c] = np.nan
                m.replace(df[MATDB_COLS[k]].reset_index(drop=True))
        mats = self.models["strength"].df["Material"].dropna().astype(str).unique().tolist()
        if mats:
            self.win.set_materials(mats)

    def on_load(self):
        p, _ = QFileDialog.getOpenFileName(self, "ASC input Excel", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        try:
            sh = pd.read_excel(p, sheet_name=None)
            d = {}
            if "MATERIAL_DATABASE" in sh:
                d["strength"] = sh["MATERIAL_DATABASE"][MATDB_COLS["strength"]].dropna(subset=["Material"])
            self.set(d)
            self.win.log(f"Malzeme DB yüklendi: {len(self.models['strength'].df)} satır")
        except Exception as e:
            self.win.log(f"Malzeme DB okunamadı: {e}")


class AnalyticTab(QWidget):
    def __init__(self, key, win):
        super().__init__()
        self.key, self.win, self.am = key, win, AMODES[key]
        self.kind = self.am["kind"]
        self.res = self.summ = self.sizing = pd.DataFrame()
        self.sizing_stamp = None
        d = SIZING_DEFAULTS[self.kind]
        lay = QVBoxLayout(self)
        src = "Bar Input (Property, Material, Width, t)" if self.kind == "bar" else "Web Input (Property, Material, t)"
        lay.addWidget(QLabel(f"Girdi: {src}   |   Yük: AVG Idealized (Dir sekmesi)   |   Allowable: Malzeme DB sekmesi"))

        grp = QGroupBox("Boyutlandırma aralığı ve hedef")
        g = QGridLayout(grp)

        def spin(v, dec=3, step=0.05):
            s = QDoubleSpinBox()
            s.setDecimals(dec)
            s.setRange(0, 100000)
            s.setSingleStep(step)
            s.setValue(v)
            return s

        for j, h in enumerate(("Başlangıç [mm]", "Bitiş [mm]", "Adım [mm]")):
            g.addWidget(QLabel(h), 0, j + 1)
        g.addWidget(QLabel("Kalınlık t"), 1, 0)
        self.t0, self.t1, self.dt = spin(d["t0"]), spin(d["t1"]), spin(d["dt"], 4, 0.01)
        for j, w in enumerate((self.t0, self.t1, self.dt)):
            g.addWidget(w, 1, j + 1)
        self.size_w = QCheckBox("Genişlik w'yi de boyutlandır")
        self.w0, self.w1, self.dw = spin(d["w0"]), spin(d["w1"]), spin(d["dw"], 4, 0.5)
        if self.kind == "bar":
            self.size_w.setChecked(d["size_w"])
            g.addWidget(self.size_w, 2, 0)
            for j, w in enumerate((self.w0, self.w1, self.dw)):
                g.addWidget(w, 2, j + 1)
        g.addWidget(QLabel("Hedef RF"), 3, 0)
        self.target = spin(d["target"], 3, 0.05)
        g.addWidget(self.target, 3, 1)
        g.addWidget(QLabel("Final boyut seçimi"), 3, 2)
        self.rule = QComboBox()
        for k, text in SIZING_RULES:
            self.rule.addItem(text, k)
        g.addWidget(self.rule, 3, 3, 1, 2)
        grp.hide()
        lay.addWidget(grp)
        settings_button = QPushButton("Input sizing ayarlarını aç")
        settings_button.clicked.connect(lambda: self.win.tabs.setCurrentWidget(self._input_tab()))
        lay.addWidget(settings_button)
        bar = QHBoxLayout()
        for text, fn in (("RF hesapla (mevcut boyutla)", self.on_rf), ("Boyutlandır", self.on_size),
                         ("Yeni boyutları Input'a uygula", self.on_apply), ("Aktif tabloyu CSV'ye aktar", self.on_csv)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            bar.addWidget(b)
        bar.addStretch()
        lay.addLayout(bar)

        self.sub = QTabWidget()
        self.models = {}
        for name in ("RF sonuçları (Property x Subcase)", "Property özeti", "Boyutlandırma sonucu"):
            m = DFModel(pd.DataFrame(), [], editable=False)
            v = QTableView()
            v.setModel(m)
            v.setAlternatingRowColors(True)
            self.sub.addTab(v, name)
            self.models[name] = m
        lay.addWidget(self.sub, 1)

    def get_params(self):
        inp_box = self._input_tab().sizing_box
        if inp_box is not None:
            ip = inp_box.get_params()
            return dict(
                t0=ip["t0"], t1=ip["t1"], dt=ip["dt"],
                size_w=ip["size_w"], w0=ip["w0"], w1=ip["w1"], dw=ip["dw"],
                target=ip["rf_min"], rf_min=ip["rf_min"], rf_max=ip["rf_max"],
                rule=ip["rule"],
            )
        return dict(t0=self.t0.value(), t1=self.t1.value(), dt=self.dt.value(), size_w=self.size_w.isChecked(),
                    w0=self.w0.value(), w1=self.w1.value(), dw=self.dw.value(), target=self.target.value(),
                    rf_min=self.target.value(), rf_max=0.0, rule=self.rule.currentData())

    def set_params(self, p):
        for k, w in (("t0", self.t0), ("t1", self.t1), ("dt", self.dt), ("w0", self.w0), ("w1", self.w1),
                     ("dw", self.dw), ("target", self.target)):
            if k in p:
                w.setValue(float(p[k]))
        self.size_w.setChecked(bool(p.get("size_w", False)))
        i = self.rule.findData(p.get("rule"))
        if i >= 0:
            self.rule.setCurrentIndex(i)

    def _input_tab(self):
        return self.win.bar_tab if self.kind == "bar" else self.win.web_tab

    def _job(self, fn_after, title, done):
        dirs, mdb = self.win.dir_tab.get(), self.win.mat_tab.get()
        inp = self.win.fm_filter(self.key, self._input_tab().get_df().copy())
        key = self.key
        inp = inp[inp["Property ID"].notna()]
        if inp.empty:
            self.win.log(f"{key}: etkin property yok.")
            return False
        if not self.win._check_loads(dirs, self.am["regime"]):
            return False
        if mdb["strength"].empty:
            return self.win._readiness_error("Malzeme DB sekmesinde Allowable tablosunu yükleyin.")

        def job(progress, msg):
            data, warns = analytic_data(key, dirs, inp, mdb, msg)
            return fn_after(data), warns
        return self.win.start_job(f"{self.am['title']}: {title}", job, done)

    def on_rf(self):
        if self.win._busy():
            return False
        inp = self._input_tab().get_df()
        previous_ids = set(self.summ["Property ID"].dropna()) if not self.summ.empty else set()
        self.win.clear_mode_results(self.key, set(inp["Property ID"].dropna()) | previous_ids)
        return self._job(lambda data: analytic_rf(self.key, data), "RF hesabı", self._done_rf)

    def _done_rf(self, out):
        (res, summ), warns = out
        for w in warns:
            self.win.log("UYARI: " + w)
        self.res, self.summ = res, summ
        if len(summ):
            self.win.push_summary(self.key, pd.DataFrame({
                "Property ID": summ["Property ID"].to_numpy(), "RF": summ["Min RF"].to_numpy(),
                "Loadcase": summ["Kritik Subcase"].to_numpy(), "Thickness": summ["t [mm]"].to_numpy()}))
        names = list(self.models)
        self.models[names[0]].replace(res)
        self.models[names[1]].replace(summ)
        self.sub.setCurrentIndex(1)
        low = int((summ["Min RF"] < 1.0).sum()) if len(summ) else 0
        self.win.log(f"{self.am['title']}: {len(summ)} property, RF<1: {low}")

    def on_size(self):
        p = self.get_params()
        if not self.win._validate_sizing(p, width=p["size_w"]):
            return False
        stamp = self.win.sizing_stamp(self.key)
        def done(out):
            self.sizing_stamp = stamp
            self._done_size(out)
        return self._job(lambda data: analytic_size(self.key, data, p), "boyutlandırma", done)

    def _done_size(self, out):
        sizing, warns = out
        for w in warns:
            self.win.log("UYARI: " + w)
        self.sizing = sizing
        self.models["Boyutlandırma sonucu"].replace(sizing)
        self.sub.setCurrentIndex(2)
        bad = int((~sizing["Durum"].astype(str).str.startswith("OK")).sum()) if len(sizing) else 0
        self.win.log(f"{self.am['title']}: {len(sizing)} property boyutlandı, hedefi sağlamayan: {bad}")

    def on_apply(self):
        if self.win._busy() or self.sizing_stamp is None or self.sizing_stamp != self.win.sizing_stamp(self.key):
            self.win.log("Güncel bağımsız sizing sonucu gerekli. Ortak sizing için Summary'den PSRFC geçenleri uygulayın.")
            return
        if self.sizing.empty:
            self.win.log("Önce 'Boyutlandır'.")
            return
        tab, df = self._input_tab(), self._input_tab().get_df().copy()
        view = self.sub.widget(2)
        rows = sorted({i.row() for i in view.selectionModel().selectedIndexes()})
        s = self.sizing.iloc[rows] if rows else self.sizing
        s = s[s["t yeni [mm]"].notna() & (s["t yeni [mm]"] > 0) & s["RF yeni"].notna() & s["Durum"].astype(str).str.startswith("OK")]
        if s.empty:
            self.win.log("Uygulanabilir sizing sonucu yok.")
            return
        n = 0
        for _, r in s.iterrows():
            if pd.isna(r["t yeni [mm]"]):
                continue
            m = df["Property ID"] == r["Property ID"]
            apply_input_thickness(df, m, r["t yeni [mm]"], self.kind)
            if self.kind == "bar" and "w yeni [mm]" in r and pd.notna(r["w yeni [mm]"]):
                df.loc[m, "Width [mm]"] = r["w yeni [mm]"]
            n += int(m.sum())
        tab.set_df(df)
        self.win.log(f"{n} satır Input'a uygulandı ({'seçili' if rows else 'tümü'}).")
        self.win.push_summary(self.key, pd.DataFrame({
            "Property ID": s["Property ID"].to_numpy(), "RF": s["RF yeni"].to_numpy(),
            "Loadcase": s["Kritik Subcase"].to_numpy(), "Thickness": s["t yeni [mm]"].to_numpy()}), overwrite=True)

    def on_csv(self):
        i = self.sub.currentIndex()
        df = self.models[list(self.models)[i]].df
        if df.empty:
            self.win.log("Aktif tablo boş.")
            return
        p, _ = QFileDialog.getSaveFileName(self, "CSV kaydet", f"{self.key}_{i}.csv", "CSV (*.csv)")
        if p:
            df.to_csv(p, index=False, encoding="utf-8")
            self.win.log(f"Kaydedildi: {p}")


# ====================================================================== Dir (ALL / AVG As-Is / AVG Idealized) + Ayarlar
DIR_FIELDS = [
    ("all_load", "ALL Eleman Yükleri (StrCon, IrB1D/2D, Crpl, UNTCHD, Temp)"),
    ("avg_asis_load", "AVG As-Is Yükleri (ERES, TRES)"),
    ("avg_ideal_load", "AVG Idealized Yükleri (MtrStr, BarStr, BuckOns, LocBuck)"),
    ("toolbox_path", "Stress Toolbox (.xlsm)"),
    ("output_dir", "Çıktı klasörü"),
    ("ritz_dir", "Ritz batch klasörü"),
]


class DirTab(QWidget):
    toolbox_changed = Signal()
    h5_loads_changed = Signal(str, str)

    def __init__(self):
        super().__init__()
        form = QFormLayout(self)
        self.fmt = QComboBox()
        self.fmt.addItem("h5  –  yükleri H5 dosyasından oku (ALL + AVG As-Is + AVG Idealized)", "h5")
        self.fmt.addItem("csv  –  yükleri CSV dosyasından oku (ALL + AVG As-Is + AVG Idealized)", "csv")
        form.addRow("Yük formatı", self.fmt)
        self.edits = {}
        for key, label in DIR_FIELDS:
            e = QLineEdit()
            b = QPushButton("…")
            b.setMaximumWidth(30)
            b.clicked.connect(lambda _, k=key: self.browse(k))
            h = QHBoxLayout()
            h.addWidget(e)
            h.addWidget(b)
            form.addRow(label, h)
            self.edits[key] = e
        self.edits["toolbox_path"].editingFinished.connect(self.toolbox_changed.emit)

    def browse(self, key):
        if key in ("output_dir", "ritz_dir"):
            p = QFileDialog.getExistingDirectory(self, "Klasör seç")
        elif key in ("all_load", "avg_asis_load", "avg_ideal_load"):
            ps, _ = QFileDialog.getOpenFileNames(self, "Yük dosyası seç (çoklu olabilir)")
            p = ",".join(ps)
        else:
            p, _ = QFileDialog.getOpenFileName(self, "Dosya seç")
        if p:
            self.edits[key].setText(p)
            if key == "toolbox_path":
                self.toolbox_changed.emit()
            elif key in ("all_load", "avg_asis_load", "avg_ideal_load"):
                self.h5_loads_changed.emit(key, p)

    def get(self):
        d = {k: e.text().strip() for k, e in self.edits.items()}
        d["load_format"] = self.fmt.currentData()
        return d

    def set(self, d):
        mapped = dict(d)
        if not mapped.get("all_load"):
            mapped["all_load"] = mapped.get("all_h5") or mapped.get("asis_load") or mapped.get("all_bar_csv") or mapped.get("all_shell_csv") or ""
        if not mapped.get("avg_asis_load"):
            mapped["avg_asis_load"] = mapped.get("avg_asis_h5") or mapped.get("asis_load") or mapped.get("avg_shell_csv") or ""
        if not mapped.get("avg_ideal_load"):
            mapped["avg_ideal_load"] = mapped.get("avg_ideal_h5") or mapped.get("idealized_load") or mapped.get("avg_shell_csv") or ""
        for k, e in self.edits.items():
            if k in mapped:
                e.setText(str(mapped[k] or ""))
        i = self.fmt.findData(mapped.get("load_format"))
        if i >= 0:
            self.fmt.setCurrentIndex(i)


SETTING_OPTS = [
    ("run", "Çalıştır", [(1, "Evet – bu modu çalıştır"), (0, "Hayır – atla")], True),
    ("reduction", "Loadcase reduction (ASC29)",
     [(1, "Açık – sadece kritik loadcase'ler (hızlı)"), (0, "Kapalı – tüm loadcase'ler (yavaş)")], True),
    ("source", "Sonuç kaynağı (yakında)",
     [(0, "Hesapla – FE yüklerinden Toolbox ile hesapla"),
      (1, "Oku – çıktı klasöründeki önceki sonuç CSV'sini kullan")], False),
    ("sizing", "Sizing (yakında)",
     [(0, "Yok – sadece RF hesapla"),
      (1, "Rapid – kritik hasar modu bu olan property'leri RF≈1 yap"),
      (2, "Detailed – tüm property'leri RF≈1 yapmaya çalış")], False),
    ("sizing_src", "Sizing sonucu (yakında)",
     [(0, "Hesapla – sizing'i çalıştır"), (1, "Oku – önceki *_sized.csv'yi kullan")], False),
    ("rfcheck_src", "Son RF kontrolü (yakında)",
     [(0, "Hesapla – sizing sonrası RF kontrolünü çalıştır"),
      (1, "Oku – önceki *_Final_RF_Check.csv'yi kullan")], False),
]
SETTING_DEFAULTS = {"run": 1, "reduction": 1, "source": 0, "sizing": 0, "sizing_src": 0, "rfcheck_src": 0}


class SettingsTab(QWidget):
    def __init__(self):
        super().__init__()
        f = QVBoxLayout(self)
        f.addWidget(QLabel("Her mod için seçenekleri aşağıdan seç. 'yakında' yazan sütunlar kaydedilir "
                           "ama henüz hesapta kullanılmaz. (COH, SDWCH ve ILSS geçici olarak hariç tutulmuştur.)"))
        self.table = QTableWidget(len(SUM_MODES["web"]) + len(SUM_MODES["bar"]), len(SETTING_OPTS))
        self.table.setHorizontalHeaderLabels([o[1] for o in SETTING_OPTS])
        self.keys = SUM_MODES["web"] + SUM_MODES["bar"]
        self.table.setVerticalHeaderLabels([MODES[k].title if k in MODES else AMODES[k]["title"] for k in self.keys])
        self.combos = {}
        for r, k in enumerate(self.keys):
            for c, (opt, _, items, active) in enumerate(SETTING_OPTS):
                cb = QComboBox()
                for val, text in items:
                    cb.addItem(text, val)
                cb.setCurrentIndex(cb.findData(SETTING_DEFAULTS[opt]))
                cb.setEnabled(active and (k in MODES or opt == "run"))
                cb.setToolTip("Devrede" if cb.isEnabled() else "Bu modda / sürümde uygulanmaz")
                self.table.setCellWidget(r, c, cb)
                self.combos[(k, opt)] = cb
        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setStretchLastSection(True)
        f.addWidget(self.table)
        self.fast = QCheckBox("Hızlı hesap: Excel'i manuel hesaplama moduna al (önce eski sonuçla doğrula!)")
        self.visible = QCheckBox("Excel penceresi görünsün")
        self.auto_schema = QCheckBox("Toolbox yolu girilince başlıkları ve açılır liste seçeneklerini Toolbox'tan otomatik oku")
        self.auto_schema.setChecked(True)
        f.addWidget(self.fast)
        f.addWidget(self.visible)
        f.addWidget(self.auto_schema)

        run_row = QHBoxLayout()
        self.btn_run_all = QPushButton("Run (Önce Web, Sonra Bar)")
        self.btn_run_all.setToolTip(
            "Çalıştır = Evet seçili failure modlarını önce Web modları, ardından Bar modları sırasıyla çalıştırır."
        )
        run_row.addWidget(self.btn_run_all)
        run_row.addStretch()
        f.addLayout(run_row)
        f.addStretch()

    def mode(self, key):
        return {opt: self.combos[(key, opt)].currentData() for opt, *_ in SETTING_OPTS}

    def get(self):
        return {"fast": self.fast.isChecked(), "visible": self.visible.isChecked(),
                "auto_schema": self.auto_schema.isChecked(), "modes": {k: self.mode(k) for k in self.keys}}

    def set(self, d):
        self.fast.setChecked(bool(d.get("fast", self.fast.isChecked())))
        self.visible.setChecked(bool(d.get("visible", self.visible.isChecked())))
        self.auto_schema.setChecked(bool(d.get("auto_schema", self.auto_schema.isChecked())))
        for raw_k, opts in d.get("modes", {}).items():
            k = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
            for opt, val in opts.items():
                cb = self.combos.get((k, opt))
                if cb is not None and cb.findData(val) >= 0:
                    cb.setCurrentIndex(cb.findData(val))


# ====================================================================== ana pencere
class MainWindow(QMainWindow):
    def __init__(self, demo=False):
        super().__init__()
        self.demo, self.materials, self.worker, self.queue = demo, list(MATERIALS_DEFAULT), None, []
        self.detailed_runs = {}
        self.job_active = False
        self.batch_total = 0
        self.batch_skipped = 0
        self.matdb_seed = empty_matdb()
        self.setWindowTitle("ASC Toolbox Arayüzü v14" + ("  [DEMO: sahte toolbox]" if demo else ""))
        self.resize(1400, 850)

        self.tabs = QTabWidget()
        self.tabs.setUsesScrollButtons(True)
        self.tabs.setElideMode(Qt.ElideRight)
        self.dir_tab, self.set_tab = DirTab(), SettingsTab()
        self.web_tab = TableTab(WEB_INPUT, self, prop_kind="web", model=WebInputModel(empty_table(WEB_INPUT, initial_rows=25), WEB_INPUT))
        self.bar_tab = TableTab(BAR_INPUT, self, prop_kind="bar")
        self.sum_web = SummaryTab("web", self)
        self.sum_bar = SummaryTab("bar", self)
        self.sizing_web = SummaryTab("web", self)
        self.sizing_bar = SummaryTab("bar", self)
        for kind, tab in (("web", self.sum_web), ("bar", self.sum_bar)):
            apply_button = QPushButton("PSRFC geçenleri Input'a uygula")
            apply_button.clicked.connect(lambda checked=False, k=kind: self.apply_detailed(k))
            tab.extra_bar.insertWidget(1, apply_button)
        self.mode_tabs = {k: ModeTab(m, self) for k, m in MODES.items()}
        self.mat_tab = MatDBTab(self)
        self.an_tabs = {k: AnalyticTab(k, self) for k in AMODES}
        for w, n in ((self.dir_tab, "Dir"), (self.set_tab, "Ayarlar"), (self.web_tab, "Web Input"),
                     (self.bar_tab, "Bar Input"),
                     (self.sum_web, "Web Summary"), (self.sum_bar, "Bar Summary"), (self.sizing_web, "Web Detailed Sizing"), (self.sizing_bar, "Bar Detailed Sizing"), (self.mat_tab, "Malzeme DB")):
            self.tabs.addTab(w, n)
        for k, t in self.an_tabs.items():
            on = AMODES[k]["active"]
            i = self.tabs.addTab(t, k + ("" if on else " (pasif)"))
            self.tabs.setTabToolTip(i, AMODES[k]["title"])
            self.tabs.setTabEnabled(i, on)
        for k, t in self.mode_tabs.items():
            i = self.tabs.addTab(t, k)
            self.tabs.setTabToolTip(i, MODES[k].title)

        self.home = self._build_home()
        self.tabs.insertTab(0, self.home, "Başlangıç")
        self.tabs.setCurrentWidget(self.home)
        self._syncing = False
        self._sync_timer = QTimer(self)
        self._sync_timer.setSingleShot(True)
        self._sync_timer.setInterval(150)
        self._sync_timer.timeout.connect(self.do_sync)
        for t in (self.web_tab, self.bar_tab):
            t.model.changed.connect(self._sync_timer.start)
        self.dir_tab.toolbox_changed.connect(self.on_toolbox_changed)
        self.dir_tab.h5_loads_changed.connect(self.on_h5_loads_changed)

        self.logbox = QPlainTextEdit()
        self.logbox.setReadOnly(True)
        self.logbox.setMaximumHeight(130)
        split = QSplitter(Qt.Vertical)
        split.addWidget(self.tabs)
        split.addWidget(self.logbox)
        split.setStretchFactor(0, 5)
        self.setCentralWidget(split)
        self.status_text = QLabel("Hazır")
        self.status_progress = QProgressBar()
        self.status_progress.setMaximumWidth(220)
        self.status_progress.setRange(0, 1)
        self.status_progress.setValue(0)
        self.statusBar().addWidget(self.status_text, 1)
        self.statusBar().addPermanentWidget(self.status_progress)
        self.tabs.currentChanged.connect(lambda *_: self.refresh_home())
        for edit in self.dir_tab.edits.values():
            edit.textChanged.connect(lambda *_: self.refresh_home())
        for model in self.mat_tab.models.values():
            model.changed.connect(self.refresh_home)
        self.refresh_home()

        m = self.menuBar().addMenu("Proje")
        for text, fn in (("Aç (JSON)…", self.open_project), ("Kaydet (JSON)…", self.save_project),
                         ("Eski Excel'den içe aktar…", self.import_excel),
                         ("Malzeme listesini Excel'den yükle…", self.load_materials)):
            a = QAction(text, self)
            a.triggered.connect(fn)
            m.addAction(a)
        a2 = QAction("Toolbox'tan başlıkları ve açılır liste seçeneklerini oku", self)
        a2.triggered.connect(self.read_schema)
        m.addAction(a2)
        self.set_tab.btn_run_all.clicked.connect(self.run_web_then_bar)
        m2 = self.menuBar().addMenu("Hesapla")
        a = QAction("Ayarlar'da 'Çalıştır = Evet' olan tüm modları sırayla çalıştır", self)
        a.triggered.connect(self.run_enabled)
        m2.addAction(a)
        a_wb = QAction("Run (Önce Web, Sonra Bar)", self)
        a_wb.triggered.connect(self.run_web_then_bar)
        m2.addAction(a_wb)
        for kind in ("web", "bar"):
            action = QAction(f"{kind.upper()} Detailed Sizing + PSRFC", self)
            action.triggered.connect(lambda checked=False, k=kind: self.start_detailed(k))
            m2.addAction(action)
            apply_action = QAction(f"{kind.upper()} PSRFC geçen kalınlıkları Input'a uygula", self)
            apply_action.triggered.connect(lambda checked=False, k=kind: self.apply_detailed(k))
            m2.addAction(apply_action)

    def _build_home(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(28, 22, 28, 22)
        title = QLabel("ASC Structural Analysis")
        title.setStyleSheet("font-size: 26px; font-weight: 600; color: #185c71;")
        layout.addWidget(title)
        self.home_info = QLabel()
        self.home_info.setWordWrap(True)
        self.home_info.setStyleSheet("background: #e7f0f3; color: #163b4b; padding: 12px; border-radius: 4px;")
        layout.addWidget(self.home_info)
        sections = [
            ("1. Proje ve girdiler", [
                ("Proje aç", self.open_project), ("Eski ASC Excel içe aktar", self.import_excel),
                ("Yük dosyaları ve Toolbox", lambda: self.tabs.setCurrentWidget(self.dir_tab)),
                ("Malzeme DB", lambda: self.tabs.setCurrentWidget(self.mat_tab)),
                ("Web Input", lambda: self.tabs.setCurrentWidget(self.web_tab)),
                ("Bar Input", lambda: self.tabs.setCurrentWidget(self.bar_tab)),
                ("Failure mode ayarları", lambda: self.tabs.setCurrentWidget(self.set_tab))]),
            ("2. Analiz ve boyutlandırma", [
                ("Tüm etkin RF analizlerini çalıştır", self.run_web_then_bar),
                ("Web Detailed Sizing + PSRFC", lambda: self.start_detailed("web")),
                ("Bar Detailed Sizing + PSRFC", lambda: self.start_detailed("bar"))]),
            ("3. Sonuç ve uygulama", [
                ("Web Summary", lambda: self.tabs.setCurrentWidget(self.sum_web)),
                ("Bar Summary", lambda: self.tabs.setCurrentWidget(self.sum_bar)),
                ("Web PSRFC geçenleri uygula", lambda: self.apply_detailed("web")),
                ("Bar PSRFC geçenleri uygula", lambda: self.apply_detailed("bar")),
                ("Projeyi kaydet", self.save_project)])]
        for name, actions in sections:
            group = QGroupBox(name)
            grid = QGridLayout(group)
            for i, (label, action) in enumerate(actions):
                button = QPushButton(label)
                button.setMinimumHeight(36)
                if name.startswith("2."):
                    button.setStyleSheet("QPushButton { background:#185c71; color:white; border:1px solid #185c71; border-radius:4px; padding:8px; } QPushButton:hover { background:#237489; }")
                button.clicked.connect(lambda checked=False, f=action: f())
                grid.addWidget(button, i // 3, i % 3)
            layout.addWidget(group)
        layout.addStretch()
        return page

    def refresh_home(self):
        if not hasattr(self, "home_info"):
            return
        dirs = self.dir_tab.get()
        web = int(self.web_tab.get_df()["Property ID"].notna().sum())
        bar = int(self.bar_tab.get_df()["Property ID"].notna().sum())
        material_count = len(self.mat_tab.get()["strength"])
        sources = sum(bool(dirs[key]) and all(os.path.isfile(p.strip()) for p in dirs[key].split(",") if p.strip())
                      for key in ("all_load", "avg_asis_load", "avg_ideal_load"))
        mode = "Demo – sentetik yükler / sahte Toolbox" if self.demo else "Gerçek analiz"
        toolbox = "Demo" if self.demo else ("Hazır" if os.path.isfile(dirs["toolbox_path"]) else "Yol seçin")
        self.home_info.setText(f"{mode}  •  Web: {web}  •  Bar: {bar}  •  Malzeme: {material_count} satır  •  Yük: {sources}/3  •  Toolbox: {toolbox}")

    def log(self, s):
        self.logbox.appendPlainText(str(s))

    def _busy(self):
        return self.job_active or bool(self.worker and self.worker.isRunning())

    def _job_error(self, text):
        self.log(text)
        message = text.strip().splitlines()[-1] if text.strip() else "Hesap hatası"
        self.status_text.setText("Hesap hatası: " + message)
        if self.batch_total:
            self.batch_skipped += 1
        else:
            QMessageBox.critical(self, "Hesap hatası", message)

    def _editing_enabled(self, enabled):
        for tab in (self.dir_tab, self.set_tab, self.web_tab, self.bar_tab, self.mat_tab,
                    *self.mode_tabs.values(), *self.an_tabs.values()):
            tab.setEnabled(enabled)

    def _worker_finished(self):
        self.job_active = False
        self._editing_enabled(True)
        self.status_progress.setRange(0, 1)
        self.status_progress.setValue(0)
        self.refresh_home()
        if self.batch_total:
            QTimer.singleShot(0, self._pop_queue)
        elif not self.status_text.text().startswith("Hesap hatası"):
            self.status_text.setText("Hazır")

    def _launch_worker(self, title, job, done, tab=None):
        if self._busy():
            self.log("Önceki hesap sürüyor.")
            return False
        self.job_active = True
        self._editing_enabled(False)
        self.worker = Worker(job)
        self.worker.msg.connect(self.log)
        self.worker.failed.connect(self._job_error)
        self.worker.finished.connect(self._worker_finished)
        self.worker.done.connect(done)
        self.status_text.setText(title)
        self.status_progress.setRange(0, 0)
        if tab is not None:
            tab.pb.setValue(0)
            self.worker.progress.connect(lambda a, b: (tab.pb.setMaximum(b), tab.pb.setValue(a)))
        self.worker.progress.connect(lambda a, b: (self.status_progress.setMaximum(max(b, 1)), self.status_progress.setValue(a)))
        self.log(title + " başladı.")
        self.worker.start()
        return True

    def closeEvent(self, event):
        if self._busy() or self.queue:
            self.log("Hesap sürüyor. Pencereyi hesap tamamlandıktan sonra kapatın.")
            event.ignore()
            return
        super().closeEvent(event)

    def _tb_factory(self, mode, dirs):
        fast, vis = self.set_tab.fast.isChecked(), self.set_tab.visible.isChecked()
        demo = self.demo
        ritz = mode.key == "BuckOns"

        def make():
            if demo:
                return FakeToolbox()
            return ExcelToolbox(dirs["toolbox_path"], fast_calc=fast and not ritz, visible=vis,
                                ritz_dir=dirs.get("ritz_dir", ""), read_only=not ritz)
        return make

    def _check_ready(self, mode, dirs):
        if self._busy():
            self.log("Önceki hesap sürüyor.")
            return False
        if not self.demo and not os.path.isfile(dirs["toolbox_path"]):
            return self._readiness_error("Dir sekmesinde geçerli Stress Toolbox dosyası seçin.")
        if not self.demo and mode.key == "BuckOns" and not os.path.isfile(os.path.join(dirs.get("ritz_dir", ""), "Ritz_batch.exe")):
            return self._readiness_error("Dir sekmesinde Ritz_batch.exe bulunan klasörü seçin.")
        return True

    def _readiness_error(self, message):
        self.log("UYARI: " + message)
        self.status_text.setText(message)
        if not self.batch_total:
            QMessageBox.warning(self, "Eksik / geçersiz girdi", message)
        return False

    def _check_loads(self, dirs, regime):
        paths = [p.strip() for p in load_path_for(dirs, regime).split(",") if p.strip()]
        missing = [p for p in paths if not os.path.isfile(p)]
        if not paths or missing:
            return self._readiness_error(f"{regime} yük dosyalarını Dir sekmesinden kontrol edin." + (" Eksik: " + ", ".join(missing) if missing else ""))
        return True

    def _check_mode_data(self, mode, df, dirs):
        if not mode.load_col or df[mode.load_col].isna().any():
            if not self._check_loads(dirs, mode.load_regime):
                return False
        return True

    def _validate_sizing(self, params, width=False):
        try:
            t0, t1, dt = (float(params[k]) for k in ("t0", "t1", "dt"))
            if t0 <= 0 or t1 < t0 or dt <= 0 or not all(np.isfinite([t0,t1,dt])):
                raise ValueError("Kalınlık başlangıcı ve adımı pozitif olmalı, bitiş başlangıçtan küçük olmamalı.")
            candidates = int(np.floor((t1-t0)/dt + 1e-9)) + 1
            if candidates > 100000:
                raise ValueError(f"{candidates:,} aday oluşuyor. Adım değerini artırın veya aralığı daraltın.")
            low = float(params.get("rf_min", params["target"]))
            high = float(params.get("rf_max", 0))
            if not np.isfinite(low) or low <= 0 or not np.isfinite(high) or high < 0 or (high and high < low):
                raise ValueError("RF alt sınırı pozitif, üst sınır 0 veya alt sınırdan büyük/eşit olmalı.")
            if width:
                w0, w1, dw = (float(params[k]) for k in ("w0", "w1", "dw"))
                if w0 <= 0 or w1 < w0 or dw <= 0 or not all(np.isfinite([w0,w1,dw])):
                    raise ValueError("Genişlik başlangıç, bitiş ve adımını kontrol edin.")
                total = candidates * (int(np.floor((w1-w0)/dw + 1e-9)) + 1)
                if total > 100000:
                    raise ValueError(f"{total:,} kalınlık/genişlik adayı oluşuyor. Adımları artırın.")
        except (KeyError, ValueError) as exc:
            return self._readiness_error(str(exc))
        return True

    def _wire(self, tab, job, done):
        return self._launch_worker(tab.mode.title, job, done, tab)

    def _fm_target(self, key, tip=None):
        return {
            "Crpl": ("bar", "Crpl"), "LocBuck": ("bar", "LocBuck"), "BuckOns": ("web", "BuckOns"),
            "IrB1D": ("bar", "IrB1D"), "IrB2D": ("web", "IrB2D"),
            "BarStr": ("bar", "BarStr"), "MtrStr": ("web", "MtrStr"),
            "StrCon": ("web", "StrCon"), "UNTCHD": ("web", "UNTCHD"),
            "ERES": ("web", "ERES"), "TRES": ("web", "TRES"),
        }[key]

    def _fm_enabled(self, kind, col, pid):
        df = (self.web_tab if kind == "web" else self.bar_tab).get_df()
        return fm_lookup(df, col).get(int(pid)) != FM_NO

    def fm_filter(self, key, df):
        if df.empty or "Property ID" not in df.columns:
            return df
        cache, tips = {}, (df["Tip"] if "Tip" in df.columns else [None] * len(df))

        def ok(pid, tip):
            if pd.isna(pid):
                return True
            kind, col = self._fm_target(key, tip)
            if (kind, col) not in cache:
                cache[(kind, col)] = fm_lookup((self.web_tab if kind == "web" else self.bar_tab).get_df(), col)
            return cache[(kind, col)].get(int(pid)) != FM_NO
        mask = [ok(p, t) for p, t in zip(df["Property ID"], tips)]
        n = len(mask) - sum(mask)
        if n:
            self.log(f"Failure Mode seçiminde 'Hayır' olan {n} satır atlandı.")
        return df[mask]

    def schedule_sync(self):
        self._sync_timer.start()

    def sync_one(self, tab, force=None):
        rows = source_rows(tab.mode.key, self.web_tab.get_df(), self.bar_tab.get_df())
        old_ids = set(tab.get_df()["Property ID"].dropna())
        new, snap, ch = sync_mode_table(tab.mode, tab.get_df(), rows, self._fm_enabled, tab.snap, force)
        tab.snap = snap
        if ch:
            tab.set_df(new)
            removed = old_ids - set(new["Property ID"].dropna())
            if removed:
                self.clear_mode_results(tab.mode.key, removed)
        return ch

    def do_sync(self):
        if self._syncing:
            return
        self._syncing = True
        try:
            web_updated = apply_web_material_ply_rules(self.web_tab.get_df())
            if not web_updated.equals(self.web_tab.get_df()):
                self.web_tab.model.replace(web_updated)
                self.web_tab.view.ensure_trailing_blank_rows(5)
            for t in self.mode_tabs.values():
                self.sync_one(t)
            for kind, input_tab, summary_tab in (("web", self.web_tab, self.sum_web), ("bar", self.bar_tab, self.sum_bar)):
                valid = set(input_tab.get_df()["Property ID"].dropna())
                for key in SUM_MODES[kind]:
                    if key in MODES:
                        valid.update(self.mode_tabs[key].get_df()["Property ID"].dropna())
                current = summary_tab.get_df()
                keep = current["Property ID"].isin(valid)
                if not keep.all():
                    summary_tab.set_df(current.loc[keep].reset_index(drop=True))
        finally:
            self._syncing = False
        self.refresh_home()

    def push_summary(self, key, per, overwrite=False):
        if per is None or per.empty:
            return
        tab = self.sum_web if key in SUM_MODES["web"] else self.sum_bar
        tab.update_mode(key, per, overwrite)

    def sizing_stamp(self, key):
        kind = "web" if key in SUM_MODES["web"] else "bar"
        inp = self.web_tab if kind == "web" else self.bar_tab
        def rows(frame):
            return self._records(frame[frame["Property ID"].notna()])
        mode_rows = None
        if key in MODES:
            tab = self.mode_tabs[key]
            cols = [c.name for c in tab.mode.cols if c.kind != "calc"]
            mode_rows = rows(tab.get_df()[cols])
        return json.dumps({"web": rows(self.web_tab.get_df()), "bar": rows(self.bar_tab.get_df()),
                           "mode": mode_rows, "params": inp.sizing_box.get_params(),
                           "dirs": self.dir_tab.get(), "settings": self.set_tab.get(),
                           "db": {k:self._records(f) for k,f in self.mat_tab.get().items()}}, sort_keys=True, ensure_ascii=False)

    def start_detailed(self, kind):
        if self._busy() or self.batch_total:
            self.log("Önceki hesap sürüyor.")
            return
        self.do_sync()
        input_tab = self.web_tab if kind == "web" else self.bar_tab
        inp = input_tab.get_df().copy()
        params = input_tab.sizing_box.get_params()
        if not self._validate_sizing(params):
            return False
        if params.get("size_w"):
            self.log("Detailed Sizing: ortak kalınlık kontrolü için genişlik sabit. Bar Input'ta genişlik taramasını kapatın.")
            return
        dirs, matdb = self.dir_tab.get(), self.mat_tab.get()
        bar = self.bar_tab.get_df().copy()
        settings = self.set_tab.get()
        tables, expected, factories = {}, {}, {}
        for key in SUM_MODES[kind]:
            if self.set_tab.mode(key)["run"] != 1:
                continue
            if key in AMODES:
                table = self.fm_filter(key, inp.copy())
            else:
                if self.set_tab.mode(key)["run"] != 1:
                    continue
                table = self.fm_filter(key, self.mode_tabs[key].get_df().copy())
            table = table[table["Property ID"].notna()]
            expected[key] = set(int(x) for x in table["Property ID"])
            # Include enabled input properties with missing mode rows.
            expected[key].update(int(x) for x in self.fm_filter(key, inp)["Property ID"].dropna())
            if not expected[key]:
                continue
            tables[key] = table
            if key in AMODES:
                if not self._check_loads(dirs, AMODES[key]["regime"]):
                    return False
                if matdb["strength"].empty:
                    return self._readiness_error("Malzeme DB sekmesinde Allowable tablosunu yükleyin.")
            if key in MODES:
                if not self._check_ready(MODES[key], dirs) or not self._check_mode_data(MODES[key], table, dirs):
                    return False
                factories[key] = self._tb_factory(MODES[key], dirs)
        if not tables:
            self.log("Detailed Sizing: etkin property yok.")
            return

        def job(progress, msg):
            return detailed_sizing(kind, tables, expected, params, dirs, bar, matdb, factories, msg)

        def done(out):
            proposal, final, sizes, warns = out
            for warning in warns:
                self.log("UYARI: " + warning)
            backend = self.sizing_web if kind == "web" else self.sizing_bar
            summary = self.sum_web if kind == "web" else self.sum_bar
            backend.set_df(proposal)
            summary.set_df(final)
            self.detailed_runs[kind] = (inp, bar, dirs, params, matdb, tables, settings, final.copy())
            for key, rows in sizes.items():
                if key in self.mode_tabs:
                    self.mode_tabs[key].sizing_stamp = None
                    self.mode_tabs[key].set_sizing(rows)
                else:
                    tab = self.an_tabs[key]
                    tab.sizing_stamp = None
                    tab.sizing = rows
                    tab.models["Boyutlandırma sonucu"].replace(rows)
            self.tabs.setCurrentWidget(summary)
            good = final["PSRFC Durum"].astype(str).str.startswith("OK").sum()
            self.log(f"PSRFC {kind}: {good}/{len(final)} property hedefi sağlıyor. Nihai kalınlıklar Summary'de.")

        self.start_job(f"{kind.upper()} Detailed Sizing + PSRFC", job, done)

    def apply_detailed(self, kind):
        if self.worker and self.worker.isRunning():
            self.log("Önceki hesap sürüyor.")
            return
        state = self.detailed_runs.get(kind)
        if state is None:
            self.log("Önce bu oturumda Detailed Sizing + PSRFC çalıştırın.")
            return
        inp, bar, dirs, params, matdb, tables, settings, final = state
        tab = self.web_tab if kind == "web" else self.bar_tab
        current = tab.get_df().copy()
        self.do_sync()
        unchanged = (current.equals(inp) and self.bar_tab.get_df().equals(bar)
                     and self.dir_tab.get() == dirs and tab.sizing_box.get_params() == params
                     and self.set_tab.get() == settings
                     and all(self.mat_tab.get()[k].equals(data) for k, data in matdb.items()))
        for key, table in tables.items():
            if key in MODES:
                now = self.fm_filter(key, self.mode_tabs[key].get_df())
                now = now[now["Property ID"].notna()]
                unchanged = unchanged and now.equals(table) and self.set_tab.mode(key)["run"] == 1
        if not unchanged:
            self.log("Girdi veya ayarlar değişti. Detailed Sizing + PSRFC yeniden çalıştırılmalı.")
            return
        accepted = final[final["PSRFC Durum"].str.startswith("OK") & final["Critical RF"].notna()]
        thickness = accepted.set_index("Property ID")["Thickness [mm]"]
        update = current["Property ID"].isin(thickness.index)
        apply_input_thickness(current, update, current.loc[update, "Property ID"].map(thickness), kind)
        tab.set_df(current)
        self.do_sync()
        self.detailed_runs.clear()
        self.log(f"PSRFC geçen {int(update.sum())} property için nihai kalınlık Input'a uygulandı.")

    def start_run(self, tab, df):
        dirs, mode = self.dir_tab.get(), tab.mode
        requested_ids = set(df["Property ID"].dropna())
        df = self.fm_filter(mode.key, df)
        df = df[df["Property ID"].notna()]
        self.clear_mode_results(mode.key, requested_ids - set(df["Property ID"]))
        if df.empty:
            self.log(f"{mode.title}: Failure Mode seçimine göre çalıştırılacak property yok.")
            return
        if not self._check_ready(mode, dirs) or not self._check_mode_data(mode, df, dirs):
            return False
        bar = self.bar_tab.get_df().copy()
        mdb = self.mat_tab.get()
        reduce, make = self.set_tab.mode(mode.key)["reduction"] == 1, self._tb_factory(mode, dirs)

        def job(progress, msg):
            with make() as tb:
                return run_mode(mode, df, bar, dirs, reduce, tb, progress, msg, matdb=mdb)
        pids = set(df["Property ID"].dropna())
        self.clear_mode_results(mode.key, pids)
        return self._wire(tab, job, lambda r: self.finish(tab, r))

    def start_size(self, tab, df, params):
        if not self._validate_sizing(params):
            return False
        dirs, mode = self.dir_tab.get(), tab.mode
        df = self.fm_filter(mode.key, df)
        df = df[df["Property ID"].notna()]
        if df.empty:
            self.log(f"{mode.title}: Failure Mode seçimine göre boyutlandırılacak property yok.")
            return
        if not self._check_ready(mode, dirs) or not self._check_mode_data(mode, df, dirs):
            return False
        bar = self.bar_tab.get_df().copy()
        mdb = self.mat_tab.get()
        reduce, make = self.set_tab.mode(mode.key)["reduction"] == 1, self._tb_factory(mode, dirs)
        stamp = self.sizing_stamp(mode.key)

        def job(progress, msg):
            with make() as tb:
                return size_toolbox(mode, df, bar, dirs, reduce, tb, params, progress, msg, matdb=mdb)

        def done(out):
            sizing, warns = out
            for w in warns:
                self.log("UYARI: " + w)
            if sizing.empty:
                self.log(f"{mode.title}: boyutlandırılacak satır yok.")
                return
            tab.sizing_stamp = stamp
            tab.set_sizing(sizing)
            bad = int((~sizing["Durum"].astype(str).str.startswith("OK")).sum())
            self.log(f"{mode.title}: {len(sizing)} property boyutlandı, hedefi sağlamayan: {bad}")
        self.log(f"{mode.title}: boyutlandırma ({len(df)} satır, {params['t0']}-{params['t1']} mm, adım {params['dt']})")
        return self._wire(tab, job, done)

    def on_h5_loads_changed(self, key, path_str):
        if self.dir_tab.get().get("load_format") != "h5":
            return
        try:
            if key in ("avg_ideal_load", "avg_asis_load"):
                h5_df = read_properties_from_h5(path_str, "web")
                self.web_tab.set_df(merge_h5_properties(self.web_tab.get_df(), h5_df, "web"))
                if self.bar_tab.get_df()["Property ID"].dropna().empty:
                    try:
                        bar_h5 = read_properties_from_h5(path_str, "bar")
                        self.bar_tab.set_df(merge_h5_properties(self.bar_tab.get_df(), bar_h5, "bar"))
                    except Exception:
                        pass
                self.do_sync()
                self.log(f"H5'ten Web Property ve geometri bilgileri çekildi ({len(h5_df)} property).")
            elif key == "all_load":
                try:
                    bar_h5 = read_properties_from_h5(path_str, "bar")
                    self.bar_tab.set_df(merge_h5_properties(self.bar_tab.get_df(), bar_h5, "bar"))
                    self.log(f"ALL H5'ten Bar Property ID'leri çekildi ({len(bar_h5)} property).")
                except Exception:
                    pass
                if self.web_tab.get_df()["Property ID"].dropna().empty:
                    try:
                        web_h5 = read_properties_from_h5(path_str, "web")
                        self.web_tab.set_df(merge_h5_properties(self.web_tab.get_df(), web_h5, "web"))
                    except Exception:
                        pass
                self.do_sync()
        except Exception as e:
            self.log(f"H5 otomatik property okuma uyarısı: {e}")

    def on_toolbox_changed(self):
        p = self.dir_tab.get()["toolbox_path"]
        if self.demo or not self.set_tab.auto_schema.isChecked() or not p or not os.path.isfile(p):
            return
        self.read_schema()

    def read_schema(self):
        dirs = self.dir_tab.get()
        if self.demo:
            self.log("Demo modunda toolbox yok.")
            return
        if not dirs["toolbox_path"]:
            QMessageBox.warning(self, "Toolbox", "Dir sekmesinde Stress Toolbox yolu boş.")
            return

        def job(progress, msg):
            out = {}
            with ExcelToolbox(dirs["toolbox_path"], read_only=True) as tb:
                for k, m in MODES.items():
                    try:
                        out[k] = tb.read_schema(m)
                    except Exception as e:
                        out[k] = {"error": str(e)}
            return out
        self.start_job("Toolbox başlıkları ve seçenekleri okunuyor", job, self.apply_schema)

    def apply_schema(self, d):
        nl = nc = 0
        collected_mats = []
        for k, s in d.items():
            m = MODES.get(k)
            if m is None:
                continue
            if s.get("error"):
                self.log(f"UYARI {m.title}: {s['error']}")
                continue
            labels = s.get("labels", [])
            if labels and len(labels) != len(m.tb_in_cols):
                self.log(f"UYARI {m.title}: toolbox {len(labels)} giriş başlığı verdi, beklenen {len(m.tb_in_cols)}")
            seen = {}
            for canon, lab in zip(m.tb_in_cols, labels):
                if not lab:
                    continue
                seen[lab] = seen.get(lab, 0) + 1
                try:
                    c = m.col(canon)
                except KeyError:
                    continue
                c.label = lab if seen[lab] == 1 else f"{lab} [{seen[lab]}]"
                nl += 1
            for canon, lab in zip(m.out_names, s.get("out_labels", [])):
                if lab:
                    m.out_labels[canon] = lab
            choices = s.get("choices", {})
            for cname, cvals in choices.items():
                if "Material" in cname and cvals:
                    for mv in cvals:
                        if mv not in collected_mats:
                            collected_mats.append(mv)
            nc += self.apply_choices({k: choices}, refresh=False)

        if collected_mats:
            self.materials = collected_mats
            for c in BAR_INPUT:
                if "Material" in c.name:
                    c.choices = tuple(collected_mats)
            for c in WEB_INPUT:
                if "Material" in c.name:
                    c.choices = tuple(collected_mats)

        for t in [self.web_tab, self.bar_tab, *self.mode_tabs.values()]:
            t.refresh_choices()
        self.log(f"Toolbox'tan {nl} başlık ve {nc} sütun için seçenek listesi yüklendi"
                 + (f" ({len(collected_mats)} malzeme güncellendi)." if collected_mats else "."))

    def schema_state(self):
        return {k: {"cols": {c.name: c.label for c in m.cols if c.label}, "out": dict(m.out_labels)}
                for k, m in MODES.items()}

    def apply_schema_state(self, st):
        for raw_k, s in st.items():
            k = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
            m = MODES.get(k)
            if m is None:
                continue
            for name, lab in s.get("cols", {}).items():
                try:
                    m.col(name).label = lab
                except KeyError:
                    pass
            m.out_labels.update(s.get("out", {}))

    def apply_choices(self, d, refresh=True):
        n = 0
        for raw_k, lists in d.items():
            k = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
            if k not in MODES:
                continue
            for name, vals in lists.items():
                try:
                    c = MODES[k].col(name)
                except KeyError:
                    continue
                if c.kind == "in" and "Material" not in name and vals:
                    c.choices, n = tuple(vals), n + 1
        if refresh:
            for t in self.mode_tabs.values():
                t.refresh_choices()
        return n

    def start_job(self, title, fn, done):
        return self._launch_worker(title, fn, done)

    def run_enabled(self):
        return self.run_web_then_bar()

    def run_web_then_bar(self):
        if self._busy() or self.batch_total:
            self.log("Önceki hesap dizisi sürüyor.")
            return False
        self.do_sync()
        self.queue = [k for kind in ("web", "bar") for k in SUM_MODES[kind]
                      if self.set_tab.mode(k)["run"] == 1]
        self.batch_total = len(self.queue)
        self.batch_skipped = 0
        for kind, summary_tab in (("web", self.sum_web), ("bar", self.sum_bar)):
            pids = set(summary_tab.get_df()["Property ID"].dropna())
            for key in SUM_MODES[kind]:
                if self.set_tab.mode(key)["run"] != 1:
                    self.clear_mode_results(key, pids)
        if not self.queue:
            self.log("Ayarlar'da etkin failure mode bulunamadı.")
            return False
        self.log("RF analiz sırası: " + ", ".join(self.queue))
        self._pop_queue()
        return True

    def _pop_queue(self):
        if self._busy():
            return
        while self.queue:
            key = self.queue.pop(0)
            if key in AMODES:
                started = self.an_tabs[key].on_rf()
            else:
                tab = self.mode_tabs[key]
                started = self.start_run(tab, tab.get_df().copy())
            if started:
                return
            self.batch_skipped += 1
        if self.batch_total:
            self.log(f"RF analiz dizisi tamamlandı. {self.batch_total-self.batch_skipped}/{self.batch_total} mod çalıştırıldı; {self.batch_skipped} atlandı/hatalı.")
        self.batch_total = 0
        self.status_text.setText("RF analiz dizisi tamamlandı")
        self.refresh_home()

    def clear_mode_results(self, key, pids):
        summary_tab = self.sum_web if key in SUM_MODES["web"] else self.sum_bar
        summary = summary_tab.get_df().copy()
        mask = summary["Property ID"].isin(pids)
        if mask.any():
            summary.loc[mask, [f"{key} RF", f"{key} Thickness"]] = np.nan
            summary.loc[mask, [f"{key} Loadcase", "PSRFC Durum"]] = ""
            summary = critical_summary(summary, "web" if key in SUM_MODES["web"] else "bar")
            summary_tab.set_df(summary)
        if key in MODES:
            tab = self.mode_tabs[key]
            mask = tab.model.df["Property ID"].isin(pids)
            tab.model.df.loc[mask, "Min RF"] = np.nan
            tab.model.df.loc[mask, ["Kritik Subcase", "Durum"]] = ""
            tab.model.layoutChanged.emit()
            tab.results = tab.results[~tab.results["Property ID"].isin(pids)].copy() if not tab.results.empty else tab.results
            tab.summary = tab.summary[~tab.summary["Property ID"].isin(pids)].copy() if not tab.summary.empty else tab.summary
            tab.show_results()

    def finish(self, tab, out):
        results, summary, warns = out
        for w in warns:
            self.log("UYARI: " + w)
        if not results.empty:
            tab.set_outputs(results, summary)
            self.push_summary(tab.mode.key, summary_per(tab.mode, results, summary))
            low = summary[summary["Min RF"] < 1.0]
            self.log(f"{tab.mode.title}: bitti. {len(summary)} property, RF<1: {len(low)}")

    def _records(self, df):
        obj = df.astype(object).where(df.notna(), None)
        for name in df.select_dtypes(include="number").columns:
            numeric = pd.to_numeric(df[name], errors="coerce").to_numpy(float, na_value=np.nan)
            obj.loc[np.isposinf(numeric), name] = "Infinity"
            obj.loc[np.isneginf(numeric), name] = "-Infinity"
        return json.loads(obj.to_json(orient="records"))

    def save_project(self):
        p, _ = QFileDialog.getSaveFileName(self, "Proje kaydet", "asc_project_v14.json", "JSON (*.json)")
        if not p:
            return
        data = {"dirs": self.dir_tab.get(), "settings": self.set_tab.get(), "materials": self.materials,
                "matdb": {k: self._records(v) for k, v in self.mat_tab.get().items()},
                "analytic": {k: t.get_params() for k, t in self.an_tabs.items()},
                "input_sizing": {"web": self.web_tab.sizing_box.get_params(), "bar": self.bar_tab.sizing_box.get_params()},
                "sizing_tb": {k: t.get_params() for k, t in self.mode_tabs.items() if t.mode.thk_kind},
                "choices": {k: {c.name: list(c.choices) for c in m.cols if c.choices and c.kind == "in"}
                            for k, m in MODES.items()},
                "schema": self.schema_state(),
                "summary": {"web": self._records(self.sum_web.get_df()), "bar": self._records(self.sum_bar.get_df())},
                "sizing_backend": {"web": self._records(self.sizing_web.get_df()), "bar": self._records(self.sizing_bar.get_df())},
                "snap": {k: t.snap for k, t in self.mode_tabs.items()},
                "web": self._records(self.web_tab.get_df()), "bar": self._records(self.bar_tab.get_df()),
                "tables": {k: self._records(t.get_df()) for k, t in self.mode_tabs.items()}}
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
            self.log(f"Kaydedildi: {p}")
        except OSError as exc:
            QMessageBox.warning(self, "Proje kaydedilemedi", str(exc))

    def open_project(self):
        if self._busy() or self.batch_total:
            self.log("Hesap tamamlanmadan proje değiştirilemez.")
            return
        p, _ = QFileDialog.getOpenFileName(self, "Proje aç", "", "JSON (*.json)")
        if not p:
            return
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            if not isinstance(d, dict):
                raise ValueError("Proje dosyası geçerli JSON nesnesi değil.")
            if self.apply_project(d) is not False:
                self.log(f"Yüklendi: {p}")
        except (OSError, ValueError, TypeError) as exc:
            QMessageBox.warning(self, "Proje açılamadı", str(exc))

    def _clear_calculations(self):
        self.detailed_runs.clear()
        for tab in self.mode_tabs.values():
            tab.results = tab.summary = tab.sizing = pd.DataFrame()
            tab.sizing_stamp = None
            tab.res_model.replace(pd.DataFrame())
            if hasattr(tab, "size_model"):
                tab.size_model.replace(pd.DataFrame())
        for tab in self.an_tabs.values():
            tab.res = tab.summ = tab.sizing = pd.DataFrame()
            tab.sizing_stamp = None
            for model in tab.models.values():
                model.replace(pd.DataFrame())

    def apply_project(self, d):
        if self._busy() or self.batch_total:
            self.log("Hesap tamamlanmadan proje değiştirilemez.")
            return False
        for key in ("dirs", "settings", "tables", "summary", "sizing_backend", "matdb", "input_sizing"):
            if key in d and d[key] is not None and not isinstance(d[key], dict):
                raise ValueError(f"Geçersiz proje alanı: {key}")
        for key in ("web", "bar"):
            if key in d and not isinstance(d[key], (list, dict)):
                raise ValueError(f"Geçersiz property tablosu: {key}")
        self._clear_calculations()
        self.dir_tab.set({**{k: "" for k in DIR_KEYS}, **(d.get("dirs") or {})})
        self.set_tab.set({"fast":False, "visible":False, "auto_schema":True,
                          "modes": {k: SETTING_DEFAULTS for k in self.set_tab.keys}})
        self.set_tab.set(d.get("settings") or {})
        self.set_materials(d.get("materials") or MATERIALS_DEFAULT)
        self.mat_tab.set(d.get("matdb") or empty_matdb())
        for k, p in d.get("analytic", {}).items():
            if k in self.an_tabs:
                self.an_tabs[k].set_params(p)
        in_sz = d.get("input_sizing") or {}
        self.web_tab.sizing_box.set_params(SIZING_DEFAULTS["web"])
        self.bar_tab.sizing_box.set_params(SIZING_DEFAULTS["bar"])
        if "web" in in_sz and self.web_tab.sizing_box is not None:
            self.web_tab.sizing_box.set_params(in_sz["web"])
        if "bar" in in_sz and self.bar_tab.sizing_box is not None:
            self.bar_tab.sizing_box.set_params(in_sz["bar"])
        for raw_k, p in d.get("sizing_tb", {}).items():
            k = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
            if k in self.mode_tabs:
                self.mode_tabs[k].set_params(p)
        if d.get("choices"):
            self.apply_choices(d["choices"])
        if d.get("schema"):
            self.apply_schema_state(d["schema"])
        web_df = pd.DataFrame(d.get("web", []))
        bar_df = pd.DataFrame(d.get("bar", []))
        for old_k, new_k in LEGACY_MODE_ALIASES.items():
            if old_k in web_df.columns and new_k not in web_df.columns:
                web_df = web_df.rename(columns={old_k: new_k})
        if "fm" in d:
            for kind, df_ref, spec in (("web", web_df, FM_WEB), ("bar", bar_df, FM_BAR)):
                fm_records = d.get("fm", {}).get(kind, [])
                if fm_records and not df_ref.empty and "Property ID" in df_ref.columns:
                    fm_old = pd.DataFrame(fm_records)
                    if "Property ID" in fm_old.columns:
                        fm_cols_present = [k for k, _ in spec if k in fm_old.columns and k not in df_ref.columns]
                        if fm_cols_present:
                            merged = df_ref.merge(fm_old[["Property ID"] + fm_cols_present], on="Property ID", how="left")
                            if kind == "web":
                                web_df = merged
                            else:
                                bar_df = merged
        self.web_tab.set_df(web_df)
        self.bar_tab.set_df(bar_df)
        for kind, tab in (("web", self.sum_web), ("bar", self.sum_bar)):
            tab.set_df(pd.DataFrame(d.get("summary", {}).get(kind, [])))
        for kind, tab in (("web", self.sizing_web), ("bar", self.sizing_bar)):
            tab.set_df(pd.DataFrame(d.get("sizing_backend", {}).get(kind, [])))
        raw_tables = d.get("tables", {})
        tables_d = {}
        for raw_k, rows in raw_tables.items():
            k = LEGACY_MODE_ALIASES.get(raw_k, raw_k)
            tables_d[k] = rows
        if "IrB" in tables_d and ("IrB1D" not in tables_d and "IrB2D" not in tables_d):
            old_irb_df = pd.DataFrame(tables_d["IrB"])
            if not old_irb_df.empty and "Tip" in old_irb_df.columns:
                tables_d["IrB1D"] = old_irb_df[old_irb_df["Tip"] == "1D"].drop(columns=["Tip"]).to_dict("records")
                tables_d["IrB2D"] = old_irb_df[old_irb_df["Tip"] == "2D"].drop(columns=["Tip"]).to_dict("records")
        raw_snap = d.get("snap", {})
        snap_d = {LEGACY_MODE_ALIASES.get(rk, rk): v for rk, v in raw_snap.items()}
        for k, t in self.mode_tabs.items():
            t.set_df(pd.DataFrame(tables_d.get(k, [])))
            t.snap = snap_d.get(k, {})
        for t in [self.web_tab, self.bar_tab, *self.mode_tabs.values()]:
            t.refresh_choices()

    def import_excel(self):
        if self._busy() or self.batch_total:
            self.log("Hesap tamamlanmadan proje değiştirilemez.")
            return
        p, _ = QFileDialog.getOpenFileName(self, "Eski ASC input Excel", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        try:
            r = legacy_import(p)
        except Exception:
            self.log(traceback.format_exc())
            return
        self._clear_calculations()
        for tab in (self.sum_web, self.sum_bar, self.sizing_web, self.sizing_bar):
            tab.set_df(pd.DataFrame())
        for tab in self.mode_tabs.values():
            tab.snap = {}
            tab.set_df(pd.DataFrame())
        self.dir_tab.set(r["dirs"])
        if r.get("settings"):
            self.set_tab.set({"modes": r["settings"]})
        self.bar_tab.set_df(r["bar"] if r["bar"] is not None else pd.DataFrame())
        self.web_tab.set_df(r["web"] if r.get("web") is not None else pd.DataFrame())
        self.mat_tab.set(r.get("matdb") or empty_matdb())
        for k, df in r["tables"].items():
            if k in self.mode_tabs:
                self.mode_tabs[k].set_df(df)
        self.do_sync()
        for s in r["info"]:
            self.log("Excel içe aktarma: " + s)

    def load_materials(self):
        if not self._busy():
            self.mat_tab.on_load()

    def set_materials(self, mats):
        if not mats:
            return
        self.materials = list(mats)
        for c in BAR_INPUT:
            if "Material" in c.name:
                c.choices = tuple(self.materials)
        for c in WEB_INPUT:
            if "Material" in c.name:
                c.choices = tuple(self.materials)
        for t in [self.web_tab, self.bar_tab, *self.mode_tabs.values()]:
            t.refresh_choices()

    def load_demo(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir_tab.set(make_fe(self._tmp.name))
        bar = demo_bar()
        self.bar_tab.set_df(bar)
        self.web_tab.set_df(pd.DataFrame({
            "Property ID": [3001, 3002],
            "Material": [MAT_2050, MAT_M91_194],
            "t [mm]": [2.0, 2.944],
            "X1 Bar": [1001, 1001], "X2 Bar": [1002, np.nan],
            "Y1 Bar": [1003, np.nan], "Y2 Bar": [np.nan, np.nan],
        }))
        self.mat_tab.set({
            "strength": pd.DataFrame({
                "Temperature": [23, 70, 23, 70, 23, 70],
                "Material": [MAT_2050] * 2 + [MAT_TI] * 2 + [MAT_M91_194] * 2,
                "Allowable": [360.0, 330.0, 820.0, 750.0, 650.0, 600.0],
            }),
        })
        self.do_sync()
        bo = self.mode_tabs["BuckOns"]
        df = bo.get_df()
        df["X Boundary Condition"] = df["Y Boundary Condition"] = "Simply Supported"
        df["Edge Restraint Definition"] = "Percent Fixity"
        df["a (mm)"], df["b (mm)"] = 400.0, 250.0
        bo.set_df(df)
        lb = self.mode_tabs["LocBuck"]
        df = lb.get_df()
        df["a (mm)"] = 100.0
        df["b (mm)"] = 20.0
        lb.set_df(df)
        self.log("DEMO verisi yüklendi (11 aktif mod: MtrStr, StrCon, IrB2D, BuckOns, UNTCHD, ERES, TRES, BarStr, IrB1D, Crpl, LocBuck).")


def main():
    app = QApplication(sys.argv)
    if sys.platform == "win32":
        app.setFont(QFont("Segoe UI", 10))
    w = MainWindow(demo="--demo" in sys.argv)
    if w.demo:
        w.load_demo()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
