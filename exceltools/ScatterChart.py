# ScatterChart.py
# Copyright (c) 2025 ncepst
# SPDX-License-Identifier: MIT
"""
新規Excelグラフ(散布図)の作成と書式設定を行うモジュールです

使用法:
    from ScatterChart import ScatterChart, RGB
    # ws の "H3" を起点とするデータから、標準プリセットの書式設定で新規の散布図を作成し、"A1" を左上として貼り付け
    chart = ScatterChart(ws, start_range="H3", paste_range="A1", preset="std")
"""
import xlwings as xw
from xlwings.constants import AxisType
from win32com.client import constants
import time
import math
from typing import Literal
from contextlib import contextmanager

# RGB値をExcel用の整数に変換するヘルパー関数
def RGB(r, g, b):
    return r | (g << 8) | (b << 16)

# cm → pt 換算関数 (1 point = 1/72 inch, 1 inch = 2.54 cm)
def cm_to_pt(cm):
    return cm * 72 / 2.54

def emphasize_line(axis,value=0,weight=1):
    axis.CrossesAt = value
    line = axis.Format.Line
    line.Weight = weight
    line.ForeColor.RGB = RGB(0,0,0)

PRESET = {
    # "Aptos Narrow 本文"は Excel 2021以降のみ
    "excel2021": {
        "title_font_size": 14,
        "title_font_color": RGB(89,89,89),
        "title_font_bold": False,
        "title_font_name": "Aptos Narrow 本文",
        "axis_title_font_size": 10,
        "axis_title_font_name": "Aptos Narrow 本文",
        "axis_title_font_color": RGB(89,89,89),
        "axis_title_font_bold": False,
        "axis_tick_font_color": RGB(89, 89, 89),
        "axis_tick_font_size": 9,
        "axis_tick_font_name": "Aptos Narrow 本文",
        "axis_tick_font_bold": False,
        "axis_line": True,
        "axis_line_color": RGB(191, 191, 191),
        "axis_line_weight": 0.75,        
        "x_major_grid": True,
        "y_major_grid": True,
        "x_minor_grid": None,
        "y_minor_grid": None,
        "major_grid_color": RGB(217, 217, 217),
        "major_grid_weight": 0.75,
        # TickMark: None, Inside, Outside, Cross
        "x_major_tickmark": constants.xlTickMarkNone,  # 目盛の内向き/外向きなし
        "y_major_tickmark": constants.xlTickMarkNone,
        "x_minor_tickmark": None,
        "y_minor_tickmark": None,
        # 外枠の有無は引数で指定してください
        "frame_color": RGB(217,217,217),
        "frame_weight": 0.75,
        "plot_area_frame": None,
        "plot_area_frame_color": RGB(0,0,0),
        "plot_area_frame_weight": 1.0,
        "style": "line+marker",
        "smooth": True,
        "alpha": None,
        "line_weight": 1.5,
        "marker": "C",
        "markersize": 5,
        "y2_major_grid": False,  # 副軸グリッド表示なし
        "y2_minor_grid": False,
        "y2_major_tickmark": constants.xlTickMarkNone,
        "y2_minor_tickmark": None,
        "legend_font_name": "Aptos Narrow 本文",
    },
    "std1": {
        "title_font_color": RGB(0,0,0),
        "axis_title_font_color": RGB(0,0,0), 
        "axis_tick_font_color": RGB(0,0,0),
    },
    "std2": {
        "title_font_color": RGB(0,0,0),
        "axis_title_font_color": RGB(0,0,0), 
        "axis_tick_font_color": RGB(0,0,0),
        "axis_tick_font_size": 12,
        "axis_title_font_size": 12,
        "title_font_name": "Meiryo UI",
        "axis_title_font_name": "Meiryo UI",
        "axis_tick_font_name": "Meiryo UI",
        "legend_font_name": "Meiryo UI",
        "plot_area_frame": True,
        "axis_line": True,
        "axis_line_color": RGB(0, 0, 0),  
        "x_major_tickmark": constants.xlTickMarkInside,
        "y_major_tickmark": constants.xlTickMarkInside,
        "title_font_size": 18,
        "legend_font_size": 10.5,
    },
    "std3": {
        "x_minor_grid": True,
        "x_minor_tickmark": constants.xlTickMarkInside,
    },
    "lin": {
        "marker": "N",
    },
    "log":{
        "marker": "N",
        "x_log": True,
    },
    "loglog":{
        "y_log": True,
        "y_minor_grid": True,
        "y_minor_tickmark": constants.xlTickMarkInside,
    },
    "y2":{
        "y2": True,
        "y2_major_tickmark": constants.xlTickMarkOutside,
    },
    "no_grid":{
        "x_major_grid": False,
        "y_major_grid": False,
        "plot_area_frame": True,
        "axis_line": True,
        "axis_line_color": RGB(0, 0, 0), 
        "x_major_tickmark": constants.xlTickMarkInside,
        "y_major_tickmark": constants.xlTickMarkInside,
    },
    "grid":{
        "title_font_name": "Arial",
        "axis_title_font_name": "Arial",
        "axis_tick_font_name": "Arial",
        "title_font_bold": True,
        "axis_title_font_bold": True,
        "axis_tick_font_bold": True,
        "major_grid_color": RGB(0, 0, 0),
        "axis_line_color": RGB(0, 0, 0),
        "x_major_tickmark": constants.xlTickMarkOutside,
        "y_major_tickmark": constants.xlTickMarkOutside,
        "frame_weight": 1,
        "major_grid_weight": 1,
        "axis_line_weight": 1,
        "axis_title_font_size": 12,
        "axis_tick_font_size": 12,
        "title_font_size": 14,
    },
    "no_change":{
    },
}
# std を excel2021 ベースで上書き
PRESET["std1"] = {**PRESET["excel2021"], **PRESET["std1"]}
PRESET["std2"] = {**PRESET["excel2021"], **PRESET["std2"]}
PRESET["std"] = {**PRESET["excel2021"], **PRESET["std2"]}
# std ベースで上書き
PRESET["no_grid"] = {**PRESET["std1"], **PRESET["no_grid"]}
PRESET["grid"] = {**PRESET["std1"], **PRESET["grid"]}
PRESET["std3"] = {**PRESET["std2"], **PRESET["std3"]}
PRESET["lin"] = {**PRESET["std2"], **PRESET["lin"]}
PRESET["log"] = {**PRESET["std3"], **PRESET["log"]}
PRESET["loglog"] = {**PRESET["log"], **PRESET["loglog"]}
PRESET["y2"] = {**PRESET["std2"], **PRESET["y2"]}

marker_map = {
        "C":constants.xlMarkerStyleCircle,
        "S":constants.xlMarkerStyleSquare,
        "D":constants.xlMarkerStyleDiamond,
        "T":constants.xlMarkerStyleTriangle,
        "N":constants.xlMarkerStyleNone
        }

# titleやframe_colorには、False(無効化)もしくは文字・値を入力します
# 優先順位 series cfg > 引数 > preset
# 高速モード: Excelの設定を一時的に変更し、終了時に復元する。
@contextmanager
def _fast_chart_mode(ws, enabled):
    if not enabled:
        yield
        return

    app = ws.book.app
    old_screen = app.screen_updating
    old_events = app.enable_events
    try:
        app.screen_updating = False
        app.enable_events = False
        yield
    finally:
        try:
            app.enable_events = old_events
        finally:
            app.screen_updating = old_screen


def ScatterChart(ws,
                 start_range = "A1",
                 row = None,
                 col = None,
                 paste_range = "A1",
                 width_cm = 12.54,
                 height_cm = 7.54,
                 preset: Literal["excel2021", "std1", "std", "lin", "log", "y2", "std3", "no_grid", "grid", "no_change"]= "std",
                 name = None,
                 title: Literal[None, False, "タイトル"] = False,       # 無効化:False
                 title_font_color = None,
                 title_font_size = None,
                 title_space = +0,
                 series_list: list[dict]|None = None,
                 style: Literal[None, "line+marker", "line", "marker", "dash", "dash+marker", "chain"] = None,
                 smooth = None,
                 marker: Literal["C", "S", "D", "T", "N"] = None,
                 alpha = None,
                 x_title: Literal[None, False, "X軸タイトル", "周波数 [Hz]"] = False,     # 無効化:False
                 x_title_space = -15, # 下に広げる場合はマイナス
                 x_min = None,
                 x_max = None,
                 x_major = None,
                 x_minor = None,
                 x_cross = None,  # None または空文字で X 軸の最小値
                 x_format: Literal[None, "0", "0.0", "0.00", "0.0E+00", "0%", "#,##0"]= None,
                 x_log: Literal[None, True] = None,
                 y_title: Literal[None, False, "Y軸タイトル", "ゲイン [dB]"] = False,     # 無効化:False
                 y_title_space = +0,
                 y_min = None,
                 y_max = None,
                 y_major = None,
                 y_minor = None,
                 y_cross = None,  # None または空文字で Y 軸の最小値
                 y_format: Literal[None, "0", "0.0", "0.00", "0.0E+00", "0%", "#,##0"] = None,
                 y_log: Literal[None, True] = None,
                 y2_title: Literal[None, False, "副軸タイトル"] = False,
                 y2_min = None,
                 y2_max = None,
                 y2_major = None,
                 y2_minor = None,
                 y2_format: Literal[None, "0", "0.0", "0.00", "0.0E+00", "0%", "#,##0"] = None,
                 y2_log: Literal[None, True] = None,
                 frame_color: Literal[None, False, 0] = None,    # 枠なし:False, 黒枠:0
                 legend: Literal[False, None, "right", "bw+fb+tb", "TR+bw+fb", "TC+bw+fb", "TL+bw+fb", "BL+bw+fb", "BC+bw+fb", "BR+bw+fb", "TR", "TL", ""] = False,      # 無効化:False
                 legend_font_size = None,
                 legend_width_inc = 0,
                 legend_height_inc = 0,
                 legend_right_space = 0,
                 legent_top_space = 0,
                 transparent_bg = None,
                 chart_type: Literal[None, "bar"] = None, 
                 x_bold_line = None,
                 y_bold_line = None,
                 plot_area_space: Literal["relative", "absolute",                                # 従来方式 
                                          "unified_relative", "unified_absolute"] = "relative",  # ModifyChart準拠方式
                 width_inc = 0,
                 height_inc = 0,
                 y2_title_space = 0,
                 auto_color: bool = False,           # 自動でカラーを割り当てる場合はTrue
                 trend_color_black: bool = False,    # Trueで近似曲線を黒、Falseで系列と同色
                 show_series = None,                 # 系列ごとの表示を限定
                 timeout: float | None = None,       # 秒; None は時間制限なし
                 fast_mode: bool = False,            # 画面更新とイベントを一時停止
                 right_space = 0,                    # unified_absolute時の右余白の追加量(pt)
                 ):
    r"""
    C:\Users\*****\AppData\Local\Programs\Python\Python31*\Lib\site-packages\exceltools
    
    series_list = [{"name": "系列1", "color": RGB(68,114,196), "style": "line+marker", "marker": "C", 
    "size": 5, "weight": 1.5, "smooth": True, "alpha": None, "axis": "primary" or "y2", "XValues":None, 
    "Values":None, "sheet":None, "chart_type": None, "trendline": None, "trendline_name":None, 
    "trendline_color":None, "trendline_weight":None, "trendline_style":None, "trendline_option": None, 
    "legend":None, "data_label":None}]
    
    color = RGB(), "blue", "orange", "green", "yellow", "purple", "red", "teal", "gray", "cyan", "magenta", "lightblue", "yellow-green", "navy"

    trendline = 1, 2, 3~6, "exp", "log", "pow", "mov"
    
    trendline_option = "eq", "r2"
    """
    
    # 協調的タイムアウト: COM呼び出し自体は強制中断しない。
    if timeout is not None:
        timeout = float(timeout)
        if not math.isfinite(timeout) or timeout <= 0:
            raise ValueError("timeout must be positive and finite")

    start_time = time.monotonic()

    def check_timeout(stage=""):
        if timeout is not None:
            elapsed = time.monotonic() - start_time
            if elapsed >= timeout:
                raise TimeoutError(
                    f"ScatterChart timed out ({elapsed:.2f} sec): {stage}"
                )

    with _fast_chart_mode(ws, fast_mode):
        p = PRESET.get(preset, PRESET["std"]) or {}
        
        # 注意) series_listの系列数をデータ範囲以下にしないと例外発生となる
        # list / dict はミュータブルのため、デフォルト引数は None
        if series_list is None:
            # series_list = [{"color":"blue"}]
            series_list = []
        else:
            series_list = [cfg.copy() for cfg in series_list]
     
        COLOR_NAME_TO_RGB = {
                        "blue": RGB(68,114,196),
                        "orange":RGB(237,125,49),  
                        "green":RGB(112,173,71),
                        "yellow":RGB(255,192,0),
                        "purple":RGB(112,48,160),
                        "red":RGB(192,0,0),
                        "teal":RGB(0,128,128),
                        "gray":RGB(165,165,165),            
                        "cyan": RGB(0,255,255),
                        "magenta": RGB(255,0,255),
                        "lightblue":RGB(0,176,240),
                        "yellow-green":RGB(146,208,80),
                        "navy":RGB(0,32,96),
                        }
        colors = list(COLOR_NAME_TO_RGB.values())
        
        for cfg in series_list:
            check_timeout("Series configuration")
            c = cfg.get("color")
            if isinstance(c, str):
                cfg["color"] = COLOR_NAME_TO_RGB.get(c.lower(), None)
                
        # ----------------------------------------------------------
        # 散布図のエクセルグラフを作成する
        # ----------------------------------------------------------
        # (セル範囲入力) --------------------------------------------
        check_timeout("Data range")
        start_range = start_range
        start = ws[start_range]
        # row, col が None の場合は自動で連続データ範囲を検出
        if row is None:
            row = start.end('down').row - start.row + 1
        if col is None:
            col = start.end('right').column - start.column + 1
        # (ターゲットセル計算) --------------------------------------
        target_row = start.row + row - 1
        target_col = xw.utils.col_name(start.column + col - 1)
        target_range = f"{target_col}{target_row}"
    
        # xlwings によるグラフ作成 ----------------------------------
        check_timeout("Chart creation")
        paste_range = paste_range
        chart = ws.charts.add(left=ws.range(paste_range).left+1,  # leftとtopは貼り付け位置の指定 (必須)
                            top=ws.range(paste_range).top+1,
                            width=cm_to_pt(width_cm),       # widthとheightは大きさ指定 (省略可)
                            height=cm_to_pt(height_cm)) 
        check_timeout("Chart type")
        chart.chart_type = 'xy_scatter_lines'
        check_timeout("Source data")
        chart.set_source_data(ws.range(f'{start_range}:{target_range}'))
        # ----------------------------------------------------------
    
        check_timeout("After source data")
        # グラフのチャート名 (エクセル画面左上の表示で確認できる)
        if name not in (None, ""):
            chart.name = name
    
        # Chart本体 → api[1]
        ch = chart.api[1]
        
        check_timeout("Chart title")
        # グラフタイトル
        if title in (False, ""):
            ch.HasTitle = True
            ch.ChartTitle.Text = ""
        elif title in (True, None):
            ch.HasTitle = True
            ch.ChartTitle.Text = "グラフタイトル"    
        else:
            ch.HasTitle = True
            ch.ChartTitle.Text = title
    
        check_timeout("X axis")
        # 横軸のオプション
        x_axis = ch.Axes(AxisType.xlCategory)
        if x_min == "auto":              
            x_axis.MinimumScaleIsAuto = True
        elif x_min not in (None, ""):
            x_axis.MinimumScale = x_min  # 最小値
        if x_max == "auto":               
            x_axis.MaximumScaleIsAuto = True
        elif x_max not in (None, ""):
            x_axis.MaximumScale = x_max  # 最大値
        if p.get("x_major_grid") is not None:
            x_axis.HasMajorGridlines = p.get("x_major_grid")
        if p.get("x_major_tickmark") is not None:
            x_axis.MajorTickMark = p.get("x_major_tickmark")
        if p.get("x_minor_grid") is not None:
            x_axis.HasMinorGridlines = p.get("x_minor_grid")
        if p.get("x_minor_tickmark") is not None:
            x_axis.MinorTickMark = p.get("x_minor_tickmark")
        if x_major not in (None, ""):     
            x_axis.MajorUnit = x_major   # 目盛間隔          
        if x_minor not in (None, ""):
            x_axis.MinorUnit = x_minor         
        if x_format not in (None, ""): 
            x_axis.TickLabels.NumberFormatLocal = x_format
        if x_log in (None, "") and p.get("x_log") is not None:
            x_axis.ScaleType = 1 if p.get("x_log") == True else 0
        elif x_log not in (None, ""):
            x_axis.ScaleType = 1 if x_log == True else 0
    
        # 横軸のタイトル
        if x_title in (False, ""):
            x_axis.HasTitle = False
        elif x_title in (True, None):
            x_axis.HasTitle = True
            x_axis.AxisTitle.Text = "X軸タイトル"
        else:
            x_axis.HasTitle = True
            x_axis.AxisTitle.Text = x_title
            x_title = True
    
        check_timeout("Y axis")
        # 縦軸のオプション
        y_axis = ch.Axes(AxisType.xlValue)
        if y_min == "auto":               
            y_axis.MinimumScaleIsAuto = True
        elif y_min not in (None, ""):
            y_axis.MinimumScale = y_min
        if y_max == "auto":               
            y_axis.MaximumScaleIsAuto = True
        elif y_max not in (None, ""):
            y_axis.MaximumScale = y_max
        if p.get("y_major_grid") is not None:
            y_axis.HasMajorGridlines = p.get("y_major_grid")
        if p.get("y_major_tickmark") is not None:
            y_axis.MajorTickMark = p.get("y_major_tickmark")
        if p.get("y_minor_grid") is not None:
            y_axis.HasMinorGridlines = p.get("y_minor_grid")
        if p.get("y_minor_tickmark") is not None:
            y_axis.MinorTickMark = p.get("y_minor_tickmark")
        if y_major not in (None, ""):
            y_axis.MajorUnit = y_major   # 目盛間隔
        if y_minor not in (None, ""):
            y_axis.MinorUnit = y_minor 
        if y_format not in (None, ""): 
            y_axis.TickLabels.NumberFormatLocal = y_format
        if y_log in (None, "") and p.get("y_log") is not None:
            y_axis.ScaleType = 1 if p.get("y_log") == True else 0
        elif y_log not in (None, ""):
            y_axis.ScaleType = 1 if y_log == True else 0
    
        # 縦軸のタイトル
        if y_title in (False, ""):
            y_axis.HasTitle = False
        elif y_title in (True, None):
            y_axis.HasTitle = True
            y_axis.AxisTitle.Text = "Y軸タイトル"
        else:
            y_axis.HasTitle = True
            y_axis.AxisTitle.Text = y_title
            y_title = True
            
        if chart_type not in (None,""):
            if chart_type == "bar":
                chart_type = "column_clustered"
            chart.chart_type = chart_type
        
        check_timeout("Series setup")
        # 系列の設定 -----------------------------------------------------------------------------
        use_secondary = False
        NS = ch.SeriesCollection().Count
        if len(series_list) > NS:
            print(f"series_listの設定数が系列数を超えています: {len(series_list)} > {NS}")
        # print("系列数:", NS)
        for i in range(1, NS + 1):
            check_timeout(f"Series {i}/{NS}")
            if i <= len(series_list):
                cfg = series_list[i - 1]
            else:
                cfg = {}
            try:
                series = ch.SeriesCollection(i)
            except TimeoutError:
                raise
            except Exception as e:
                print(f"系列{i}を取得できません: {e}")
                continue
                
            # 系列名
            if cfg.get("name") not in (None, ""):
                series.Name = cfg["name"]
                
            # XValues / Values
            if cfg.get("XValues") not in (None, ""):
                try:
                    wsx = cfg.get("sheet",ws)
                    if isinstance(wsx, str):
                        wsx = ws.parent.sheets[wsx]
                    series.XValues = wsx.range(cfg["XValues"]).api
                except TimeoutError:
                    raise
                except Exception:
                    print(f"系列{i}: wsの設定または範囲指定に問題")
            if cfg.get("Values") not in (None, ""):
                try:
                    wsy = cfg.get("sheet",ws)
                    if isinstance(wsy, str):
                        wsy = ws.parent.sheets[wsy]
                    series.Values  = wsy.range(cfg["Values"]).api
                except TimeoutError:
                    raise
                except Exception:
                    print(f"系列{i}: wsの設定または範囲指定に問題")
            
            try:
                if cfg.get("chart_type") == "bar":
                    series.ChartType = constants.xlColumnClustered
    
                # 色
                color = cfg.get("color")
                if color is None and auto_color is True:
                    color = colors[(i - 1) % len(colors)]
                
                if color not in (None, ""):
                    try:
                        series.Format.Line.ForeColor.RGB = color    # 線の色
                        series.MarkerForegroundColor = color        # マーカー枠線の色
                        series.MarkerBackgroundColor = color        # マーカー内部の色
                    except:
                        # hasattr(series.Format, "Fill")
                        series.Format.Fill.ForeColor.RGB = color
                 
                # スムーズ
                if cfg.get("smooth") not in (None, ""):
                    smooth_i = cfg["smooth"]
                elif smooth not in (None, ""):
                    smooth_i = smooth
                else:
                    smooth_i = p.get("smooth",True)
                if smooth_i not in (None, ""):
                    try:
                        series.Smooth = bool(smooth_i)
                    except:
                        pass
            
                # スタイル(線とマーカー)
                if cfg.get("style") not in (None, ""):
                    style_i = cfg["style"]
                elif style not in (None, ""):
                    style_i = style
                else:
                    style_i = p.get("style") or None
                             
                if style_i is None:
                    pass 
                elif "marker" in style_i:
                    if cfg.get("marker") not in (None, ""):
                        marker_i = cfg["marker"]
                    elif marker not in (None, ""):
                        marker_i = marker
                    elif p.get("marker") not in (None, ""):
                        marker_i = p["marker"]
                    else:
                        marker_i = None
                    series.MarkerStyle = marker_map.get(marker_i, constants.xlMarkerStyleCircle)  # マーカー:〇
                    series.MarkerSize = cfg.get("size",p.get("markersize"))                       # マーカーサイズ
                else:
                    series.MarkerStyle = constants.xlMarkerStyleNone
                
                if style_i is None:
                    pass
                elif "line" in style_i:
                    series.Format.Line.Visible = True
                    series.Format.Line.Weight = cfg.get("weight", p.get("line_weight"))  # 線の太さ(pt)
                elif isinstance(style_i, str) and ("dash" in style_i or "--" in style_i):
                    series.Format.Line.Visible = True
                    series.Format.Line.DashStyle = 4
                elif isinstance(style_i, str) and ("chain" in style_i or "-." in style_i):
                    series.Format.Line.Visible = True
                    series.Format.Line.DashStyle = 5
                else:
                    series.Format.Line.Visible = False
                
                # 線の透明度の設定(0~1), デフォルト値は0
                if cfg.get("alpha") not in (None, ""):
                    alpha_i = cfg["alpha"]
                elif alpha not in (None, ""):
                    alpha_i = alpha
                elif p.get("alpha") not in (None, ""):
                    alpha_i = p["alpha"]
                else:
                    alpha_i = None
                if alpha_i not in (None, ""):
                    series.Format.Line.Transparency = float(alpha_i) 
                    
                axis_name = cfg.get("axis", "primary")
                if axis_name == "secondary" or axis_name == "y2":
                    series.AxisGroup = constants.xlSecondary
                    use_secondary = True
                else:
                    series.AxisGroup = constants.xlPrimary
                
                tl = cfg.get("trendline")
                if tl not in (None, ""):
                    trend = None
                    if tl == 0:
                        pass
                    elif isinstance(tl, int):
                        if tl == 1:
                            trend = series.Trendlines().Add(Type=constants.xlLinear)
                        elif 2 <= tl <= 6:
                            trend = series.Trendlines().Add(Type=constants.xlPolynomial)
                            trend.Order = tl
                    elif isinstance(tl, str):
                        tl_map = {
                            "exp": constants.xlExponential,   # 指数
                            "log": constants.xlLogarithmic,   # 対数
                            "pow": constants.xlPower,         # 累乗
                            "mov": constants.xlMovingAvg,     # 移動平均
                        }
                        ttype = tl_map.get(tl.lower())
                        if ttype is not None:
                            trend = series.Trendlines().Add(Type=ttype)
                    if trend is not None:
                        if cfg.get("trendline_name") is not None:
                            trend.Name = cfg.get("trendline_name", "Regression line")
                            
                        trend_color = cfg.get("trendline_color")
                        if trend_color is None:
                            if trend_color_black is True:
                                trend_color = RGB(0,0,0)
                            else:
                                trend_color = color if color not in (None, "") else RGB(0,0,0)
                        trend.Format.Line.ForeColor.RGB = trend_color
                        
                        trend.Format.Line.Weight = cfg.get("trendline_weight") if cfg.get("trendline_weight") is not None else 1.5
                        Dashstyle = (cfg.get("trendline_style") or "solid").lower()
                        if Dashstyle in ("dash", "--"):
                            trend.Format.Line.DashStyle = 4
                        elif Dashstyle in ("chain", "-."):
                            trend.Format.Line.DashStyle = 5
                        else:  # solid / default
                            # trend.Format.Line.DashStyle = constants.xlSolid
                            pass    
                        t_option = cfg.get("trendline_option") or ""
                        if "eq" in t_option: 
                            trend.DisplayEquation = True # 近似式を表示
                            # trend.DataLabel.Left
                            # trend.DataLabel.Top
                        if "r2" in t_option: 
                            trend.DisplayRSquared = True # 決定係数(R²)を表示
                                
                if cfg.get("legend") is False:
                    series.HasLegendKey = False
                    
                if cfg.get("data_label", False):
                    series.HasDataLabels = True
    
            except TimeoutError:
                raise
            except Exception as e:
                print(f"系列{i}の設定でエラー発生:{e}")
        
        check_timeout("Axis crossing")
        # 系列とスケールの設定後に、主軸の交点を設定する。
        for axis, crossing in ((x_axis, x_cross), (y_axis, y_cross)):
            check_timeout("Axis crossing")
            if crossing in (None, ""):
                axis.Crosses = constants.xlAxisCrossesMinimum
            else:
                axis.CrossesAt = crossing
    
        check_timeout("Title formatting")
        # フォーマットの設定 -------------------------------------------------
        try:
            # タイトルの設定
            if ch.HasTitle:
                ch.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = p.get("title_font_bold")
                ch.ChartTitle.Format.TextFrame2.TextRange.Font.Name = p.get("title_font_name")
                if title_font_color not in (None, ""):
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = title_font_color
                else:
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = p.get("title_font_color")
                if title_font_size not in (None, ""):
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = title_font_size
                else:
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = p.get("title_font_size")
        except TimeoutError:
            raise
        except Exception as e:
            print("タイトルの設定でエラー:",e)
            
        try:  
            check_timeout("Gridlines")
            # グリッド線の設定
            axes = [x_axis, y_axis]
            for ax in axes:
                check_timeout("Axis formatting")
                if ax.HasMajorGridlines:
                    ax.MajorGridlines.Format.Line.ForeColor.RGB = p.get("major_grid_color")
                    ax.MajorGridlines.Format.Line.Weight = p.get("major_grid_weight")
                if p.get("axis_line") is None:
                    pass
                elif p.get("axis_line") is True:
                    ax.Format.Line.Visible = True
                    ax.Format.Line.ForeColor.RGB = p.get("axis_line_color")
                    ax.Format.Line.Weight = p.get("axis_line_weight")
                elif p.get("axis_line") is False:
                    ax.Format.Line.Visible = False
        except TimeoutError:
            raise
        except Exception as e:
            print("グリッド線の設定でエラー:",e)
            
        try:        
            check_timeout("Secondary axis")
            # 副軸の設定
            if use_secondary == False:
                if y2_title not in (None, "", False) or p.get("y2") == True:
                    series.AxisGroup = constants.xlSecondary
                    use_secondary = True
                    if y2_title == None:
                        y2_title = True
                        
            if use_secondary:
                y2 = ch.Axes(AxisType.xlValue, constants.xlSecondary)
                axes.append(y2)
                y2_title_space += 20
                if y2_min == "auto":                
                    y2.MinimumScaleIsAuto = True
                elif y2_min not in (None, ""):
                    y2.MinimumScale = y2_min
                if y2_max == "auto":                
                    y2.MaximumScaleIsAuto = True
                elif y2_max not in (None, ""):
                    y2.MaximumScale = y2_max
                if p.get("y2_major_grid") is not None:
                    y2.HasMajorGridlines = p.get("y2_major_grid")
                if p.get("y2_major_tickmark") is not None:
                    y2.MajorTickMark = p.get("y2_major_tickmark")
                if p.get("y2_minor_grid") is not None:
                    y2.HasMinorGridlines = p.get("y2_minor_grid")
                if p.get("y2_minor_tickmark") is not None:
                    y2.MinorTickMark = p.get("y2_minor_tickmark")
                if y2_major not in (None, ""):    
                    y2.MajorUnit = y2_major 
                if y2_minor not in (None, ""):
                    y2.MinorUnit = y2_minor  
                if y2_format not in (None, ""):
                    y2.TickLabels.NumberFormatLocal = y2_format
                if y2_log not in (None, ""):
                    y2.ScaleType = 1 if y2_log == True else 0
                # y2.Crosses = constants.xlAxisCrossesMinimum # 第2横軸が第2縦軸と交わる高さを指定
                if y2_title in (False, ""):
                    y2.HasTitle = False
                elif y2_title in (True, None):
                    y2.HasTitle = True
                    y2.AxisTitle.Text = "副軸タイトル"
                else:
                    y2.HasTitle = True
                    y2.AxisTitle.Text = y2_title
                    y2_title = True
                        
        except TimeoutError:
            raise
        except Exception as e:
            print("副軸の設定でエラー:",e)
        
        try:
            check_timeout("Axis fonts")
            # 軸のフォント設定         
            for ax in axes:                
                check_timeout("Axis formatting")
                tl_font = ax.TickLabels.Font
                tl_font.Color = p.get("axis_tick_font_color")
                tl_font.Size = p.get("axis_tick_font_size")
                tl_font.Name = p.get("axis_tick_font_name")
                tl_font.Bold = p.get("axis_tick_font_bold")
                if ax.HasTitle:
                    ax_font = ax.AxisTitle.Format.TextFrame2.TextRange.Font
                    ax_font.Fill.ForeColor.RGB = p.get("axis_title_font_color")
                    ax_font.Bold = p.get("axis_title_font_bold")
                    ax_font.Size = p.get("axis_title_font_size")
                    ax_font.Name = p.get("axis_title_font_name")
        except TimeoutError:
            raise
        except Exception as e:
            print("軸のフォント設定でエラー:",e)
        
        # =====================================
        # 表示系列の選択
        # =====================================
        check_timeout("Series visibility")
        if show_series is not None:
    
            series_collection = ch.FullSeriesCollection()
            ns_total = series_collection.Count
    
            selected = set(show_series)
    
            for i in range(1, ns_total + 1):
                check_timeout(f"Series visibility {i}/{ns_total}")
    
                series_collection(i).IsFiltered = (
                    i not in selected
                )   
    
        try:                    
            check_timeout("Chart area")
            # chart_area/plot_area のオブジェクト取得
            chart_area = ch.ChartArea
            plot_area = ch.PlotArea
            
            # 外枠の設定
            if frame_color is False:  # False:枠なし、0:黒枠
                chart_area.Border.LineStyle = 0    # 枠なし
            elif frame_color not in (None, True, ""):
                chart_area.Format.Line.ForeColor.RGB = frame_color
                chart_area.Format.Line.Weight = p.get("frame_weight")
            else:
                chart_area.Format.Line.ForeColor.RGB = p.get("frame_color")  # 薄いグレー
                chart_area.Format.Line.Weight = p.get("frame_weight")        # 枠線の太さ(pt)
            
            # プロットエリアの枠設定
            if p.get("plot_area_frame") is not None:
                plot_area.Format.Line.Visible = p.get("plot_area_frame")
                if p.get("plot_area_frame") is True:
                    plot_area.Format.Line.ForeColor.RGB = p.get("plot_area_frame_color")
                    plot_area.Format.Line.Weight = p.get("plot_area_frame_weight")
    
            # 背景の透明化設定
            if transparent_bg is True:
                chart_area.Format.Fill.Visible = False
                plot_area.Format.Fill.Visible = False
            elif transparent_bg is False:
                chart_area.Format.Fill.Visible = True
                plot_area.Format.Fill.Visible = True
                chart_area.Format.Fill.ForeColor.RGB = RGB(255,255,255)
                plot_area.Format.Fill.ForeColor.RGB = RGB(255,255,255)
                
            # ラインの強調
            if x_bold_line is not None:
                emphasize_line(x_axis,x_bold_line)
            if y_bold_line is not None:
                emphasize_line(y_axis,y_bold_line)
        except TimeoutError:
            raise
        except Exception as e:
            print("チャートエリア、プロットエリアの設定でエラー:",e)
            
        try: 
            check_timeout("Plot area")
            # 軸タイトルの余白に None が指定された場合は既定値の 0 を使う。
            if x_title_space is None:
                x_title_space = 0
            if y_title_space is None:
                y_title_space = 0
            
            # 凡例を一度無効にする(例外あり)
            if isinstance(legend, str) and "right" in legend:
                ch.HasLegend = True
                if legend_font_size not in (None, ""):
                    ch.Legend.Format.TextFrame2.TextRange.Font.Size = legend_font_size
            else:
                ch.HasLegend = False
            
            if plot_area_space in ("unified_absolute", "unified_abs", "unified_relative", "unified_rel"):
                # プロットエリアの調整（新規作成時のタイトル指定から判定）
                if x_title not in (False, ""):
                    x_title_space += 10
                if y_title not in (False, ""):
                    y_title_space += 10
                if use_secondary and y2_title not in (False, ""):
                    y2_title_space += 10

                if plot_area_space in ("unified_absolute", "unified_abs"):
                    def fit_inside(chart, L=0, T=0, R=0, B=0, it=6, tol=0.8):
                        ch = chart.api[1]
                        co, ca, pl = ch.Parent, ch.ChartArea, ch.PlotArea
                        pl.Position = constants.xlChartElementPositionCustom

                        tgtL = float(co.Left) + float(L)
                        tgtT = float(co.Top)  + float(T)
                        tgtR = float(co.Left) + float(co.Width)  - float(R)
                        tgtB = float(co.Top)  + float(co.Height) - float(B)

                        for _ in range(it):
                            check_timeout("Plot area fitting")
                            # 現在の Inside（シート基準）を読む
                            curL = float(ca.Left) + float(pl.InsideLeft)
                            curT = float(ca.Top)  + float(pl.InsideTop)
                            curR = curL + float(pl.InsideWidth)
                            curB = curT + float(pl.InsideHeight)

                            # --- 左（右端固定で合わせる）---
                            dL = tgtL - curL
                            if abs(dL) > tol:
                                # 右端（外形の Right）を維持するように、Left を動かし Width を逆側に補正
                                right_outer = float(pl.Left) + float(pl.Width)
                                new_left = float(pl.Left) + dL
                                new_width = max(right_outer - new_left, 10.0)
                                pl.Left, pl.Width = new_left, new_width

                                # Inside 再読込（安定させるため）
                                curL = float(ca.Left) + float(pl.InsideLeft)

                            # --- 右（Left 固定で合わせる）---
                            curR = float(ca.Left) + float(pl.InsideLeft) + float(pl.InsideWidth)
                            dR = tgtR - curR
                            if abs(dR) > tol:
                                # Left 外形は固定、Width だけ増減
                                pl.Width = max(float(pl.Width) + dR, 10.0)

                            # --- 上（下端固定で合わせる）---
                            curT = float(ca.Top) + float(pl.InsideTop)
                            dT = tgtT - curT
                            if abs(dT) > tol:
                                bottom_outer = float(pl.Top) + float(pl.Height)
                                new_top = float(pl.Top) + dT
                                new_height = max(bottom_outer - new_top, 10.0)
                                pl.Top, pl.Height = new_top, new_height

                            # --- 下（Top 固定で合わせる）---
                            curB = float(ca.Top) + float(pl.InsideTop) + float(pl.InsideHeight)
                            dB = tgtB - curB
                            if abs(dB) > tol:
                                pl.Height = max(float(pl.Height) + dB, 10.0)

                    fit_inside(
                        chart,
                        L=y_title_space + 42,
                        T=title_space + 35,
                        R=y2_title_space + right_space + 20,
                        B=x_title_space + 40,
                    )
                else:  # unified_relative / unified_rel
                    left = plot_area.InsideLeft + y_title_space
                    top = plot_area.InsideTop + title_space
                    width = plot_area.InsideWidth - y_title_space + width_inc - y2_title_space
                    height = plot_area.InsideHeight - title_space - x_title_space + height_inc

                    plot_area.InsideLeft = left
                    plot_area.InsideTop = top
                    plot_area.InsideWidth = width
                    plot_area.InsideHeight = height

            else:  # 従来方式（absolute / relative）
                # プロットエリアの調整
                if x_title == True:
                    x_title_space +=10     
                if y_title == True:
                    y_title_space +=10
                if y2_title == True:
                    y2_title_space +=10
    
                if plot_area_space in ("absolute","abs"):
                    plot_area.InsideLeft   = chart_area.Left + y_title_space
                    plot_area.InsideTop    = chart_area.Top + title_space
                    plot_area.InsideWidth  = chart_area.Width - y_title_space + width_inc - y2_title_space
                    plot_area.InsideHeight = chart_area.Height - title_space - x_title_space + height_inc
                else:  # relative / dafault
                    plot_area.InsideLeft   = plot_area.InsideLeft + y_title_space
                    plot_area.InsideTop    = plot_area.InsideTop + title_space
                    plot_area.InsideWidth  = plot_area.InsideWidth - y_title_space + width_inc - y2_title_space
                    plot_area.InsideHeight = plot_area.InsideHeight - title_space - x_title_space + height_inc
            
            check_timeout("Legend")
            # 凡例設定
            if  legend in (None, ""):
                pass
            elif legend is False:
                ch.HasLegend = False
            else:
                ch.HasLegend = True
                if p.get("legend_font_name") is not None:
                    ch.Legend.Format.TextFrame2.TextRange.Font.Name = p.get("legend_font_name")
                elif p.get("legend_font_size") is not None:
                    ch.Legend.Format.TextFrame2.TextRange.Font.Size = p.get("legend_font_size")
                if legend_font_size not in (None, ""):
                    ch.Legend.Format.TextFrame2.TextRange.Font.Size = legend_font_size
                if legend_width_inc!=0:
                    ch.Legend.Width  += legend_width_inc
                if legend_height_inc!=0:
                    ch.Legend.Height += legend_height_inc
                if legend is True:
                    pass
                else:
                    if "T" in legend:   # 大文字のTを含む場合
                        ch.Legend.Top = plot_area.InsideTop + legent_top_space
                    elif "B" in legend: # 大文字のBを含む場合
                        ch.Legend.Top = plot_area.InsideTop + plot_area.InsideHeight - ch.Legend.Height - legent_top_space
                    if "R" in legend:   # 大文字のRを含む場合
                        ch.Legend.Left = plot_area.InsideLeft + plot_area.InsideWidth - ch.Legend.Width - legend_right_space
                    elif "L" in legend: # 大文字のLを含む場合
                        ch.Legend.Left = plot_area.InsideLeft + legend_right_space
                    elif "C" in legend: # 大文字のCを含む場合
                        ch.Legend.Left = plot_area.InsideLeft + (plot_area.InsideWidth - ch.Legend.Width)/2
                    if "bw" in legend: # background white
                        ch.Legend.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
                        ch.Legend.Format.Fill.Visible = True
                    if "fb" in legend: # frame black
                        ch.Legend.Format.Line.ForeColor.RGB = RGB(0, 0, 0)
                        ch.Legend.Format.Line.Weight = 0.75
                        ch.Legend.Format.Line.Visible = True
                    if "tb" in legend: # text black
                        ch.Legend.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        except TimeoutError:
            raise
        except Exception as e:
            print("凡例 もしくは プロットエリアの調整でエラー:",e)
               
        check_timeout("Finalizing")
        return chart
