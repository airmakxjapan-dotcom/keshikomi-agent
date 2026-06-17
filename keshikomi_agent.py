"""
消し込みAIエージェント — 竹中工務店 大阪IRプロジェクト
=======================================================
ヒアリングシート（2025-04-23）回答に基づく本実装

■ 照合キー優先順位（確定）
  1. 整理科目  2. 細目  3. 名称下段  4. 名称上段
  5. 適用（摘要）  6. 単位  7. 見積原価単価  8. 数量
  ※ 連番はズレるため照合には使わない（参考表示のみ）

■ セル着色ルール（確定）
  グレー  (#D9D9D9) : 契約済み — 完全一致で消し込み完了
  黄色    (#FFFF00) : 分割発注済み — 一項目を複数社に分割した発注済み分
  オレンジ (#FFA500) : 分割未発注  — 分割後の未発注残り数量
  赤      (#FF0000) : 不一致アラート — 金額・数量が見積原価と一致しない

■ PoC推奨スコープ
  整理科目 080-70（ガラス手摺）— 複数社分割発注の典型例
"""

import pandas as pd
import numpy as np
from difflib import SequenceMatcher
import re
import os
import warnings
from datetime import datetime
from itertools import combinations
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import copy

warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════
# 設定・定数
# ══════════════════════════════════════════════

# セル着色（ヒアリングシート確定仕様）
FILL_GREY   = PatternFill("solid", fgColor="D9D9D9")  # 契約済み
FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")  # 分割発注済み
FILL_ORANGE = PatternFill("solid", fgColor="FFA500")  # 分割未発注
FILL_RED    = PatternFill("solid", fgColor="FF9999")  # 不一致アラート
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")  # 未照合

# 照合結果ステータス
STATUS_MATCHED   = "消し込み済み"      # グレー
STATUS_SPLIT_ORD = "分割発注済み"      # 黄色
STATUS_SPLIT_REM = "分割未発注残り"    # オレンジ
STATUS_ALERT     = "不一致アラート"    # 赤
STATUS_UNMATCH   = "未消し込み"        # 白（そのまま）

STATUS_TO_FILL = {
    STATUS_MATCHED:   FILL_GREY,
    STATUS_SPLIT_ORD: FILL_YELLOW,
    STATUS_SPLIT_REM: FILL_ORANGE,
    STATUS_ALERT:     FILL_RED,
    STATUS_UNMATCH:   FILL_WHITE,
}


# ══════════════════════════════════════════════
# Phase 1: データ整備
# ══════════════════════════════════════════════

def normalize_text(s):
    """全角→半角、空白除去、記号正規化"""
    if pd.isna(s) or s is None:
        return ""
    s = str(s).strip()
    # 全角英数→半角
    s = s.translate(str.maketrans(
        "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ"
        "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ"
        "０１２３４５６７８９",
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
    ))
    # 空白・改行除去
    s = re.sub(r"[\s\u3000]+", "", s)
    return s


def normalize_unit(u):
    """単位表記の正規化"""
    if pd.isna(u) or u is None:
        return ""
    u = str(u).strip()
    unit_map = {
        "ｍ２": "m2", "ｍ３": "m3", "ｍ": "m",
        "㎡": "m2", "㎥": "m3",
        "M2": "m2", "M3": "m3",
        "Ｍ２": "m2", "Ｍ３": "m3",
        "ヶ所": "カ所", "ヵ所": "カ所", "か所": "カ所",
    }
    return unit_map.get(u, normalize_text(u))


def normalize_code(c):
    """整理科目コードの正規化（OをOに統一、先頭0除去など）"""
    if pd.isna(c) or c is None:
        return ""
    c = str(c).strip()
    c = c.replace("Ｏ", "0").replace("O", "0")  # アルファベットO→数字0
    try:
        return str(int(float(c)))
    except:
        return c


def load_mitsumori_sheet(filepath, sheet_name):
    """
    作業所_２ファイルの1シートを読み込む
    列構成: 連番, 整理科目, 細目, 名称上段, 名称下段, 摘要1, 摘要2,
            単位, 見積原価数量, 見積原価単価, 見積原価金額, JV予算数量, ...
    """
    df = pd.read_excel(filepath, sheet_name=sheet_name, header=0)
    df = df.rename(columns={
        "Unnamed: 0": "row_no",
        "連番": "連番",
        "整理科目": "整理科目CD",
        "細目": "細目CD",
        "名称上段": "名称上段",
        "名称下段": "名称下段",
        "摘要１": "適用1",
        "摘要２": "適用2",
        "単位": "単位",
        "見積原価数量": "見積数量",
        "見積原価単価": "見積単価",
        "見積原価金額": "見積金額",
        "JV予算数量": "JV数量",
        "JV予算単価": "JV単価",
        "JV予算金額": "JV金額",
        "棟": "棟",
        "材工": "材工",
        "事前科目名称": "事前科目名称",
        "1次明細見積名称": "1次明細見積名称",
    })
    df["シート"] = sheet_name
    # 名称: 名称下段優先（ヒアリング確認済み）
    df["名称"] = df.get("名称下段", pd.Series(dtype=str)).fillna(
                 df.get("名称上段", pd.Series(dtype=str)))
    # 正規化キー
    df["_名称下段_n"] = df.get("名称下段", pd.Series(dtype=str)).apply(normalize_text)
    df["_名称上段_n"] = df.get("名称上段", pd.Series(dtype=str)).apply(normalize_text)
    df["_適用_n"]    = (df.get("適用1", pd.Series(dtype=str)).fillna("") + \
                        df.get("適用2", pd.Series(dtype=str)).fillna("")).apply(normalize_text)
    df["_単位_n"]    = df.get("単位", pd.Series(dtype=str)).apply(normalize_unit)
    df["_整理科目_n"] = df.get("整理科目CD", pd.Series(dtype=str)).apply(normalize_code)
    df["_細目_n"]    = df.get("細目CD", pd.Series(dtype=str)).apply(normalize_code)
    df["見積数量"]   = pd.to_numeric(df.get("見積数量"), errors="coerce")
    df["見積単価"]   = pd.to_numeric(df.get("見積単価"), errors="coerce")
    df["見積金額"]   = pd.to_numeric(df.get("見積金額"), errors="coerce")
    # 有効行のみ（名称あり、金額あり）
    df = df[df["名称"].notna() & (df["名称"].astype(str).str.strip() != "")].copy()
    df = df[df["見積金額"].notna() & (df["見積金額"] != 0)].copy()
    df = df.reset_index(drop=True)
    df["見積ID"]      = range(1, len(df) + 1)
    df["消し込み状態"] = STATUS_UNMATCH
    df["照合ルール"]  = ""
    df["照合先"]     = ""
    df["照合信頼度"]  = np.nan
    df["アラート"]    = ""
    return df


def load_all_mitsumori(filepath):
    """全シートを読み込んで結合"""
    xl = pd.ExcelFile(filepath)
    skip = {"貼付用フォーム"}
    frames = []
    for s in xl.sheet_names:
        if s not in skip:
            try:
                df = load_mitsumori_sheet(filepath, s)
                frames.append(df)
            except Exception as e:
                print(f"  シート {s} 読み込みエラー: {e}")
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def load_chyoutatsu(filepath, sheet_name=None):
    """
    調達部_２＆４ファイルの読み込み
    列構成: 連番, 整理科目, 細目, 名称, 適用, 単位, 見積原価金額,
            取極め金額, 未取極め金額, 協力会社名, ...
    """
    xl = pd.ExcelFile(filepath)
    target = sheet_name or xl.sheet_names[0]
    df = pd.read_excel(filepath, sheet_name=target, header=None)

    # ヘッダー行を自動検出（"連番"または"整理科目"が含まれる行）
    header_row = 0
    for i, row in df.iterrows():
        if any("連番" in str(v) or "整理科目" in str(v) or "名称" in str(v)
               for v in row if pd.notna(v)):
            header_row = i
            break
    df = pd.read_excel(filepath, sheet_name=target, header=header_row)
    df = df.dropna(how="all")

    # 列名を推測して正規化
    col_map = {}
    for col in df.columns:
        cn = str(col).strip()
        if re.search(r"連番", cn): col_map[col] = "連番"
        elif re.search(r"整理科目", cn): col_map[col] = "整理科目CD"
        elif re.search(r"細目", cn): col_map[col] = "細目CD"
        elif re.search(r"名称.*下段|下段.*名称", cn): col_map[col] = "名称下段"
        elif re.search(r"名称.*上段|上段.*名称", cn): col_map[col] = "名称上段"
        elif re.search(r"^名称$|品名|item", cn, re.I): col_map[col] = "名称"
        elif re.search(r"摘要[１1]|適用[１1]", cn): col_map[col] = "適用1"
        elif re.search(r"摘要[２2]|適用[２2]", cn): col_map[col] = "適用2"
        elif re.search(r"摘要|適用|仕様", cn): col_map[col] = "適用1"
        elif re.search(r"単位", cn): col_map[col] = "単位"
        elif re.search(r"取極め金額|発注金額|契約金額", cn): col_map[col] = "取極め金額"
        elif re.search(r"未取極め|未発注|残金額", cn): col_map[col] = "未取極め金額"
        elif re.search(r"見積.*金額|原価.*金額", cn): col_map[col] = "見積金額"
        elif re.search(r"数量", cn): col_map[col] = "発注数量"
        elif re.search(r"単価", cn): col_map[col] = "発注単価"
        elif re.search(r"協力会社|発注先|業者", cn): col_map[col] = "協力会社"
    df = df.rename(columns=col_map)

    # 名称統合
    if "名称" not in df.columns:
        if "名称下段" in df.columns:
            df["名称"] = df["名称下段"].fillna(df.get("名称上段", ""))
        elif "名称上段" in df.columns:
            df["名称"] = df["名称上段"]
        else:
            df["名称"] = ""

    # 正規化キー
    df["_名称下段_n"] = df.get("名称下段", df["名称"]).apply(normalize_text)
    df["_名称上段_n"] = df.get("名称上段", pd.Series("", index=df.index)).apply(normalize_text)
    df["_適用_n"]    = (df.get("適用1", pd.Series("", index=df.index)).fillna("") +
                        df.get("適用2", pd.Series("", index=df.index)).fillna("")).apply(normalize_text)
    df["_単位_n"]    = df.get("単位", pd.Series("", index=df.index)).apply(normalize_unit)
    df["_整理科目_n"] = df.get("整理科目CD", pd.Series("", index=df.index)).apply(normalize_code)
    df["_細目_n"]    = df.get("細目CD", pd.Series("", index=df.index)).apply(normalize_code)
    df["取極め金額"]  = pd.to_numeric(df.get("取極め金額"), errors="coerce")
    df["未取極め金額"]= pd.to_numeric(df.get("未取極め金額"), errors="coerce")
    df["発注数量"]   = pd.to_numeric(df.get("発注数量"), errors="coerce")
    df["発注単価"]   = pd.to_numeric(df.get("発注単価"), errors="coerce")

    df = df[df["名称"].notna() & (df["名称"].astype(str).str.strip() != "")].copy()
    df = df.reset_index(drop=True)
    df["調達ID"]      = range(1, len(df) + 1)
    df["消し込み状態"] = STATUS_UNMATCH
    return df


# ══════════════════════════════════════════════
# Phase 2 & 3: 照合エンジン
# ══════════════════════════════════════════════

def match_score(m_row, c_row):
    """
    照合スコアを計算（ヒアリング確定の優先順位に基づく）
    Returns: (score 0〜100, matched_keys list)
    """
    score = 0
    matched = []

    # 1. 整理科目（必須）
    if m_row["_整理科目_n"] and c_row["_整理科目_n"]:
        if m_row["_整理科目_n"] == c_row["_整理科目_n"]:
            score += 30; matched.append("整理科目")
        else:
            return 0, []  # 整理科目不一致は照合不可

    # 2. 細目
    if m_row["_細目_n"] and c_row["_細目_n"]:
        if m_row["_細目_n"] == c_row["_細目_n"]:
            score += 15; matched.append("細目")

    # 3. 名称下段（最重要）
    if m_row["_名称下段_n"] and c_row["_名称下段_n"]:
        if m_row["_名称下段_n"] == c_row["_名称下段_n"]:
            score += 25; matched.append("名称下段")
        else:
            sim = SequenceMatcher(None, m_row["_名称下段_n"], c_row["_名称下段_n"]).ratio()
            if sim >= 0.85:
                score += int(25 * sim); matched.append(f"名称下段(類似{sim:.0%})")

    # 4. 名称上段
    if m_row["_名称上段_n"] and c_row["_名称上段_n"]:
        if m_row["_名称上段_n"] == c_row["_名称上段_n"]:
            score += 5; matched.append("名称上段")

    # 5. 適用
    if m_row["_適用_n"] and c_row["_適用_n"]:
        if m_row["_適用_n"] == c_row["_適用_n"]:
            score += 10; matched.append("適用")
        else:
            sim = SequenceMatcher(None, m_row["_適用_n"], c_row["_適用_n"]).ratio()
            if sim >= 0.8:
                score += int(10 * sim); matched.append(f"適用(類似{sim:.0%})")

    # 6. 単位
    if m_row["_単位_n"] and c_row["_単位_n"]:
        if m_row["_単位_n"] == c_row["_単位_n"]:
            score += 5; matched.append("単位")

    # 7. 見積原価単価（単価一致）
    m_price = m_row.get("見積単価")
    c_price = c_row.get("発注単価")
    if pd.notna(m_price) and pd.notna(c_price) and m_price > 0:
        if abs(m_price - c_price) / m_price < 0.001:
            score += 5; matched.append("単価")

    # 8. 数量
    m_qty = m_row.get("見積数量")
    c_qty = c_row.get("発注数量")
    if pd.notna(m_qty) and pd.notna(c_qty) and m_qty > 0:
        if abs(m_qty - c_qty) / m_qty < 0.001:
            score += 5; matched.append("数量一致")
        elif c_qty < m_qty:
            score += 2; matched.append("数量(部分)")

    return score, matched


def run_matching(df_m, df_c, score_threshold=55):
    """
    メイン照合ロジック
    Returns: (df_m更新済み, df_c更新済み, log_list)
    """
    log = []

    # ── パス1: 完全一致（1対1） ──────────────────────────
    for ci, c_row in df_c.iterrows():
        if df_c.at[ci, "消し込み状態"] != STATUS_UNMATCH:
            continue

        best_score, best_mi, best_keys = 0, None, []
        for mi, m_row in df_m[df_m["消し込み状態"] == STATUS_UNMATCH].iterrows():
            sc, keys = match_score(m_row, c_row)
            if sc > best_score:
                best_score, best_mi, best_keys = sc, mi, keys

        if best_mi is not None and best_score >= score_threshold:
            m_qty = df_m.at[best_mi, "見積数量"]
            c_qty = c_row.get("発注数量")
            m_amt = df_m.at[best_mi, "見積金額"]
            c_amt = c_row.get("取極め金額")

            # 数量・金額チェック（アラート判定）
            alert = ""
            if pd.notna(m_qty) and pd.notna(c_qty):
                if abs(m_qty - c_qty) / max(m_qty, 0.001) > 0.001:
                    if c_qty < m_qty * 0.99:
                        alert = f"数量不足({c_qty}/{m_qty})"
                    else:
                        alert = f"数量超過({c_qty}/{m_qty})"
            if pd.notna(m_amt) and pd.notna(c_amt):
                if abs(m_amt - c_amt) / max(m_amt, 1) > 0.01:
                    alert += f" 金額差異({c_amt:,.0f}/{m_amt:,.0f})"

            status = STATUS_ALERT if alert else STATUS_MATCHED

            df_m.at[best_mi, "消し込み状態"] = status
            df_m.at[best_mi, "照合ルール"]  = "完全一致"
            df_m.at[best_mi, "照合先"]      = str(c_row.get("調達ID", ci+1))
            df_m.at[best_mi, "照合信頼度"]  = round(best_score / 100, 2)
            df_m.at[best_mi, "アラート"]    = alert
            df_c.at[ci, "消し込み状態"] = STATUS_MATCHED
            log.append({
                "ルール": "完全一致",
                "見積ID": df_m.at[best_mi, "見積ID"],
                "調達ID": c_row.get("調達ID", ci+1),
                "スコア": best_score,
                "一致キー": " / ".join(best_keys),
                "アラート": alert,
            })

    # ── パス2: 分割合算照合（複数調達行 → 1見積行） ────────
    unmatched_m = df_m[df_m["消し込み状態"] == STATUS_UNMATCH].copy()
    unmatched_c = df_c[df_c["消し込み状態"] == STATUS_UNMATCH].copy()

    for mi, m_row in unmatched_m.iterrows():
        m_amt = m_row.get("見積金額")
        if pd.isna(m_amt) or m_amt == 0:
            continue

        # 同じ整理科目・名称の調達行を候補に
        candidates = unmatched_c[
            (unmatched_c["_整理科目_n"] == m_row["_整理科目_n"]) &
            (unmatched_c["_名称下段_n"] == m_row["_名称下段_n"])
        ]
        if len(candidates) < 2:
            continue

        cands = candidates.head(10)  # 最大10行で組み合わせ試行
        c_amts = cands["取極め金額"].fillna(0).tolist()
        c_ids  = cands["調達ID"].tolist()
        c_idxs = cands.index.tolist()

        matched_combo = None
        for r in range(2, min(8, len(c_amts)+1)):
            for combo in combinations(range(len(c_amts)), r):
                total = sum(c_amts[i] for i in combo)
                if abs(total - m_amt) / max(m_amt, 1) < 0.01:
                    matched_combo = combo
                    break
            if matched_combo:
                break

        if matched_combo:
            matched_c_ids   = [c_ids[i] for i in matched_combo]
            matched_c_idxs  = [c_idxs[i] for i in matched_combo]

            df_m.at[mi, "消し込み状態"] = STATUS_MATCHED
            df_m.at[mi, "照合ルール"]  = f"分割合算({len(matched_combo)}社)"
            df_m.at[mi, "照合先"]      = "+".join(map(str, matched_c_ids))
            df_m.at[mi, "照合信頼度"]  = 0.90
            for cidx in matched_c_idxs:
                df_c.at[cidx, "消し込み状態"] = STATUS_MATCHED
                unmatched_c = unmatched_c[unmatched_c.index != cidx]
            log.append({
                "ルール": f"分割合算({len(matched_combo)}社)",
                "見積ID": m_row["見積ID"],
                "調達ID": "+".join(map(str, matched_c_ids)),
                "スコア": 90,
                "一致キー": "整理科目・名称・金額合計",
                "アラート": "",
            })

    # ── パス3: 部分発注（分割未発注残りの検出） ─────────────
    # 見積数量 > 発注済み合計数量 → オレンジ
    unmatched_m2 = df_m[df_m["消し込み状態"] == STATUS_UNMATCH].copy()
    for mi, m_row in unmatched_m2.iterrows():
        # 同じ整理科目・名称で既に一部消し込みがあるか確認
        same_name = df_m[
            (df_m["_整理科目_n"] == m_row["_整理科目_n"]) &
            (df_m["_名称下段_n"] == m_row["_名称下段_n"]) &
            (df_m.index != mi) &
            (df_m["消し込み状態"].isin([STATUS_MATCHED, STATUS_SPLIT_ORD]))
        ]
        if len(same_name) > 0:
            df_m.at[mi, "消し込み状態"] = STATUS_SPLIT_REM
            df_m.at[mi, "照合ルール"]  = "分割未発注残り"
            log.append({
                "ルール": "分割未発注残り",
                "見積ID": m_row["見積ID"],
                "調達ID": "",
                "スコア": 0,
                "一致キー": "同名称で一部消し込み済み",
                "アラート": "要人確認",
            })

    return df_m, df_c, log


# ══════════════════════════════════════════════
# Phase 4: Excel出力（色付け書き戻し）
# ══════════════════════════════════════════════

def write_output_excel(df_m, df_c, log, output_path):
    """
    消し込み結果をExcelに書き出す
    - 作業所_２形式の消し込み済みシート（色付け）
    - 調達部データシート
    - 照合ログシート
    - サマリーシート
    """
    wb = Workbook()
    wb.remove(wb.active)

    font_jp = Font(name="ヒラギノ角ゴ Pro W3")
    thin    = Side(style="thin", color="CCCCCC")
    border  = Border(left=thin, right=thin, top=thin, bottom=thin)

    def hdr(ws, row, cols, bg="2E4057"):
        for c in range(1, cols+1):
            cell = ws.cell(row=row, column=c)
            cell.font   = Font(name="ヒラギノ角ゴ Pro W3", bold=True, color="FFFFFF")
            cell.fill   = PatternFill("solid", fgColor=bg)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # ── Sheet 1: 消し込み結果（作業所_２形式） ──────────────
    ws = wb.create_sheet("消し込み結果")
    cols_m = ["見積ID","シート","整理科目CD","細目CD","名称","適用1","単位",
              "見積数量","見積単価","見積金額","消し込み状態","照合ルール","照合先","照合信頼度","アラート"]
    hdr(ws, 1, len(cols_m))
    headers_m = ["見積ID","シート","整理科目","細目","名称（下段）","適用",
                 "単位","見積数量","見積単価","見積金額（円）",
                 "消し込み状態","照合ルール","照合先","信頼度","アラート"]
    for ci, h in enumerate(headers_m, 1):
        ws.cell(row=1, column=ci, value=h)

    widths_m = [7,7,9,7,28,24,7,9,10,13,14,14,12,7,22]
    for ci, w in enumerate(widths_m, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    for ri, row in df_m[cols_m].iterrows():
        excel_row = ri + 2
        status = row["消し込み状態"]
        fill   = STATUS_TO_FILL.get(status, FILL_WHITE)
        for ci, col in enumerate(cols_m, 1):
            val = row[col]
            if isinstance(val, float) and np.isnan(val):
                val = None
            cell = ws.cell(row=excel_row, column=ci, value=val)
            cell.fill   = fill
            cell.font   = Font(name="ヒラギノ角ゴ Pro W3", size=9)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    ws.freeze_panes = "A2"

    # ── Sheet 2: 照合ログ ────────────────────────────────
    ws2 = wb.create_sheet("照合ログ")
    log_cols = ["ルール","見積ID","調達ID","スコア","一致キー","アラート"]
    hdr(ws2, 1, len(log_cols))
    for ci, h in enumerate(log_cols, 1):
        ws2.cell(row=1, column=ci, value=h)
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 14
    ws2.column_dimensions["D"].width = 8
    ws2.column_dimensions["E"].width = 40
    ws2.column_dimensions["F"].width = 30

    rule_fills = {
        "完全一致": PatternFill("solid", fgColor="E8F5E9"),
        "分割合算": PatternFill("solid", fgColor="FFF9C4"),
        "分割未発注残り": PatternFill("solid", fgColor="FFE0B2"),
    }
    for ri, lg in enumerate(log, 2):
        rule = lg.get("ルール", "")
        fill = next((v for k, v in rule_fills.items() if k in rule),
                    PatternFill("solid", fgColor="FFFFFF"))
        for ci, col in enumerate(log_cols, 1):
            cell = ws2.cell(row=ri, column=ci, value=lg.get(col, ""))
            cell.fill   = fill
            cell.font   = Font(name="ヒラギノ角ゴ Pro W3", size=9)
            cell.border = border
    ws2.freeze_panes = "A2"

    # ── Sheet 3: サマリー ────────────────────────────────
    ws3 = wb.create_sheet("サマリー", 0)
    ws3.column_dimensions["A"].width = 24
    ws3.column_dimensions["B"].width = 14
    ws3.column_dimensions["C"].width = 18
    ws3.column_dimensions["D"].width = 40

    ts = datetime.now().strftime("%Y/%m/%d %H:%M")
    ws3.merge_cells("A1:D1")
    ws3["A1"] = f"消し込みAIエージェント 照合結果サマリー　{ts}"
    ws3["A1"].font = Font(name="ヒラギノ角ゴ Pro W3", bold=True, size=14, color="2E4057")
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 32

    total   = len(df_m)
    matched = (df_m["消し込み状態"] == STATUS_MATCHED).sum()
    split_o = (df_m["消し込み状態"] == STATUS_SPLIT_ORD).sum()
    split_r = (df_m["消し込み状態"] == STATUS_SPLIT_REM).sum()
    alert   = (df_m["消し込み状態"] == STATUS_ALERT).sum()
    unmatch = (df_m["消し込み状態"] == STATUS_UNMATCH).sum()
    t_amt   = df_m["見積金額"].sum()
    m_amt   = df_m[df_m["消し込み状態"].isin([STATUS_MATCHED, STATUS_SPLIT_ORD])]["見積金額"].sum()

    summary_data = [
        ("", "件数", "金額（円）", "備考"),
        ("見積総件数",        total,    f"{t_amt:,.0f}", ""),
        ("消し込み済み（グレー）",  matched,  f"{m_amt:,.0f}", "完全一致"),
        ("分割発注済み（黄色）",   split_o,  "—",            "要人確認"),
        ("分割未発注残り（橙）",   split_r,  "—",            "要人確認"),
        ("不一致アラート（赤）",   alert,    "—",            "金額・数量差異"),
        ("未消し込み（白）",       unmatch,  "—",            "未照合"),
        ("消し込み率（件数）",     f"{matched/total*100:.1f}%" if total else "0%", "—", ""),
        ("消し込み率（金額）",     f"{m_amt/t_amt*100:.1f}%" if t_amt else "0%", "—", ""),
    ]

    for ri, row_data in enumerate(summary_data, 3):
        for ci, val in enumerate(row_data, 1):
            cell = ws3.cell(row=ri, column=ci, value=val)
            cell.font   = Font(name="ヒラギノ角ゴ Pro W3", size=10,
                               bold=(ri == 3))
            cell.border = border
            cell.alignment = Alignment(vertical="center")
        # 行ごとの色
        fills_row = {
            4: FILL_GREY, 5: FILL_YELLOW, 6: FILL_ORANGE,
            7: FILL_RED,
        }
        if ri in fills_row:
            for ci in range(1, 5):
                ws3.cell(row=ri, column=ci).fill = fills_row[ri]

    wb.save(output_path)
    return output_path


# ══════════════════════════════════════════════
# メインエントリーポイント
# ══════════════════════════════════════════════

def run(mitsumori_path, chyoutatsu_path, output_dir=".", target_sheets=None, score_threshold=55):
    """
    Args:
        mitsumori_path   : 作業所_２ファイル（xlsm）
        chyoutatsu_path  : 調達部_２＆４ファイル（xlsx）
        output_dir       : 出力先ディレクトリ
        target_sheets    : 絞り込むシート名リスト（None=全シート）
        score_threshold  : 照合採用スコア下限（0〜100）
    """
    print("=" * 60)
    print("消し込みAIエージェント — 竹中工務店 大阪IRプロジェクト")
    print("=" * 60)

    # 見積データ読み込み
    print("\n[1/4] 見積データ読み込み中...")
    if target_sheets:
        xl = pd.ExcelFile(mitsumori_path)
        frames = []
        for s in target_sheets:
            if s in xl.sheet_names:
                frames.append(load_mitsumori_sheet(mitsumori_path, s))
        df_m = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    else:
        df_m = load_all_mitsumori(mitsumori_path)
    print(f"  → {len(df_m):,} 行")

    # 調達データ読み込み
    print("\n[2/4] 調達データ読み込み中...")
    df_c = load_chyoutatsu(chyoutatsu_path)
    print(f"  → {len(df_c):,} 行")

    # 照合実行
    print("\n[3/4] 照合実行中...")
    df_m, df_c, log = run_matching(df_m, df_c, score_threshold)

    total   = len(df_m)
    matched = (df_m["消し込み状態"] == STATUS_MATCHED).sum()
    alerts  = (df_m["消し込み状態"] == STATUS_ALERT).sum()
    print(f"  完全一致: {matched} 件")
    print(f"  アラート: {alerts} 件")
    print(f"  未消し込み: {(df_m['消し込み状態']==STATUS_UNMATCH).sum()} 件")

    # Excel出力
    print("\n[4/4] Excel出力中...")
    os.makedirs(output_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = os.path.join(output_dir, f"消し込み結果_{ts}.xlsx")
    write_output_excel(df_m, df_c, log, out)
    print(f"  → {out}")
    print("\n完了！")
    return out, df_m, df_c, log


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        out, *_ = run(sys.argv[1], sys.argv[2],
                      output_dir=sys.argv[3] if len(sys.argv) > 3 else ".",
                      target_sheets=sys.argv[4].split(",") if len(sys.argv) > 4 else None)
    else:
        print("使い方: python keshikomi_agent.py <作業所_２.xlsm> <調達部_２&４.xlsx> [出力dir] [シート名,...]")
        print("例:     python keshikomi_agent.py 作業所_２.xlsm 調達部_２.xlsx output 080")
