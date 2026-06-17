"""
デモ実行スクリプト
ヒアリングシートに基づくリアルなデモデータを生成し、
消し込みエンジンを実行してHTMLレポートを出力する
"""

import pandas as pd
import numpy as np
import json, os, sys, urllib.request
from datetime import datetime

# ── ライブラリ取得（オフライン対応）──────────────────────────────
# ダウンロード済みキャッシュを優先。なければネット取得してキャッシュ保存。
# どちらも失敗したらCDN srcタグにフォールバック。
_LIB_DIR  = os.path.join(os.path.dirname(__file__), "_libs")
_XLSX_URL  = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"
_FFLATE_URL = "https://cdn.jsdelivr.net/npm/fflate@0.8.2/umd/index.js"
_XLSX_FILE  = os.path.join(_LIB_DIR, "xlsx.full.min.js")
_FFLATE_FILE = os.path.join(_LIB_DIR, "fflate.umd.js")

def _fetch_or_cache(url, path, fallback_urls=None):
    """キャッシュがあれば読む。なければダウンロードしてキャッシュ保存。失敗はNone。"""
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return f.read()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    urls = [url] + (fallback_urls or [])
    for u in urls:
        try:
            req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                js = resp.read().decode("utf-8")
            with open(path, "w", encoding="utf-8") as f:
                f.write(js)
            print(f"  ライブラリ取得: {os.path.basename(path)} ({len(js)//1024}KB)")
            return js
        except Exception as e:
            print(f"  ライブラリ取得失敗 ({u}): {e}")
    return None

_XLSX_JS   = _fetch_or_cache(
    _XLSX_URL, _XLSX_FILE,
    fallback_urls=[
        "https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js",
        "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
    ]
)
_FFLATE_JS = _fetch_or_cache(_FFLATE_URL, _FFLATE_FILE)

def _make_script_tags():
    """インライン or CDN src タグを返す"""
    if _XLSX_JS and _FFLATE_JS:
        return f"<script>{_XLSX_JS}</script>\n<script>{_FFLATE_JS}</script>"
    # フォールバック: CDN参照
    return (f'<script src="{_XLSX_URL}"></script>\n'
            f'<script src="{_FFLATE_URL}"></script>')

sys.path.insert(0, os.path.dirname(__file__))
from keshikomi_agent import (
    normalize_text, normalize_unit, normalize_code,
    run_matching, write_output_excel,
    STATUS_MATCHED, STATUS_SPLIT_ORD, STATUS_SPLIT_REM,
    STATUS_ALERT, STATUS_UNMATCH,
)

OUTPUT_DIR = "/Users/mak/Downloads/keshikomi_agent/output"
os.makedirs(OUTPUT_DIR, exist_ok=True)


# ══════════════════════════════════════════════
# デモデータ生成（整理科目 080 ガラス手摺 を中心に）
# ══════════════════════════════════════════════

def build_demo_mitsumori():
    """作業所_２形式のデモ見積データ（整理科目080中心）"""
    rng = np.random.default_rng(42)

    # ガラス手摺の詳細品目（実際の工事明細に近い構成）
    items_080 = [
        ("080", "70", "1F~3F",      "ガラス手摺",        "スタンドオフタイプ φ50 SUS316",    "m",   42.5, 85000),
        ("080", "70", "4F~6F",      "ガラス手摺",        "スタンドオフタイプ φ50 SUS316",    "m",   38.2, 85000),
        ("080", "70", "7F~9F",      "ガラス手摺",        "スタンドオフタイプ φ50 SUS316",    "m",   35.0, 85000),
        ("080", "70", "10F~12F",    "ガラス手摺",        "スタンドオフタイプ φ50 SUS316",    "m",   32.8, 85000),
        ("080", "70", "外部テラス", "ガラス手摺",        "強化合わせガラス t16 クリア",       "m2",  28.4, 62000),
        ("080", "70", "プール周辺", "ガラス手摺",        "強化合わせガラス t16 クリア",       "m2",  15.6, 62000),
        ("080", "70", "エントランス","ガラス手摺",       "強化合わせガラス t19 Low-E",        "m2",  22.0, 78000),
        ("080", "70", "共用廊下",   "ガラス手摺",        "スタンドオフタイプ φ50 SUS316",    "m",   55.0, 85000),
        ("080", "70", "タワー棟",   "ガラス手摺取付工事","下地補強含む",                      "式",   1.0, 450000),
        ("080", "70", "シアター棟", "ガラス手摺取付工事","下地補強含む",                      "式",   1.0, 380000),
        ("080", "71", "全体",       "ガラスパネル",      "強化ガラス t10 クリア",              "m2", 180.0, 35000),
        ("080", "71", "エントランス","ガラスパネル",      "合わせガラス t8+8 クリア",          "m2",  45.0, 48000),
        ("080", "72", "共通",       "手摺支柱",          "SUS316 φ50 H=1100",                "本",  120,  28000),
        ("080", "72", "共通",       "手摺支柱",          "SUS316 φ50 H=900",                 "本",   48,  24000),
        ("080", "73", "全体",       "ガラス手摺金物",    "ポイントフィッティング φ52",        "個",  240,   8500),
        ("080", "73", "全体",       "ガラス手摺金物",    "取付ボルトセット",                  "セット", 240, 1200),
    ]
    # 追加: 仕上工事の他科目も少量追加
    items_other = [
        ("075", "01", "1F",  "石膏ボード張り",    "GB-R 12.5mm t=12.5",   "m2", 1250.0, 1800),
        ("075", "01", "2F",  "石膏ボード張り",    "GB-R 12.5mm t=12.5",   "m2",  980.0, 1800),
        ("075", "02", "全体","軽量鉄骨下地",      "LGS 65型 @303",        "m2", 2100.0, 2200),
        ("076", "01", "外壁","外壁タイル張り",    "磁器質 100×200 貼付",   "m2",  850.0, 18000),
        ("076", "01", "外壁","外壁タイル張り",    "磁器質 50×100 貼付",    "m2",  320.0, 22000),
        ("078", "01", "全体","シャッター工事",     "電動 W=4000 H=3000",   "台",   12,  380000),
        ("078", "01", "全体","シャッター工事",     "手動 W=2000 H=2200",   "台",    8,  120000),
    ]
    all_items = items_080 + items_other

    rows = []
    for i, (sci, cdi, jodan, meisho, tekiyo, tani, qty, tanka) in enumerate(all_items, 1):
        rows.append({
            "見積ID": i,
            "シート": f"0{sci}" if len(sci) == 2 else sci,
            "整理科目CD": sci,
            "細目CD": cdi,
            "名称上段": jodan,
            "名称下段": meisho,
            "名称": meisho,
            "適用1": tekiyo,
            "適用2": "",
            "単位": tani,
            "見積数量": qty,
            "見積単価": tanka,
            "見積金額": round(qty * tanka),
            "JV金額": round(qty * tanka),
            "棟": "シアター棟" if i % 3 == 0 else "タワー棟",
            "消し込み状態": STATUS_UNMATCH,
            "照合ルール": "",
            "照合先": "",
            "照合信頼度": np.nan,
            "アラート": "",
            # 正規化済みキー
            "_整理科目_n": normalize_code(sci),
            "_細目_n": normalize_code(cdi),
            "_名称下段_n": normalize_text(meisho),
            "_名称上段_n": normalize_text(jodan),
            "_適用_n": normalize_text(tekiyo),
            "_単位_n": normalize_unit(tani),
        })
    return pd.DataFrame(rows)


def build_demo_chyoutatsu(df_m):
    """
    調達部_２＆４形式のデモデータ
    ガラス手摺は複数社への分割発注が典型（ヒアリング確認済み）
    """
    rng = np.random.default_rng(123)
    rows = []
    cid = 1

    # 調達会社マスタ（ガラス手摺関連）
    vendors = {
        "ガラス手摺": ["旭硝子建材(株)", "日本板硝子(株)", "セントラル硝子(株)"],
        "ガラスパネル": ["旭硝子建材(株)", "板ガラス商事(株)"],
        "手摺支柱": ["中央ステンレス(株)", "アルコニックス(株)"],
        "ガラス手摺金物": ["ニチダイ(株)", "三和シヤッター(株)"],
        "石膏ボード張り": ["吉野石膏販売(株)", "チヨダウーテ(株)"],
        "軽量鉄骨下地": ["ニチハ(株)", "フレキシブルボード(株)"],
        "外壁タイル張り": ["INAX(LIXIL)", "東陶機器(TOTO)"],
        "シャッター工事": ["文化シヤッター(株)", "三和シヤッター(株)"],
    }

    for _, m_row in df_m.iterrows():
        name    = m_row["名称下段"]
        sci     = m_row["整理科目CD"]
        cdi     = m_row["細目CD"]
        jodan   = m_row["名称上段"]
        tekiyo  = m_row["適用1"]
        tani    = m_row["単位"]
        m_qty   = m_row["見積数量"]
        m_tanka = m_row["見積単価"]
        m_amt   = m_row["見積金額"]

        vendor_list = vendors.get(name, ["未定"])
        r = rng.random()

        if name in ["ガラス手摺", "ガラスパネル"] and m_qty > 30:
            # 複数社分割発注（ガラス手摺の典型パターン）
            n_split = min(len(vendor_list), rng.integers(2, 4))
            ratios = rng.dirichlet(np.ones(n_split))
            for k in range(n_split):
                split_qty = round(m_qty * ratios[k], 1)
                split_amt = round(split_qty * m_tanka)
                rows.append({
                    "調達ID": cid,
                    "整理科目CD": sci,
                    "細目CD": cdi,
                    "名称上段": jodan,
                    "名称下段": name,
                    "名称": name,
                    "適用1": tekiyo,
                    "適用2": "",
                    "単位": tani,
                    "発注数量": split_qty,
                    "発注単価": m_tanka,
                    "取極め金額": split_amt,
                    "未取極め金額": 0,
                    "協力会社": vendor_list[k % len(vendor_list)],
                    "消し込み状態": STATUS_UNMATCH,
                    "_整理科目_n": normalize_code(sci),
                    "_細目_n": normalize_code(cdi),
                    "_名称下段_n": normalize_text(name),
                    "_名称上段_n": normalize_text(jodan),
                    "_適用_n": normalize_text(tekiyo),
                    "_単位_n": normalize_unit(tani),
                })
                cid += 1
        elif r < 0.55:
            # 1対1完全一致
            rows.append({
                "調達ID": cid,
                "整理科目CD": sci,
                "細目CD": cdi,
                "名称上段": jodan,
                "名称下段": name,
                "名称": name,
                "適用1": tekiyo,
                "適用2": "",
                "単位": tani,
                "発注数量": m_qty,
                "発注単価": m_tanka,
                "取極め金額": m_amt,
                "未取極め金額": 0,
                "協力会社": vendor_list[0],
                "消し込み状態": STATUS_UNMATCH,
                "_整理科目_n": normalize_code(sci),
                "_細目_n": normalize_code(cdi),
                "_名称下段_n": normalize_text(name),
                "_名称上段_n": normalize_text(jodan),
                "_適用_n": normalize_text(tekiyo),
                "_単位_n": normalize_unit(tani),
            })
            cid += 1
        elif r < 0.65:
            # 金額差異あり（アラート対象）
            delta_pct = rng.choice([-0.05, 0.03, -0.08])
            c_amt = round(m_amt * (1 + delta_pct))
            rows.append({
                "調達ID": cid,
                "整理科目CD": sci,
                "細目CD": cdi,
                "名称上段": jodan,
                "名称下段": name,
                "名称": name,
                "適用1": tekiyo,
                "適用2": "",
                "単位": tani,
                "発注数量": m_qty,
                "発注単価": m_tanka,
                "取極め金額": c_amt,
                "未取極め金額": abs(m_amt - c_amt),
                "協力会社": vendor_list[0],
                "消し込み状態": STATUS_UNMATCH,
                "_整理科目_n": normalize_code(sci),
                "_細目_n": normalize_code(cdi),
                "_名称下段_n": normalize_text(name),
                "_名称上段_n": normalize_text(jodan),
                "_適用_n": normalize_text(tekiyo),
                "_単位_n": normalize_unit(tani),
            })
            cid += 1
        # else → 未発注（調達データなし）

    return pd.DataFrame(rows)


# ══════════════════════════════════════════════
# HTMLレポート生成（サイボウズデザイン準拠）
# ══════════════════════════════════════════════

def build_html_report(df_m, df_c, log, ts):
    """サイボウズ DESIGN.md 準拠のフルUI HTMLレポートを生成"""

    total   = len(df_m)
    matched = int((df_m["消し込み状態"] == STATUS_MATCHED).sum())
    split_o = int((df_m["消し込み状態"] == STATUS_SPLIT_ORD).sum())
    split_r = int((df_m["消し込み状態"] == STATUS_SPLIT_REM).sum())
    alert   = int((df_m["消し込み状態"] == STATUS_ALERT).sum())
    unmatch = int((df_m["消し込み状態"] == STATUS_UNMATCH).sum())
    t_amt   = float(df_m["見積金額"].sum())
    m_amt   = float(df_m[df_m["消し込み状態"].isin([STATUS_MATCHED])]["見積金額"].sum())
    done    = matched + split_o
    done_pct = done / total * 100 if total else 0
    amt_pct  = m_amt / t_amt * 100 if t_amt else 0

    # JSON data for JS
    m_records = []
    for _, r in df_m.iterrows():
        amt = r.get("見積金額", 0)
        m_records.append({
            "id": int(r["見積ID"]),
            "sheet": str(r.get("シート","") or ""),
            "sci": str(r.get("整理科目CD","") or ""),
            "cdi": str(r.get("細目CD","") or ""),
            "tou": str(r.get("棟","") or ""),
            "name": str(r.get("名称下段","") or r.get("名称","") or ""),
            "jodan": str(r.get("名称上段","") or ""),
            "tekiyo": str(r.get("適用1","") or ""),
            "unit": str(r.get("単位","") or ""),
            "qty": float(r["見積数量"]) if pd.notna(r.get("見積数量")) else None,
            "price": float(r["見積単価"]) if pd.notna(r.get("見積単価")) else None,
            "amt": float(amt) if pd.notna(amt) else 0,
            "status": str(r["消し込み状態"]),
            "rule": str(r.get("照合ルール","") or ""),
            "target": str(r.get("照合先","") or ""),
            "conf": float(r["照合信頼度"]) if pd.notna(r.get("照合信頼度")) else None,
            "alert": str(r.get("アラート","") or ""),
        })

    log_records = [
        {"rule": l.get("ルール",""), "mid": str(l.get("見積ID","")),
         "cid": str(l.get("調達ID","")), "score": l.get("スコア",0),
         "keys": l.get("一致キー",""), "alert": l.get("アラート","")}
        for l in log
    ]

    data_json = json.dumps({"mitsumori": m_records, "log": log_records}, ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="ja"
  ondragover="event.preventDefault(); if(event.dataTransfer){{event.dataTransfer.dropEffect='copy';}}"
  ondrop="event.preventDefault(); (function(f){{if(f){{if(typeof parseExcel==='function')parseExcel(f);else window.__heldFile=f;}}}})( event.dataTransfer&&event.dataTransfer.files&&event.dataTransfer.files[0]);">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>消し込みAIエージェント — 竹中工務店</title>
{_make_script_tags()}
<style>
/* ── 竹中工務店 コーポレートデザイン ─────────────────── */
/* 実測カラー: #861c3c (深紅), #c30e1e (赤), #3e3a39 (チャコール) */
:root {{
  --tc-red:      #861c3c;
  --tc-red2:     #c30e1e;
  --tc-dark:     #3e3a39;
  --tc-text:     #3e3a39;
  --tc-muted:    #848484;
  --tc-border:   #e3e3e3;
  --tc-surface:  #f7f7f7;
  --tc-bg:       #ffffff;
  --tc-topbar-h: 68px;
}}
*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
html {{ font-size: 16px; scroll-behavior: smooth; }}
body {{
  font-family: "Yu Gothic", YuGothic, "ヒラギノ角ゴ ProN W3", "Hiragino Kaku Gothic ProN",
               メイリオ, Meiryo, "ＭＳ Ｐゴシック", sans-serif;
  font-size: 16px; font-weight: 500; line-height: 1.8;
  letter-spacing: 0.02em; color: var(--tc-text);
  background: var(--tc-bg); min-height: 100vh;
}}

/* ── レイアウト ─── */
.layout {{ display: grid; grid-template-columns: 228px 1fr;
           grid-template-rows: var(--tc-topbar-h) 1fr; min-height: 100vh; }}

/* ── トップバー ─── */
.topbar {{
  grid-column: 1/3;
  display: flex; align-items: center; justify-content: space-between;
  padding: 0 32px;
  background: var(--tc-dark);
  border-bottom: 3px solid var(--tc-red);
  position: sticky; top: 0; z-index: 100;
}}
.topbar-l {{ display: flex; align-items: center; gap: 0; }}
.topbar-mark {{
  display: flex; align-items: center; justify-content: center;
  width: 36px; height: 36px; background: var(--tc-red);
  font-size: 16px; font-weight: 700; color: #fff;
  margin-right: 14px; letter-spacing: -0.02em; flex-shrink: 0;
}}
.topbar-brand {{ font-size: 14px; font-weight: 700; color: #fff; letter-spacing: 0.04em; }}
.topbar-sep {{ color: #5a5655; margin: 0 12px; }}
.topbar-proj {{ font-size: 12px; color: #9da0a4; letter-spacing: 0.02em; }}
.topbar-r {{ display: flex; align-items: center; gap: 20px; font-size: 12px; color: #9da0a4; }}
.btn {{
  display: inline-flex; align-items: center; gap: 5px; padding: 6px 16px;
  font-family: inherit; font-size: 12px; line-height: 1.6; letter-spacing: 0.04em;
  cursor: pointer; border-radius: 1px; text-decoration: none; font-weight: 500;
}}
.btn-primary {{ background: var(--tc-red); color: #fff; border: 1px solid var(--tc-red); }}
.btn-primary:hover {{ background: #701630; border-color: #701630; }}
.btn-ghost {{ background: transparent; color: #9da0a4; border: 1px solid #5a5655; }}
.btn-ghost:hover {{ border-color: #9da0a4; color: #fff; }}

/* ── サイドナビ ─── */
.sidenav {{
  border-right: 1px solid var(--tc-border);
  padding: 24px 0;
  position: sticky; top: var(--tc-topbar-h);
  height: calc(100vh - var(--tc-topbar-h)); overflow-y: auto;
  background: #fff;
}}
.nav-label {{
  font-size: 10px; color: #b2b2b2; letter-spacing: 0.1em; text-transform: uppercase;
  padding: 4px 20px 6px; line-height: 2.0; font-weight: 700;
}}
.nav-item {{
  display: flex; align-items: center; gap: 9px; padding: 8px 20px;
  font-size: 13px; color: #565D64; cursor: pointer; line-height: 1.8;
  border-left: 3px solid transparent; transition: all 0.1s;
}}
.nav-item:hover {{ color: var(--tc-dark); background: #faf9f8; }}
.nav-item.active {{
  color: var(--tc-dark); font-weight: 700;
  border-left-color: var(--tc-red); background: #faf9f8;
}}
.nav-badge {{
  margin-left: auto; font-size: 11px; padding: 1px 7px; border-radius: 10px;
  background: #efefef; color: #848484; line-height: 1.8;
}}
.nav-badge.red {{ background: #f8e4e7; color: var(--tc-red); }}
.nav-badge.green {{ background: #e3f0e8; color: #2e6b3e; }}
.nav-divider {{ height: 1px; background: var(--tc-border); margin: 8px 20px; }}

/* ── メイン ─── */
.main {{ padding: 44px 52px; overflow-x: hidden; background: var(--tc-bg); }}
.section {{ margin-bottom: 60px; }}
.sec-title {{
  font-size: 18px; font-weight: 700; line-height: 1.8;
  display: flex; align-items: baseline; gap: 12px;
  padding-left: 14px; border-left: 3px solid var(--tc-red);
  margin-bottom: 6px;
}}
.sec-num {{ font-size: 11px; color: #b2b2b2; font-weight: 400; letter-spacing: 0.06em; }}
.sec-sub {{
  font-size: 13px; color: var(--tc-muted); line-height: 1.8; margin-bottom: 28px;
  border-bottom: 1px solid var(--tc-border); padding-bottom: 14px;
  padding-left: 14px;
}}

/* ── KPI ─── */
.kpi-grid {{
  display: grid; grid-template-columns: repeat(5,1fr); gap: 1px;
  background: var(--tc-border); border: 1px solid var(--tc-border); margin-bottom: 44px;
}}
.kpi {{ background: #fff; padding: 22px 26px; }}
.kpi-lbl {{ font-size: 11px; color: var(--tc-muted); line-height: 1.8; margin-bottom: 4px; }}
.kpi-val {{ font-size: 30px; font-weight: 700; color: var(--tc-red); line-height: 1.2; }}
.kpi-meta {{ font-size: 11px; color: var(--tc-muted); line-height: 1.8; margin-top: 4px; }}

/* ── 凡例 ─── */
.legend {{ display: flex; gap: 24px; flex-wrap: wrap; margin-bottom: 32px; align-items: center; }}
.legend-item {{ display: flex; align-items: center; gap: 8px; font-size: 13px; line-height: 1.8; }}
.legend-dot {{ width: 14px; height: 14px; border-radius: 1px; border: 1px solid #ddd; flex-shrink: 0; }}

/* ── 進捗バー ─── */
.progress-row {{ display: flex; align-items: center; gap: 20px; margin-bottom: 16px; }}
.progress-lbl {{ flex: 0 0 150px; font-size: 13px; line-height: 1.8; }}
.progress-lbl small {{ color: var(--tc-muted); font-size: 11px; }}
.progress-wrap {{ flex: 1; height: 4px; background: #efefef; overflow: hidden; }}
.progress-fill {{ height: 100%; background: var(--tc-red); transition: width 0.4s ease; }}
.progress-pct {{ flex: 0 0 48px; font-size: 13px; font-weight: 700; text-align: right; color: var(--tc-red); }}

/* ── タブ ─── */
.tabs {{ display: flex; border-bottom: 1px solid var(--tc-border); margin-bottom: 28px; gap: 0; }}
.tab-btn {{
  display: flex; align-items: center; gap: 6px; padding: 10px 20px;
  font-family: inherit; font-size: 13px; line-height: 1.8; letter-spacing: 0.02em;
  color: var(--tc-muted); background: transparent; border: none;
  border-bottom: 2px solid transparent; cursor: pointer; margin-bottom: -1px;
  font-weight: 500;
}}
.tab-btn:hover {{ color: var(--tc-dark); }}
.tab-btn.active {{ color: var(--tc-dark); font-weight: 700; border-bottom-color: var(--tc-red); }}
.tab-badge {{
  font-size: 11px; padding: 1px 6px; border-radius: 10px;
  background: #efefef; color: #848484; line-height: 1.8; font-weight: 400;
}}
.tab-badge.red {{ background: #f8e4e7; color: var(--tc-red); }}
.tab-panel {{ display: none; }}
.tab-panel.active {{ display: block; }}

/* ── フィルターバー ─── */
.filter-bar {{ display: flex; align-items: center; gap: 10px; margin-bottom: 16px; flex-wrap: wrap; }}
.filter-input {{
  height: 32px; padding: 0 10px; font-family: inherit; font-size: 13px;
  line-height: 1.6; letter-spacing: 0.02em;
  color: var(--tc-dark); border: 1px solid var(--tc-border); border-radius: 1px;
  outline: none; width: 220px;
}}
.filter-input:focus {{ border-color: var(--tc-red); }}
.filter-sel {{
  height: 32px; padding: 0 10px; font-family: inherit; font-size: 13px;
  letter-spacing: 0.02em; color: var(--tc-dark); border: 1px solid var(--tc-border);
  border-radius: 1px; background: #fff; cursor: pointer; outline: none;
}}
.filter-sel:focus {{ border-color: var(--tc-red); }}
.filter-count {{ font-size: 12px; color: var(--tc-muted); margin-left: auto; }}

/* ── テーブル ─── */
.tbl-wrap {{ overflow-x: auto; border: 1px solid var(--tc-border); }}
/* ── 協力会社サマリー ── */
.vendor-summary-wrap {{
  overflow-x: auto; -webkit-overflow-scrolling: touch;
  border: 1px solid var(--tc-border); border-radius: 2px;
  margin-bottom: 14px;
}}
.vendor-summary-label {{
  font-size: 11px; font-weight: 700; color: var(--tc-muted);
  letter-spacing: 0.06em; padding: 7px 12px 4px;
  background: #faf9f8; border-bottom: 1px solid var(--tc-border);
  white-space: nowrap;
}}
.vendor-summary-table {{
  border-collapse: collapse; font-size: 12px;
  white-space: nowrap; min-width: 100%;
}}
.vendor-summary-table th {{
  background: #f5f4f3; padding: 7px 18px;
  font-weight: 700; color: var(--tc-dark);
  border-right: 1px solid var(--tc-border);
  text-align: center; font-size: 12px;
}}
.vendor-summary-table th:last-child {{ border-right: none; }}
.vendor-summary-table td {{
  padding: 7px 18px; text-align: center;
  border-right: 1px solid var(--tc-border); background: #fff;
  vertical-align: middle;
}}
.vendor-summary-table td:last-child {{ border-right: none; }}
.vs-qty {{ font-size: 14px; font-weight: 700; color: var(--tc-dark); }}
.vs-rows {{ font-size: 11px; color: var(--tc-muted); margin-top: 1px; }}
table {{ width: 100%; border-collapse: collapse; font-size: 12px; line-height: 1.8; }}
thead th {{
  background: #faf9f8; color: var(--tc-muted); font-size: 11px; font-weight: 700;
  letter-spacing: 0.06em; padding: 10px 13px;
  text-align: left; border-bottom: 2px solid var(--tc-border); white-space: nowrap;
}}
thead th.r {{ text-align: right; }}
tbody td {{
  padding: 8px 13px; border-bottom: 1px solid #f0f0f0;
  vertical-align: middle; color: var(--tc-dark);
}}
tbody td.r {{ text-align: right; font-variant-numeric: tabular-nums; }}
tbody td.muted {{ color: #b2b2b2; font-size: 11px; }}
tbody tr:last-child td {{ border-bottom: none; }}
tbody tr:hover td {{ background: #faf9f8; }}
.tbl-name {{ max-width: 180px; }}
.tbl-amt {{ font-weight: 700; }}
.tekiyo-toggle {{
  display: inline-block; margin-left: 5px; padding: 1px 5px;
  font-size: 10px; color: #2563eb; background: #eff6ff;
  border: 1px solid #bfdbfe; border-radius: 3px; cursor: pointer;
  white-space: nowrap; vertical-align: middle; user-select: none;
}}
.tekiyo-toggle:hover {{ background: #dbeafe; }}

/* ── セルステータス色 ─── */
tr.s-matched td  {{ background: #f5f4f3; }}
tr.s-yellow  td  {{ background: #fffde7; }}
tr.s-orange  td  {{ background: #fff3e0; }}
tr.s-red     td  {{ background: #fdf0f2; }}
tr.s-matched:hover td {{ background: #ede9e8; }}
tr.s-yellow:hover  td {{ background: #fff9c4; }}
tr.s-orange:hover  td {{ background: #ffe0b2; }}
tr.s-red:hover     td {{ background: #f8d7db; }}

/* ── バッジ ─── */
.badge {{ display: inline-block; padding: 2px 8px; font-size: 11px; line-height: 1.8;
          border-radius: 1px; white-space: nowrap; font-weight: 700; }}
.b-matched {{ background: #eeece9; color: #3e3a39; }}
.b-yellow  {{ background: #fff9c4; color: #795548; }}
.b-orange  {{ background: #ffe0b2; color: #bf5000; }}
.b-alert   {{ background: #f8d7db; color: var(--tc-red); }}
.b-unmatch {{ background: #f0f0f0; color: #b2b2b2; }}
.b-rule-exact  {{ background: #e3f0e8; color: #2e6b3e; }}
.b-rule-split  {{ background: #fff9c4; color: #795548; }}
.b-rule-remain {{ background: #ffe0b2; color: #bf5000; }}
.b-rule-fuzzy  {{ background: #e8f0f8; color: #1a4a7a; }}

/* ── フェーズグリッド ─── */
.phase-grid {{
  display: grid; grid-template-columns: repeat(3,1fr); gap: 1px;
  background: var(--tc-border); border: 1px solid var(--tc-border);
}}
.phase-card {{ background: #fff; padding: 22px 26px; }}
.phase-state {{ font-size: 10px; font-weight: 700; letter-spacing: 0.06em;
                line-height: 1.8; margin-bottom: 4px; text-transform: uppercase; }}
.phase-state.done   {{ color: #2e6b3e; }}
.phase-state.next   {{ color: var(--tc-red); }}
.phase-state.future {{ color: #b2b2b2; }}
.phase-ttl {{ font-size: 14px; font-weight: 700; color: var(--tc-dark); line-height: 1.8; }}
.phase-desc {{ font-size: 12px; color: var(--tc-muted); line-height: 1.8; margin-top: 6px; }}

/* ── 仕様テーブル ─── */
.spec-table {{
  width: 100%; border-collapse: collapse; font-size: 13px; line-height: 1.8;
  border: 1px solid var(--tc-border); margin-bottom: 32px;
}}
.spec-table th {{
  background: #faf9f8; padding: 10px 16px; text-align: left;
  font-weight: 700; font-size: 12px; border-bottom: 1px solid var(--tc-border);
  white-space: nowrap; width: 200px; color: var(--tc-dark);
}}
.spec-table td {{ padding: 10px 16px; border-bottom: 1px solid #f0f0f0; }}
.spec-table tr:last-child td, .spec-table tr:last-child th {{ border-bottom: none; }}
.required {{
  display: inline-block; font-size: 10px; font-weight: 700; color: var(--tc-red2);
  background: #fce4e7; padding: 1px 5px; border-radius: 1px; margin-right: 4px;
}}

/* ── AI 消し込みセクション ───────────────────────────── */
.stepper {{
  display: flex; align-items: center; gap: 0; margin-bottom: 36px;
}}
.step {{
  display: flex; align-items: center; gap: 8px; flex: 1;
  padding: 12px 0; opacity: 0.4; transition: opacity 0.2s;
  cursor: default; user-select: none;
}}
.step.active, .step.done {{ opacity: 1; }}
.step-num {{
  width: 26px; height: 26px; border-radius: 50%;
  border: 2px solid var(--tc-border); background: #fff;
  display: flex; align-items: center; justify-content: center;
  font-size: 12px; font-weight: 700; color: var(--tc-muted); flex-shrink: 0;
  transition: all 0.2s;
}}
.step.active .step-num {{ border-color: var(--tc-red); color: var(--tc-red); }}
.step.done   .step-num {{ border-color: var(--tc-red); background: var(--tc-red); color: #fff; }}
.step-lbl {{
  font-size: 12px; font-weight: 700; color: var(--tc-muted); white-space: nowrap;
}}
.step.active .step-lbl {{ color: var(--tc-dark); }}
.step.done   .step-lbl {{ color: var(--tc-red); }}
.step-line {{ flex: 0 0 40px; height: 1px; background: var(--tc-border); }}
.step-line.done {{ background: var(--tc-red); }}

.ai-panel {{ border: 1px solid var(--tc-border); padding: 28px 32px; margin-bottom: 0; }}
.ai-panel-title {{
  font-size: 13px; font-weight: 700; color: var(--tc-muted); letter-spacing: 0.06em;
  text-transform: uppercase; margin-bottom: 20px; padding-bottom: 12px;
  border-bottom: 1px solid var(--tc-border);
}}
.ai-sel-row {{
  display: flex; align-items: flex-end; gap: 16px; flex-wrap: wrap; margin-bottom: 20px;
}}
.ai-sel-group {{ display: flex; flex-direction: column; gap: 5px; }}
.ai-sel-group label {{
  font-size: 11px; font-weight: 700; color: var(--tc-muted); letter-spacing: 0.06em;
  text-transform: uppercase;
}}
.ai-sel-group select {{
  height: 34px; padding: 0 10px; font-family: inherit; font-size: 13px;
  color: var(--tc-dark); border: 1px solid var(--tc-border); border-radius: 1px;
  background: #fff; cursor: pointer; outline: none; min-width: 160px;
}}
.ai-sel-group select:focus {{ border-color: var(--tc-red); }}
.ai-sel-group select:disabled {{ background: var(--tc-surface); color: var(--tc-muted); cursor: default; }}

.ai-target-info {{
  display: flex; align-items: center; gap: 24px; flex-wrap: wrap;
  padding: 12px 16px; background: var(--tc-surface); margin-bottom: 20px;
  font-size: 13px;
}}
.ai-target-stat {{ display: flex; flex-direction: column; gap: 2px; }}
.ai-target-stat .stat-lbl {{ font-size: 10px; color: var(--tc-muted); font-weight: 700;
  letter-spacing: 0.06em; text-transform: uppercase; }}
.ai-target-stat .stat-val {{ font-size: 18px; font-weight: 700; color: var(--tc-red); }}

.ai-actions {{
  display: flex; align-items: center; gap: 12px; justify-content: flex-end;
  padding-top: 24px; border-top: 1px solid var(--tc-border); margin-top: 24px;
}}
#scroll-to-next-btn {{
  position: fixed;
  right: 18px;
  top: 50%;
  transform: translateY(-50%);
  z-index: 900;
  width: 44px;
  height: 44px;
  border-radius: 50%;
  background: var(--tc-red);
  color: #fff;
  border: none;
  box-shadow: 0 3px 10px rgba(0,0,0,0.22);
  cursor: pointer;
  font-size: 20px;
  display: flex;
  align-items: center;
  justify-content: center;
  opacity: 0;
  pointer-events: none;
  transition: opacity 0.25s, transform 0.25s, background 0.15s;
}}
#scroll-to-next-btn.visible {{
  opacity: 1;
  pointer-events: auto;
}}
#scroll-to-next-btn:hover {{
  background: #b52020;
  transform: translateY(-50%) scale(1.08);
}}
#scroll-to-next-btn:active {{
  transform: translateY(-50%) scale(0.96);
}}
.ai-drop-zone {{
  border: 1px dashed var(--tc-border); padding: 36px 24px; text-align: center;
  cursor: pointer; transition: border-color 0.15s, background 0.15s; margin-bottom: 0;
}}
.ai-drop-zone:hover, .ai-drop-zone.dragover {{
  border-color: var(--tc-red); background: #fdf6f7;
}}
.ai-drop-zone.loaded {{ border-color: #2e6b3e; background: #f3faf5; }}
.ai-loaded-tag {{
  display: inline-flex; align-items: center; gap: 8px; padding: 6px 14px;
  background: #e3f0e8; color: #2e6b3e; font-size: 13px; font-weight: 700;
  border-radius: 1px; margin-bottom: 12px;
}}
.match-result-grid {{ margin-top: 0; overflow-x: auto; -webkit-overflow-scrolling: touch; border: 1px solid var(--tc-border); }}
.match-result-table {{ min-width: 900px; width: 100%; border-collapse: collapse; font-size: 12px; }}
.match-result-table th {{
  background: #faf9f8; font-size: 11px; font-weight: 700; color: var(--tc-muted);
  letter-spacing: 0.05em; padding: 8px 10px; white-space: nowrap;
  border-bottom: 2px solid var(--tc-border); text-align: left; position: sticky; top: 0;
}}
.match-result-table th.r, .match-result-table td.r {{ text-align: right; }}
.match-result-table td {{
  padding: 7px 10px; border-bottom: 1px solid #f0f0f0; vertical-align: middle;
  white-space: nowrap; max-width: 220px; overflow: hidden; text-overflow: ellipsis;
}}
.match-result-table tr.s-matched td {{ background: #f5f4f3; }}
.match-result-table tr.s-yellow  td {{ background: #fffde7; }}
.match-result-table tr.s-orange  td {{ background: #fff3e0; }}
.match-result-table tr.s-red     td {{ background: #fdf0f2; }}
.match-result-table td.name-cell {{ max-width: 200px; }}
.match-result-table td.cand-cell {{ max-width: 200px; color: #555; font-size: 11px; }}
.match-result-row.s-matched {{ background: #f5f4f3; }}
.match-result-row.s-yellow  {{ background: #fffde7; }}
.match-result-row.s-orange  {{ background: #fff3e0; }}
.match-result-row.s-red     {{ background: #fdf0f2; }}

.agg-grid {{
  display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 1px;
  background: var(--tc-border); border: 1px solid var(--tc-border); margin-bottom: 24px;
}}
.agg-card {{ background: #fff; padding: 20px 24px; }}
.agg-lbl {{ font-size: 11px; color: var(--tc-muted); font-weight: 700;
  letter-spacing: 0.06em; text-transform: uppercase; margin-bottom: 4px; }}
.agg-val {{ font-size: 24px; font-weight: 700; color: var(--tc-dark); line-height: 1.2; }}
.agg-val.ok  {{ color: #2e6b3e; }}
.agg-val.warn{{ color: #bf5000; }}
.agg-val.err {{ color: var(--tc-red); }}
.agg-note {{ font-size: 12px; color: var(--tc-muted); margin-top: 4px; }}

::-webkit-scrollbar {{ width: 4px; height: 4px; }}
::-webkit-scrollbar-track {{ background: #f7f7f7; }}
::-webkit-scrollbar-thumb {{ background: #d1d1d1; border-radius: 2px; }}
::-webkit-scrollbar-thumb:hover {{ background: var(--tc-red); }}

/* ── 空状態オーバーレイ ─────────────────────────────── */
#empty-overlay {{
  position: fixed; inset: 0; z-index: 9999;
  background: var(--tc-dark);
  display: flex; flex-direction: column;
  align-items: center; justify-content: center;
  gap: 0;
}}
#empty-overlay.hidden {{ display: none; }}

/* ランディング上部: ロゴエリア */
.landing-header {{
  text-align: center; margin-bottom: 40px;
}}
.landing-logo {{
  display: inline-flex; align-items: center; gap: 14px; margin-bottom: 12px;
}}
.landing-mark {{
  width: 48px; height: 48px; background: var(--tc-red);
  display: flex; align-items: center; justify-content: center;
  font-size: 20px; font-weight: 700; color: #fff; letter-spacing: -0.02em;
  flex-shrink: 0;
}}
.landing-brand {{
  font-size: 22px; font-weight: 700; color: #fff; letter-spacing: 0.06em;
}}
.landing-tagline {{
  font-size: 12px; color: #9da0a4; letter-spacing: 0.12em;
  text-transform: uppercase;
}}

/* カード */
.empty-card {{
  width: 520px;
  background: #fff;
  border-top: 4px solid var(--tc-red);
  padding: 44px 48px 40px;
  text-align: center;
}}
.empty-title {{
  font-size: 16px; font-weight: 700; color: var(--tc-dark); line-height: 1.8; margin-bottom: 4px;
}}
.empty-sub {{
  font-size: 13px; color: var(--tc-muted); line-height: 1.8; margin-bottom: 32px;
}}

/* ドロップゾーン */
#drop-zone {{
  border: 1px dashed #d1d1d1;
  padding: 40px 24px;
  cursor: pointer;
  transition: border-color 0.15s, background 0.15s;
}}
#drop-zone:hover, #drop-zone.dragover {{
  border-color: var(--tc-red);
  background: #fdf6f7;
}}
#drop-zone.dragover .dz-icon {{ color: var(--tc-red); }}
.dz-icon {{
  font-size: 28px; line-height: 1; color: #d1d1d1; margin-bottom: 12px;
  transition: color 0.15s;
}}
.dz-main {{
  font-size: 14px; font-weight: 700; color: var(--tc-dark); line-height: 1.8;
}}
.dz-sub {{
  font-size: 12px; color: #b2b2b2; line-height: 1.8;
}}
.dz-btn {{
  display: inline-block; margin-top: 18px; padding: 7px 22px;
  border: 1px solid var(--tc-border); border-radius: 1px;
  font-family: inherit; font-size: 13px; color: #565D64; background: #fff;
  cursor: pointer; transition: border-color 0.12s, color 0.12s;
  font-weight: 500;
}}
.dz-btn:hover {{ border-color: var(--tc-red); color: var(--tc-red); }}
#dz-file-input {{ display: none; }}
#drop-error {{
  margin-top: 14px; font-size: 12px; color: var(--tc-red2); display: none;
}}
.empty-note {{
  font-size: 11px; color: #b2b2b2; line-height: 1.8; margin-top: 24px;
  border-top: 1px solid #f0f0f0; padding-top: 14px;
}}

/* データ投入後の状態遷移 */
#app-layout {{ display: none; }}
#app-layout.visible {{ display: grid; }}

/* ── 読み込み進捗オーバーレイ ──────────────────────── */
#loading-overlay {{
  position: fixed; inset: 0; z-index: 10000;
  background: rgba(62,58,57,0.92);
  display: none; align-items: center; justify-content: center;
}}
#loading-overlay.show {{ display: flex; }}
.loading-card {{
  background: #fff; padding: 52px 60px; text-align: center;
  border-top: 4px solid var(--tc-red); width: 460px;
}}
.loading-logo {{ display: flex; align-items: center; justify-content: center; gap: 12px; margin-bottom: 28px; }}
.loading-mark {{ width: 36px; height: 36px; background: var(--tc-red);
  display: flex; align-items: center; justify-content: center;
  font-size: 15px; font-weight: 700; color: #fff; }}
.loading-brand {{ font-size: 14px; font-weight: 700; color: var(--tc-dark); letter-spacing: 0.06em; }}
.loading-file {{ font-size: 12px; color: var(--tc-muted); margin-bottom: 24px;
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 340px; margin: 0 auto 24px; }}
.loading-pct-num {{ font-size: 48px; font-weight: 700; color: var(--tc-red); line-height: 1; margin-bottom: 16px; }}
.loading-bar-wrap {{ height: 3px; background: #efefef; margin-bottom: 14px; }}
.loading-bar-fill {{ height: 100%; background: var(--tc-red); width: 0%; transition: width 0.25s ease; }}
.loading-status {{ font-size: 12px; color: var(--tc-muted); letter-spacing: 0.04em; }}
</style>
</head>
<body>

<!-- ── 読み込み進捗オーバーレイ ─────────────────────── -->
<div id="loading-overlay">
  <div class="loading-card">
    <div class="loading-logo">
      <div class="loading-mark">竹</div>
      <span class="loading-brand">TAKENAKA</span>
    </div>
    <div class="loading-file" id="loading-file">—</div>
    <div class="loading-pct-num" id="loading-pct">0%</div>
    <div class="loading-bar-wrap">
      <div class="loading-bar-fill" id="loading-bar"></div>
    </div>
    <div class="loading-status" id="loading-status">読み込み中...</div>
  </div>
</div>

<!-- ── デフォルト空状態オーバーレイ ─────────────────── -->
<div id="empty-overlay">
  <div class="landing-header">
    <div class="landing-logo">
      <div class="landing-mark">竹</div>
      <span class="landing-brand">TAKENAKA</span>
    </div>
    <div class="landing-tagline">Keshikomi AI Agent &nbsp;/&nbsp; 原価対比消込管理</div>
  </div>
  <div class="empty-card">
    <div class="empty-title">照合するデータを読み込んでください</div>
    <div class="empty-sub">大阪IRプロジェクト &nbsp;/&nbsp; 仕上工事</div>

    <div id="drop-zone">
      <div class="dz-icon">↓</div>
      <div class="dz-main">原価対比消込 Excel をここにドロップ</div>
      <div class="dz-sub">.xlsx / .xlsm ファイルに対応</div>
      <div id="drop-error" style="margin-top:12px;font-size:12px;color:var(--tc-red2);display:none"></div>
    </div>

    <label class="dz-btn" style="display:inline-block;margin-top:18px;cursor:pointer">
      または ファイルを選択
      <input id="dz-file-input" type="file" accept=".xlsx,.xlsm,.xls" style="display:none">
    </label>

    <div class="empty-note">
      対応ファイル: 作業所_２原価対比消込.xlsm または Python エージェント出力の 消し込み結果_*.xlsx
    </div>
  </div>
</div>

<!-- ── アプリ本体（データ投入後に表示） ─────────────── -->
<div id="app-layout" class="layout">

<!-- トップバー -->
<header class="topbar">
  <div class="topbar-l">
    <div class="topbar-mark">竹</div>
    <span class="topbar-brand">消し込みAIエージェント</span>
    <span class="topbar-sep">|</span>
    <span class="topbar-proj">竹中工務店 大阪IRプロジェクト 仕上工事</span>
  </div>
  <div class="topbar-r">
    <span id="ts-label">{ts}</span>
    <button class="btn btn-ghost" onclick="exportXLSX()" id="btn-export" style="display:none">消し込みされた元データを出力</button>
    <button class="btn btn-primary">再照合</button>
  </div>
</header>

<!-- サイドナビ -->
<nav class="sidenav">
  <div class="nav-label">概要</div>
  <div class="nav-item active" onclick="nav(this,'s-summary')">▦ サマリー</div>
  <div class="nav-item" onclick="nav(this,'s-ai')">▶ AI 消し込み実行</div>
  <div class="nav-item" onclick="nav(this,'s-legend')">◈ 凡例・仕様</div>
  <div class="nav-item" onclick="nav(this,'s-progress')">▷ 進捗</div>
  <div class="nav-divider"></div>
  <div class="nav-label">照合データ</div>
  <div class="nav-item" onclick="nav(this,'s-detail')">
    ✓ 消し込み済み <span class="nav-badge green" id="nb-matched">—</span>
  </div>
  <div class="nav-item" onclick="nav(this,'s-detail'); switchTab('tab-alert', document.querySelector('[data-tab=tab-alert]'))">
    ! アラート <span class="nav-badge red" id="nb-alert">—</span>
  </div>
  <div class="nav-item" onclick="nav(this,'s-detail'); switchTab('tab-unmatch', document.querySelector('[data-tab=tab-unmatch]'))">
    − 未消し込み <span class="nav-badge red" id="nb-unmatch">—</span>
  </div>
  <div class="nav-item" onclick="nav(this,'s-log')">≡ 照合ログ</div>
  <div class="nav-divider"></div>
  <div class="nav-label">システム</div>
  <div class="nav-item" onclick="nav(this,'s-spec')">⊞ 照合仕様</div>
  <div class="nav-item" onclick="nav(this,'s-phases')">◎ フェーズ計画</div>
</nav>

<!-- メイン -->
<main class="main">

<!-- ①サマリー -->
<section class="section" id="s-summary">
  <h2 class="sec-title">サマリー <span class="sec-num">01</span></h2>
  <p class="sec-sub">見積明細（作業所_２）× 調達部発注データ（調達部_２＆４）の照合結果</p>
  <div class="kpi-grid">
    <div class="kpi">
      <div class="kpi-lbl">見積総件数</div>
      <div class="kpi-val" id="kv-total">—</div>
      <div class="kpi-meta">整理科目 080中心</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">消し込み済み（グレー）</div>
      <div class="kpi-val" id="kv-matched">—</div>
      <div class="kpi-meta" id="km-matched">完全一致</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">分割発注済み（黄）+ 未発注残り（橙）</div>
      <div class="kpi-val" id="kv-split">—</div>
      <div class="kpi-meta">要人確認</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">不一致アラート（赤）</div>
      <div class="kpi-val" id="kv-alert">—</div>
      <div class="kpi-meta">金額・数量差異</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">消し込み率（件数）</div>
      <div class="kpi-val" id="kv-pct">—<span style="font-size:16px;font-weight:400">%</span></div>
      <div class="kpi-meta" id="km-amt">—</div>
    </div>
  </div>
</section>

<!-- AI 消し込み実行 -->
<section class="section" id="s-ai">
  <h2 class="sec-title">AI 消し込み実行 <span class="sec-num">—</span></h2>
  <p class="sec-sub">未消し込み項目を選択し、調達部データと照合して消し込みを実行します</p>

  <!-- ステッパー -->
  <div class="stepper">
    <div class="step active" id="ai-step-1">
      <div class="step-num">1</div>
      <div class="step-lbl">対象選択</div>
    </div>
    <div class="step-line" id="ai-line-1"></div>
    <div class="step" id="ai-step-2">
      <div class="step-num">2</div>
      <div class="step-lbl">調達データ</div>
    </div>
    <div class="step-line" id="ai-line-2"></div>
    <div class="step" id="ai-step-3">
      <div class="step-num">3</div>
      <div class="step-lbl">照合実行</div>
    </div>
    <div class="step-line" id="ai-line-3"></div>
    <div class="step" id="ai-step-4">
      <div class="step-num">4</div>
      <div class="step-lbl">集計確認</div>
    </div>
  </div>

  <!-- STEP 1: 対象選択 -->
  <div class="ai-panel" id="ai-panel-1">
    <div class="ai-panel-title">STEP 1 — 消し込み対象の選択</div>
    <div class="ai-sel-row">
      <div class="ai-sel-group">
        <label>整理科目</label>
        <select id="ai-sci-sel" onchange="aiSciChange()">
          <option value="">— 選択してください —</option>
        </select>
      </div>
      <div class="ai-sel-group">
        <label>細目</label>
        <select id="ai-cdi-sel" onchange="aiCdiChange()" disabled>
          <option value="">— 科目を先に選択 —</option>
        </select>
      </div>
    </div>
    <div id="ai-target-info" class="ai-target-info" style="display:none">
      <div class="ai-target-stat">
        <span class="stat-lbl">対象件数</span>
        <span class="stat-val" id="ai-target-cnt">—</span>
      </div>
      <div class="ai-target-stat">
        <span class="stat-lbl">見積合計金額</span>
        <span class="stat-val" id="ai-target-amt" style="font-size:18px">—</span>
      </div>
    </div>
    <div id="ai-preview-wrap" style="display:none;margin-top:16px">
      <div class="tbl-wrap"><table id="ai-tbl-preview">
        <thead><tr>
          <th>連番</th><th>名称（上段）</th><th>名称（下段）</th>
          <th>摘要1</th><th>摘要2</th>
          <th class="r">見積原価単価</th><th class="r">見積原価数量</th><th class="r">見積原価金額</th>
        </tr></thead>
        <tbody id="ai-tbody-preview"></tbody>
      </table></div>
    </div>
    <div class="ai-actions">
      <button class="btn btn-primary" id="ai-step1-next" onclick="aiGoStep(2)" disabled>
        次へ: 調達データを挿入 →
      </button>
    </div>
  </div>

  <!-- STEP1/STEP2 スクロールダウンボタン（次へボタンが有効になったら右端に表示） -->
  <button id="scroll-to-next-btn" title="次へボタンへスクロール"
          onclick="scrollToCurrentNext()">
    ↓
  </button>

  <!-- STEP 2: 調達データ挿入 -->
  <div class="ai-panel" id="ai-panel-2" style="display:none">
    <div class="ai-panel-title">STEP 2 — 調達部の照合候補データを挿入</div>
    <div id="ai-drop-zone" class="ai-drop-zone"
         ondragover="event.preventDefault();this.classList.add('dragover')"
         ondragleave="this.classList.remove('dragover')"
         ondrop="aiHandleDrop(event)">
      <div id="ai-dz-content">
        <div style="font-size:24px;color:#d1d1d1;margin-bottom:10px">↓</div>
        <div style="font-size:14px;font-weight:700;color:var(--tc-dark)">調達部 Excel をここにドロップ</div>
        <div style="font-size:12px;color:#b2b2b2;margin-top:4px">.xlsx / .xlsm ファイルに対応</div>
        <label style="display:inline-block;margin-top:16px;padding:6px 20px;border:1px solid var(--tc-border);border-radius:1px;font-size:13px;color:#565D64;cursor:pointer">
          ファイルを選択
          <input id="ai-file-input" type="file" accept=".xlsx,.xlsm,.xls" style="display:none" onchange="aiLoadFile(this.files[0])">
        </label>
      </div>
    </div>
    <div id="ai-vendor-summary" style="display:none;margin-top:20px"></div>
    <div id="ai-chyoutatsu-preview" style="display:none;margin-top:0">
      <div id="ai-gray-note" style="display:none;margin-bottom:8px;padding:7px 12px;font-size:12px;
           background:#f5f5f5;border-left:3px solid #9e9e9e;color:#555;border-radius:0 4px 4px 0"></div>
      <div class="tbl-wrap"><table id="ai-tbl-chyoutatsu">
        <thead><tr>
          <th>連番</th><th>名称（上段）</th><th>名称（下段）</th>
          <th>摘要1</th><th>摘要2</th>
          <th class="r">見積原価単価</th><th class="r">見積原価数量</th><th class="r">見積原価金額</th>
          <th>協力会社名</th>
        </tr></thead>
        <tbody id="ai-tbody-chyoutatsu"></tbody>
      </table></div>
    </div>
    <div class="ai-actions">
      <button class="btn btn-ghost" onclick="aiGoStep(1)">← 戻る</button>
      <button class="btn btn-primary" id="ai-step2-next" onclick="aiRunMatching()" disabled>
        照合を実行 →
      </button>
    </div>
  </div>

  <!-- STEP 3: 照合結果 -->
  <div class="ai-panel" id="ai-panel-3" style="display:none">
    <div class="ai-panel-title">STEP 3 — 数量判定・照合結果</div>
    <div style="font-size:12px;color:var(--tc-muted);margin-bottom:16px">
      各行の照合結果：<strong>名称（上段）・名称（下段）・摘要１・摘要２・見積原価数量</strong> の合致状況を項目別に表示します。&ensp;
      <span style="color:#15803d">✓ 合致</span>&ensp;
      <span style="color:#b91c1c">✗ 不一致</span>&ensp;
      <span style="color:#9ca3af">— データなし</span>
      <br><span style="font-size:11px;color:#6b7280">判定基準：①見積原価数量が一致しない場合 ②名称（上段）・名称（下段）・摘要１・摘要２の4項目のうち2つ以上が不一致の場合 → 行全体を不一致と判定。見積原価単価・見積原価金額の差異は判定に影響しません。</span>
    </div>

    <!-- ⚠ 消込済み重複アラートパネル（重複検出時のみ表示） -->
    <div id="dup-alert-panel" style="display:none;margin-bottom:20px;
         border:2px solid #f59e0b;border-radius:8px;overflow:hidden">
      <div style="background:#f59e0b;padding:10px 16px;display:flex;align-items:center;gap:10px">
        <span style="font-size:18px">⚠</span>
        <div>
          <div style="font-weight:700;font-size:14px;color:#fff">消し込み済みデータとの重複を検出</div>
          <div style="font-size:12px;color:#fef9c3" id="dup-alert-summary"></div>
        </div>
      </div>
      <div style="background:#fffbeb;padding:12px 16px">
        <div style="font-size:12px;color:#78350f;margin-bottom:10px">
          以下の調達データは、<strong>作業所データ上で既に消し込み済み（グレー）または分割発注済み（黄）</strong>の行と一致しています。<br>
          二重計上の可能性があるため、担当者による確認をお願いします。
        </div>
        <div class="tbl-wrap" style="max-height:220px;overflow-y:auto">
          <table style="width:100%;border-collapse:collapse;font-size:12px">
            <thead>
              <tr style="background:#fef3c7">
                <th style="padding:6px 8px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap">調達側：協力会社</th>
                <th style="padding:6px 8px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap">調達側：名称</th>
                <th style="padding:6px 8px;text-align:right;border-bottom:1px solid #fde68a;white-space:nowrap">調達金額</th>
                <th style="padding:6px 8px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap">作業所側：状態</th>
                <th style="padding:6px 8px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap">作業所側：一致名称</th>
                <th style="padding:6px 8px;text-align:right;border-bottom:1px solid #fde68a;white-space:nowrap">作業所側：金額</th>
                <th style="padding:6px 8px;text-align:left;border-bottom:1px solid #fde68a;white-space:nowrap">数量差異</th>
                <th style="padding:6px 8px;text-align:center;border-bottom:1px solid #fde68a;white-space:nowrap">一致度</th>
              </tr>
            </thead>
            <tbody id="dup-alert-rows"></tbody>
          </table>
        </div>
        <div style="margin-top:10px;font-size:11px;color:#92400e">
          ※ 上記を確認し、重複でない場合は無視して照合を進めてください。重複の場合は調達データを修正してから再実行してください。
        </div>
      </div>
    </div>

    <div class="match-result-grid">
      <table class="match-result-table">
        <thead>
          <tr>
            <th style="min-width:80px">連番<br><span style="font-size:10px;font-weight:400;color:#6b7280">（調達側）</span></th>
            <th style="min-width:110px">協力会社</th>
            <th style="min-width:140px">名称（上段）</th>
            <th style="min-width:150px">名称（下段）</th>
            <th style="min-width:130px">摘要１</th>
            <th style="min-width:120px">摘要２</th>
            <th style="min-width:130px">見積単価超過</th>
            <th class="r" style="min-width:100px">見積原価数量</th>
            <th style="min-width:130px">見積超過金額</th>
            <th class="r" style="min-width:55px">スコア</th>
            <th style="min-width:120px">判定</th>
          </tr>
        </thead>
        <tbody id="ai-match-rows"></tbody>
      </table>
    </div>
    <div class="ai-actions">
      <button class="btn btn-ghost" onclick="aiGoStep(2)">← 戻る</button>
      <button class="btn btn-primary" id="ai-step3-next" onclick="aiGoStep(4)">集計確認へ →</button>
    </div>
  </div>

  <!-- STEP 4: 集計確認 -->
  <div class="ai-panel" id="ai-panel-4" style="display:none">
    <div class="ai-panel-title">STEP 4 — 集計チェック・消し込み確定</div>
    <div class="agg-grid" id="ai-agg-grid"></div>
    <div style="font-size:13px;color:var(--tc-muted);margin:20px 0 24px">
      集計を確認の上、問題なければ「消し込みを確定する」ボタンで結果をサマリーに反映します。
    </div>
    <div class="ai-actions">
      <button class="btn btn-ghost" onclick="aiGoStep(3)">← 照合結果に戻る</button>
      <button class="btn btn-primary" onclick="aiApplyFinal()">✓ 消し込みを確定する</button>
    </div>
  </div>
</section>

<!-- ②凡例 -->
<section class="section" id="s-legend">
  <h2 class="sec-title">凡例・着色ルール <span class="sec-num">02</span></h2>
  <p class="sec-sub">ヒアリングシート（2025-04-23）確定仕様</p>
  <div class="legend">
    <div class="legend-item"><div class="legend-dot" style="background:#D9D9D9"></div>グレー — 契約済み（完全一致で消し込み完了）</div>
    <div class="legend-item"><div class="legend-dot" style="background:#FFFF00"></div>黄色 — 分割し発注済み（1項目を複数社に分割した発注済み分）</div>
    <div class="legend-item"><div class="legend-dot" style="background:#FFA500"></div>オレンジ — 分割して未発注の残り（要人確認）</div>
    <div class="legend-item"><div class="legend-dot" style="background:#FF9999"></div>赤 — 不一致アラート（金額・数量が見積原価と一致しない）</div>
    <div class="legend-item"><div class="legend-dot" style="background:#fff;border:1px solid #ccc"></div>白（なし）— 未照合</div>
  </div>
</section>

<!-- ③進捗 -->
<section class="section" id="s-progress">
  <h2 class="sec-title">整理科目別進捗 <span class="sec-num">03</span></h2>
  <p class="sec-sub">各整理科目の消し込み進捗状況</p>
  <div id="progress-block"></div>
</section>

<!-- ④照合詳細 -->
<section class="section" id="s-detail">
  <h2 class="sec-title">照合詳細 <span class="sec-num">04</span></h2>
  <p class="sec-sub">消し込み結果を状態別に確認・検索</p>

  <div class="tabs">
    <button class="tab-btn active" data-tab="tab-all"     onclick="switchTab('tab-all',this)">全件 <span class="tab-badge" id="tbadge-all">—</span></button>
    <button class="tab-btn"        data-tab="tab-matched" onclick="switchTab('tab-matched',this)">消し込み済み <span class="tab-badge" id="tbadge-matched">—</span></button>
    <button class="tab-btn"        data-tab="tab-split"   onclick="switchTab('tab-split',this)">分割案件 <span class="tab-badge" id="tbadge-split">—</span></button>
    <button class="tab-btn"        data-tab="tab-alert"   onclick="switchTab('tab-alert',this)">アラート <span class="tab-badge red" id="tbadge-alert">—</span></button>
    <button class="tab-btn"        data-tab="tab-unmatch" onclick="switchTab('tab-unmatch',this)">未消し込み <span class="tab-badge red" id="tbadge-unmatch">—</span></button>
  </div>

  <div id="tab-all" class="tab-panel active">
    <div class="filter-bar">
      <input class="filter-input" type="text" placeholder="名称・適用で検索..." oninput="filterTbl('tbl-all',this.value)">
      <select class="filter-sel" onchange="filterCol('tbl-all',2,this.value)" id="sel-sci">
        <option value="">全整理科目</option>
      </select>
      <span class="filter-count" id="fc-all">—件</span>
    </div>
    <div class="tbl-wrap"><table id="tbl-all">
      <thead><tr>
        <th>ID</th><th>シート</th><th>科目</th><th>細目</th>
        <th>名称（下段）</th><th>適用</th><th>単位</th>
        <th class="r">見積数量</th><th class="r">見積単価</th><th class="r">見積金額</th>
        <th>状態</th><th>照合ルール</th><th>アラート</th>
      </tr></thead>
      <tbody id="tbody-all"></tbody>
    </table></div>
  </div>

  <div id="tab-matched" class="tab-panel">
    <div class="filter-bar">
      <input class="filter-input" type="text" placeholder="名称で検索..." oninput="filterTbl('tbl-matched',this.value)">
      <span class="filter-count" id="fc-matched">—件</span>
    </div>
    <div class="tbl-wrap"><table id="tbl-matched">
      <thead><tr>
        <th>ID</th><th>科目</th><th>名称（下段）</th><th>適用</th><th>単位</th>
        <th class="r">見積金額</th><th>照合ルール</th><th>照合先ID</th><th class="r">信頼度</th>
      </tr></thead>
      <tbody id="tbody-matched"></tbody>
    </table></div>
  </div>

  <div id="tab-split" class="tab-panel">
    <div class="tbl-wrap"><table id="tbl-split">
      <thead><tr>
        <th>ID</th><th>科目</th><th>名称（下段）</th><th>適用</th><th>単位</th>
        <th class="r">見積金額</th><th>状態</th><th>照合ルール</th>
      </tr></thead>
      <tbody id="tbody-split"></tbody>
    </table></div>
  </div>

  <div id="tab-alert" class="tab-panel">
    <div class="tbl-wrap"><table id="tbl-alert">
      <thead><tr>
        <th>ID</th><th>科目</th><th>名称（下段）</th><th>単位</th>
        <th class="r">見積金額</th><th>アラート内容</th>
      </tr></thead>
      <tbody id="tbody-alert"></tbody>
    </table></div>
  </div>

  <div id="tab-unmatch" class="tab-panel">
    <div class="tbl-wrap"><table id="tbl-unmatch">
      <thead><tr>
        <th>ID</th><th>シート</th><th>科目</th><th>名称（下段）</th><th>適用</th>
        <th>単位</th><th class="r">見積数量</th><th class="r">見積単価</th><th class="r">見積金額</th>
      </tr></thead>
      <tbody id="tbody-unmatch"></tbody>
    </table></div>
  </div>
</section>

<!-- ⑤照合ログ -->
<section class="section" id="s-log">
  <h2 class="sec-title">照合ログ <span class="sec-num">05</span></h2>
  <p class="sec-sub">AIエージェントがどのルールでどの行を照合したかの詳細ログ</p>
  <div class="filter-bar">
    <select class="filter-sel" onchange="filterCol('tbl-log',0,this.value)">
      <option value="">全ルール</option>
      <option>完全一致</option><option>分割合算</option><option>分割未発注残り</option>
    </select>
    <span class="filter-count" id="fc-log">—件</span>
  </div>
  <div class="tbl-wrap"><table id="tbl-log">
    <thead><tr>
      <th>照合ルール</th><th>見積ID</th><th>調達ID</th>
      <th class="r">スコア</th><th>一致キー</th><th>アラート</th>
    </tr></thead>
    <tbody id="tbody-log"></tbody>
  </table></div>
</section>

<!-- ⑥照合仕様 -->
<section class="section" id="s-spec">
  <h2 class="sec-title">照合仕様 <span class="sec-num">06</span></h2>
  <p class="sec-sub">ヒアリングシート（2025-04-23）から確定した照合ルール仕様</p>
  <table class="spec-table">
    <tr><th><span class="required">必須</span>照合キー優先順位</th>
        <td>① 整理科目 → ② 細目 → ③ 名称下段 → ④ 名称上段 → ⑤ 適用 → ⑥ 単位 → ⑦ 見積原価単価 → ⑧ 数量<br>
            <small style="color:#888">※ 調達部データに連番がある場合は照合の優先キーとして使用（連番一致 +50点ボーナス）</small></td></tr>
    <tr><th><span class="required">必須</span>PoC推奨スコープ</th>
        <td><strong>整理科目 080-70（ガラス手摺）</strong><br>
            一項目を複数社に発注しているため分割照合の検証に最適</td></tr>
    <tr><th><span class="required">必須</span>金額・数量不一致</th>
        <td>見積原価と一致すべき。差異がある場合は<span style="background:#FF9999;padding:1px 6px">赤色セル</span>でアラート表示<br>
            → 担当者がその部分を個別確認</td></tr>
    <tr><th><span class="required">必須</span>分割発注のルール</th>
        <td>工務部_３データを基に棟・用途区分毎の数量で集計し複数発注先に分割。<br>
            仕上工事ではほぼ全品目を複数社に分割（軽鉄・ボード工事は40社以上）</td></tr>
    <tr><th>名称の揺れ</th>
        <td>明細名称欄には「○○工事」の表現は使わない。工事名はR列以降の大工事項目・部位項目・棟及び用途に記載</td></tr>
    <tr><th>月あたり処理量</th>
        <td>1日10数件以上（月200件以上）の協力会社への発注前確認</td></tr>
    <tr><th>処理タイミング</th>
        <td>必要時に手動実行し、結果を確認しながら一つ一つの発注消込を確認完了</td></tr>
    <tr><th>セキュリティ</th>
        <td>単価・金額情報はJV構成会社にも非公開。クラウドAI利用可否は今井さんに確認中</td></tr>
  </table>
</section>

<!-- ⑦フェーズ計画 -->
<section class="section" id="s-phases">
  <h2 class="sec-title">フェーズ計画 <span class="sec-num">07</span></h2>
  <p class="sec-sub">消し込みAIエージェント 全6フェーズの実装状況</p>
  <div class="phase-grid">
    <div class="phase-card">
      <div class="phase-state done">● 完了</div>
      <div class="phase-ttl">Phase 0 — 前提整理</div>
      <div class="phase-desc">消し込み定義明文化。照合条件（整理科目→細目→名称下段→適用→単位→単価→数量）とグレー/黄/橙の着色ルール確定。</div>
    </div>
    <div class="phase-card">
      <div class="phase-state done">● 完了</div>
      <div class="phase-ttl">Phase 1 — データ整備</div>
      <div class="phase-desc">作業所_２・調達部_２＆４のフォーマット統一。単位正規化・名称正規化・整理科目コード正規化。</div>
    </div>
    <div class="phase-card">
      <div class="phase-state done">● 完了</div>
      <div class="phase-ttl">Phase 2 — ルールベースPoC</div>
      <div class="phase-desc">完全一致・金額一致の照合ロジック実装。グレー着色出力・不一致アラート（赤）・照合ログ出力。</div>
    </div>
    <div class="phase-card">
      <div class="phase-state done">● 完了</div>
      <div class="phase-ttl">Phase 3 — 難ケース対応</div>
      <div class="phase-desc">分割合算（複数調達行の金額合計=1見積行）・名称揺れ（SequenceMatcher類似度照合）・分割未発注残り検出。</div>
    </div>
    <div class="phase-card">
      <div class="phase-state next">→ 次フェーズ</div>
      <div class="phase-ttl">Phase 4 — 精度検証</div>
      <div class="phase-desc">人間の正解ラベル（100〜200件）と比較。Precision・Recall・作業削減時間測定。目標：精度80〜90%。</div>
    </div>
    <div class="phase-card">
      <div class="phase-state future">◯ 将来</div>
      <div class="phase-ttl">Phase 5–6 — 業務組み込み</div>
      <div class="phase-desc">必要時に手動実行→結果確認→1件ずつ承認フロー。将来はフォルダ監視・夜間バッチ・差分検出。</div>
    </div>
  </div>
</section>

</main>
</div><!-- #app-layout -->

<script>
const DEMO_DATA = {data_json};
let DATA = null;
let ORIGINAL_FILE_BUFFER = null;  // 元 Excel のバイナリ（エクスポート用）
let ORIGINAL_FILE_EXT   = '.xlsx'; // 元ファイルの拡張子（.xlsx / .xlsm 判別用）
let AI_CHYOUTATSU = null;   // 調達部データ（STEP 2 で読み込む）
let AI_STEP = 1;
let AI_MATCHED_RESULTS = []; // STEP 3 照合結果
let AI_TARGET_SCI = '';
let AI_TARGET_CDI = '';

function fmt(n){{ return n==null?'—':Math.round(n).toLocaleString('ja-JP'); }}

// 摘要セルの展開トグル
function toggleTekiyo(uid) {{
  const el = document.getElementById(uid);
  if (!el) return;
  const toggle = el.previousElementSibling;
  const isOpen = el.style.display !== 'none';
  el.style.display = isOpen ? 'none' : 'block';
  if (toggle && toggle.classList.contains('tekiyo-toggle')) {{
    const cnt = el.children.length;
    toggle.textContent = isOpen ? '▼ 他' + cnt + '件' : '▲ 閉じる';
  }}
}}
function pct(a,b){{ return b?(a/b*100).toFixed(1)+'%':'—'; }}

const STATUS_CLS = {{
  '消し込み済み':'s-matched','分割発注済み':'s-yellow',
  '分割未発注残り':'s-orange','不一致アラート':'s-red','未消し込み':''
}};
const BADGE = {{
  '消し込み済み':'<span class="badge b-matched">消し込み済み</span>',
  '分割発注済み':'<span class="badge b-yellow">分割発注済み</span>',
  '分割未発注残り':'<span class="badge b-orange">未発注残り</span>',
  '不一致アラート':'<span class="badge b-alert">アラート</span>',
  '未消し込み':'<span class="badge b-unmatch">未消し込み</span>',
}};
const RULE_BADGE = {{
  '完全一致':'<span class="badge b-rule-exact">完全一致</span>',
  '分割合算':'<span class="badge b-rule-split">分割合算</span>',
  '分割未発注残り':'<span class="badge b-rule-remain">未発注残り</span>',
}};
function ruleBadge(r){{
  if(!r) return '';
  for(const[k,v] of Object.entries(RULE_BADGE)) if(r.includes(k)) return v;
  return `<span class="badge b-rule-fuzzy">${{r}}</span>`;
}}

function buildKPIs(){{
  const m=DATA.mitsumori;
  const total=m.length,
        matched=m.filter(r=>r.status==='消し込み済み').length,
        split=m.filter(r=>['分割発注済み','分割未発注残り'].includes(r.status)).length,
        alert=m.filter(r=>r.status==='不一致アラート').length,
        unmatch=m.filter(r=>r.status==='未消し込み').length,
        tAmt=m.reduce((s,r)=>s+r.amt,0),
        mAmt=m.filter(r=>r.status==='消し込み済み').reduce((s,r)=>s+r.amt,0),
        done=matched+split;

  document.getElementById('kv-total').textContent=total;
  document.getElementById('kv-matched').textContent=matched;
  document.getElementById('km-matched').textContent=pct(matched,total);
  document.getElementById('kv-split').textContent=split;
  document.getElementById('kv-alert').textContent=alert;
  document.getElementById('kv-pct').innerHTML=`${{(done/total*100).toFixed(1)}}<span style="font-size:16px;font-weight:400">%</span>`;
  document.getElementById('km-amt').textContent=`金額消込率 ${{pct(mAmt,tAmt)}}`;
  document.getElementById('nb-matched').textContent=matched;
  document.getElementById('nb-alert').textContent=alert;
  document.getElementById('nb-unmatch').textContent=unmatch;
  document.getElementById('tbadge-all').textContent=total;
  document.getElementById('tbadge-matched').textContent=matched;
  document.getElementById('tbadge-split').textContent=split;
  document.getElementById('tbadge-alert').textContent=alert;
  document.getElementById('tbadge-unmatch').textContent=unmatch;
  document.getElementById('fc-log').textContent=DATA.log.length+'件';
}}

function buildProgress(){{
  const m=DATA.mitsumori;
  const scis=[...new Set(m.map(r=>r.sci))].sort();
  let h='';
  scis.forEach(sci=>{{
    const rows=m.filter(r=>r.sci===sci);
    const done=rows.filter(r=>r.status!=='未消し込み').length;
    const p=(done/rows.length*100).toFixed(1);
    h+=`<div class="progress-row">
      <div class="progress-lbl">整理科目 ${{sci}}<br><small>${{rows.length}}件中${{done}}件</small></div>
      <div class="progress-wrap"><div class="progress-fill" style="width:${{p}}%"></div></div>
      <div class="progress-pct">${{p}}%</div>
    </div>`;
  }});
  document.getElementById('progress-block').innerHTML=h;
}}

function buildTables(){{
  const m=DATA.mitsumori;

  // 全件テーブル
  let h='';
  m.forEach(r=>{{
    const cls=STATUS_CLS[r.status]||'';
    h+=`<tr class="${{cls}}" data-name="${{r.name}}" data-tekiyo="${{r.tekiyo}}" data-sci="${{r.sci}}">
      <td class="muted">${{r.id}}</td><td class="muted">${{r.sheet}}</td><td>${{r.sci}}</td><td class="muted">${{r.cdi}}</td>
      <td class="tbl-name">${{r.name}}</td><td style="font-size:11px;color:#888;max-width:160px">${{r.tekiyo}}</td>
      <td>${{r.unit}}</td><td class="r">${{r.qty??'—'}}</td>
      <td class="r">${{fmt(r.price)}}</td><td class="r tbl-amt">${{fmt(r.amt)}}</td>
      <td>${{BADGE[r.status]||''}}</td><td>${{ruleBadge(r.rule)}}</td>
      <td style="font-size:11px;color:#c62828">${{r.alert}}</td>
    </tr>`;
  }});
  document.getElementById('tbody-all').innerHTML=h;
  document.getElementById('fc-all').textContent=m.length+'件';

  // 消し込み済み
  h='';
  m.filter(r=>r.status==='消し込み済み').forEach(r=>{{
    h+=`<tr class="s-matched"><td class="muted">${{r.id}}</td><td>${{r.sci}}</td>
      <td class="tbl-name">${{r.name}}</td><td style="font-size:11px;color:#888">${{r.tekiyo}}</td>
      <td>${{r.unit}}</td><td class="r tbl-amt">${{fmt(r.amt)}}</td>
      <td>${{ruleBadge(r.rule)}}</td><td class="muted">${{r.target}}</td>
      <td class="r">${{r.conf?(r.conf*100).toFixed(0)+'%':'—'}}</td></tr>`;
  }});
  document.getElementById('tbody-matched').innerHTML=h;
  document.getElementById('fc-matched').textContent=document.querySelectorAll('#tbody-matched tr').length+'件';

  // 分割案件
  h='';
  m.filter(r=>['分割発注済み','分割未発注残り'].includes(r.status)).forEach(r=>{{
    const cls=r.status==='分割発注済み'?'s-yellow':'s-orange';
    h+=`<tr class="${{cls}}"><td class="muted">${{r.id}}</td><td>${{r.sci}}</td>
      <td class="tbl-name">${{r.name}}</td><td style="font-size:11px;color:#888">${{r.tekiyo}}</td>
      <td>${{r.unit}}</td><td class="r tbl-amt">${{fmt(r.amt)}}</td>
      <td>${{BADGE[r.status]}}</td><td>${{ruleBadge(r.rule)}}</td></tr>`;
  }});
  document.getElementById('tbody-split').innerHTML=h;

  // アラート
  h='';
  m.filter(r=>r.status==='不一致アラート').forEach(r=>{{
    h+=`<tr class="s-red"><td class="muted">${{r.id}}</td><td>${{r.sci}}</td>
      <td class="tbl-name">${{r.name}}</td><td>${{r.unit}}</td>
      <td class="r tbl-amt">${{fmt(r.amt)}}</td>
      <td style="color:#c62828;font-size:12px">${{r.alert}}</td></tr>`;
  }});
  document.getElementById('tbody-alert').innerHTML=h;

  // 未消し込み
  h='';
  m.filter(r=>r.status==='未消し込み').forEach(r=>{{
    h+=`<tr><td class="muted">${{r.id}}</td><td class="muted">${{r.sheet}}</td><td>${{r.sci}}</td>
      <td class="tbl-name">${{r.name}}</td><td style="font-size:11px;color:#888">${{r.tekiyo}}</td>
      <td>${{r.unit}}</td><td class="r">${{r.qty??'—'}}</td>
      <td class="r">${{fmt(r.price)}}</td><td class="r tbl-amt">${{fmt(r.amt)}}</td></tr>`;
  }});
  document.getElementById('tbody-unmatch').innerHTML=h;

  // 整理科目セレクト
  const scis=[...new Set(m.map(r=>r.sci))].sort();
  const sel=document.getElementById('sel-sci');
  scis.forEach(s=>{{ const o=document.createElement('option'); o.value=s; o.textContent='科目 '+s; sel.appendChild(o); }});

  // 照合ログ
  h='';
  const ruleColors={{'完全一致':'s-matched','分割合算':'s-yellow','分割未発注残り':'s-orange'}};
  DATA.log.forEach(l=>{{
    const cls=Object.entries(ruleColors).find(([k])=>l.rule.includes(k))?.[1]||'';
    h+=`<tr class="${{cls}}"><td>${{ruleBadge(l.rule)}}</td><td class="muted">${{l.mid}}</td>
      <td class="muted">${{l.cid}}</td><td class="r">${{l.score}}</td>
      <td style="font-size:11px;color:#555;max-width:280px">${{l.keys}}</td>
      <td style="color:#c62828;font-size:11px">${{l.alert}}</td></tr>`;
  }});
  document.getElementById('tbody-log').innerHTML=h;
}}

function switchTab(id, btn){{
  document.querySelectorAll('.tab-panel').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b=>b.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  (btn||document.querySelector(`[data-tab=${{id}}]`)).classList.add('active');
}}

function filterTbl(tblId, q){{
  const rows=document.querySelectorAll(`#${{tblId}} tbody tr`);
  let v=0;
  rows.forEach(r=>{{
    const ok=!q||r.textContent.toLowerCase().includes(q.toLowerCase());
    r.style.display=ok?'':'none';
    if(ok)v++;
  }});
  const fc=document.getElementById('fc-'+tblId.replace('tbl-',''));
  if(fc)fc.textContent=v+'件';
}}

function filterCol(tblId, ci, val){{
  const rows=document.querySelectorAll(`#${{tblId}} tbody tr`);
  let v=0;
  rows.forEach(r=>{{
    const ok=!val||r.cells[ci]?.textContent.includes(val);
    r.style.display=ok?'':'none';
    if(ok)v++;
  }});
  const fc=document.getElementById('fc-'+tblId.replace('tbl-',''));
  if(fc)fc.textContent=v+'件';
}}

function nav(el, secId){{
  document.querySelectorAll('.nav-item').forEach(i=>i.classList.remove('active'));
  el.classList.add('active');
  document.getElementById(secId)?.scrollIntoView({{behavior:'smooth',block:'start'}});
}}

// ── 消し込み結果 Excel エクスポート（黒塗り方式）──────────────────
// 消し込み済み行のみを黒塗り（背景黒＋文字黒）し、他は一切変更しない。
// メイン行＋摘要サブ行の全範囲を対象とし、既存書式を xf クローン方式で継承。
function exportXLSX() {{
  if (!DATA || !DATA.mitsumori || DATA.mitsumori.length === 0) {{
    alert('エクスポートするデータがありません。まず原価対比消込 Excel を読み込んでください。');
    return;
  }}
  if (!ORIGINAL_FILE_BUFFER) {{
    alert('元ファイルのバッファが見つかりません。ページをリロードしてファイルを再読み込みしてください。');
    return;
  }}
  if (typeof fflate === 'undefined') {{
    alert('fflate が読み込まれていません。インターネット接続を確認してください。');
    return;
  }}

  // ── ZIP 展開 ──
  const zipBytes = new Uint8Array(ORIGINAL_FILE_BUFFER);
  let files;
  try {{
    files = fflate.unzipSync(zipBytes);
  }} catch(e) {{
    alert('ZIP 展開エラー: ' + e.message);
    return;
  }}

  const dec = new TextDecoder('utf-8');
  const enc = new TextEncoder();

  // ── xl/styles.xml ──
  const stylesKey = Object.keys(files).find(k => k === 'xl/styles.xml' || k.endsWith('/styles.xml'));
  if (!stylesKey) {{ alert('styles.xml が見つかりません。'); return; }}
  let stylesXml = dec.decode(files[stylesKey]);

  // ── グレーフィルを追加（消し込み済み行の背景色 #BFBFBF）──
  // count属性は不正確な場合があるため、実際の<fill>要素数をカウントしてインデックスを確定する
  const fillsMatch = stylesXml.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
  const existingFills = fillsMatch ? fillsMatch[2]
    : '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>';
  const existingFillCount = (existingFills.match(/<fill\b/g) || []).length || 2;
  const GRAY_FILL_ID = existingFillCount;  // 追記後の位置（0始まりインデックス）

  stylesXml = stylesXml.replace(
    /<fills count="\d+">([\s\S]*?)<\/fills>/,
    '<fills count="' + (GRAY_FILL_ID + 1) + '">' + existingFills
    + '<fill><patternFill patternType="solid"><fgColor rgb="FFBFBFBF"/><bgColor indexed="64"/></patternFill></fill>'
    + '</fills>'
  );

  // ── グレーxfエントリを1つ追加し、styles.xmlを行処理前に確定する ──
  // count属性は不正確な場合があるため、実際の<xf>要素数をカウントしてインデックスを確定する
  const xfsMatch = stylesXml.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
  const existingXfsContent = xfsMatch ? xfsMatch[2]
    : '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
  const existingXfCount = (existingXfsContent.match(/<xf\b/g) || []).length || 1;
  const GRAY_XF_ID = existingXfCount;  // 追記後の位置（0始まりインデックス）

  // xf[0]をベースに灰色フィルのxfを1エントリ生成
  const xf0M = existingXfsContent.match(/<xf\b[^>]*(?:\/>|>[\s\S]*?<\/xf>)/);
  let grayXfEntry = xf0M ? xf0M[0] : '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
  grayXfEntry = / fillId="[^"]*"/.test(grayXfEntry)
    ? grayXfEntry.replace(/ fillId="[^"]*"/, ' fillId="' + GRAY_FILL_ID + '"')
    : grayXfEntry.replace('<xf ', '<xf fillId="' + GRAY_FILL_ID + '" ');
  grayXfEntry = / applyFill="[^"]*"/.test(grayXfEntry)
    ? grayXfEntry.replace(/ applyFill="[^"]*"/, ' applyFill="1"')
    : grayXfEntry.replace('<xf ', '<xf applyFill="1" ');

  // cellXfsをここで確定更新（行処理より前に済ませる）
  stylesXml = stylesXml.replace(
    /<cellXfs count="\d+">([\s\S]*?)<\/cellXfs>/,
    '<cellXfs count="' + (existingXfCount + 1) + '">' + existingXfsContent + grayXfEntry + '</cellXfs>'
  );

  console.log('[消し込みDebug] GRAY_FILL_ID=' + GRAY_FILL_ID + ' GRAY_XF_ID=' + GRAY_XF_ID
    + ' fills実数=' + existingFillCount + ' xf実数=' + existingXfCount);

  // 列英字 → 列番号（1始まり）変換ヘルパー（A=1, AO=41 など）
  function colLetterToNum(letters) {{
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }}
  // 消し込み対象列範囲: A(1) ～ AO(41)
  const KURONURI_COL_MIN = 1;   // A
  const KURONURI_COL_MAX = 41;  // AO

  // ── シート名 → ファイルパスのマップを workbook.xml から作成 ──
  // 属性順序に依存しない実装（name/r:id の順番を問わない）
  const wbKey = Object.keys(files).find(k => k === 'xl/workbook.xml' || k.endsWith('/workbook.xml'));
  const sheetNameMap = {{}};
  if (wbKey) {{
    const wbXml = dec.decode(files[wbKey]);
    const relsKey = Object.keys(files).find(k => k.includes('workbook.xml.rels'));

    // rels から id → target マップを構築（属性順序不問）
    const relMap = {{}};
    if (relsKey) {{
      const relsXml = dec.decode(files[relsKey]);
      const relRe = /<Relationship\b([^>]*?)\/?>/g;
      let relM;
      while ((relM = relRe.exec(relsXml)) !== null) {{
        const rAttrs = relM[1];
        const idM     = rAttrs.match(/\bId="([^"]*)"/);
        const targetM = rAttrs.match(/\bTarget="([^"]*)"/);
        if (idM && targetM) relMap[idM[1]] = targetM[1];
      }}
    }}

    // workbook.xml の <sheet> タグから name と r:id を取得（属性順序不問）
    const sheetRe = /<sheet\b([^>]*?)\/?>/g;
    let sheetM;
    while ((sheetM = sheetRe.exec(wbXml)) !== null) {{
      const attrs = sheetM[1];
      const nameM = attrs.match(/\bname="([^"]*)"/);
      const rIdM  = attrs.match(/\br:id="([^"]*)"/);
      if (!nameM || !rIdM) continue;
      const shName = nameM[1].replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'");
      const target = relMap[rIdM[1]];
      if (!target) continue;
      const path = target.startsWith('worksheets/') ? 'xl/' + target
                 : target.startsWith('../worksheets/') ? 'xl/worksheets/' + target.replace('../worksheets/','')
                 : target;
      sheetNameMap[path] = shName;
    }}
  }}

  // ── デバッグ: sheetNameMap の内容を確認 ──
  const _smEntries = Object.entries(sheetNameMap);
  console.log('[exportXLSX] sheetNameMap (' + _smEntries.length + '件):',
    _smEntries.map(([k,v]) => v + '→' + k).join(', '));
  const _misumiCount = DATA.mitsumori.filter(r => r.status === '消し込み済み').length;
  console.log('[exportXLSX] DATA.mitsumori 消し込み済み:', _misumiCount,
    '/ 全件:', DATA.mitsumori.length);
  const _sheetBreak = {{}};
  DATA.mitsumori.forEach(r => {{
    if (r.status !== '消し込み済み') return;
    _sheetBreak[r.sheet] = (_sheetBreak[r.sheet] || 0) + 1;
  }});
  console.log('[exportXLSX] 消し込み済みシート内訳:', JSON.stringify(_sheetBreak));

  // ── sheetPatches: sheetPath → Set(excelRow 1-indexed) ──
  // 消し込み済み行のみ対象。メイン行＋サブ行（_endRowNum まで）を全て含む。
  const sheetPatches = {{}};
  DATA.mitsumori.forEach(row => {{
    if (row._rowNum == null) return;
    if (row.status !== '消し込み済み') return;
    const path = Object.keys(sheetNameMap).find(k => sheetNameMap[k] === row.sheet) || null;
    if (!path) return;
    if (!sheetPatches[path]) sheetPatches[path] = new Set();
    const startExcelRow = row._rowNum + 1;
    const endExcelRow   = (row._endRowNum != null ? row._endRowNum : row._rowNum) + 1;
    for (let er = startExcelRow; er <= endExcelRow; er++) sheetPatches[path].add(er);
  }});

  // ── デバッグ: sheetPatches の内容を確認 ──
  const _spKeys = Object.keys(sheetPatches);
  console.log('[exportXLSX] sheetPatches (' + _spKeys.length + 'シート):',
    _spKeys.map(k => k + ':' + sheetPatches[k].size + '行').join(', ') || '(空)');

  // ── 各ワークシート XML を書き換え（対象外行は一切変更しない）──
  let kuronuriItemCount = 0;
  let kuronuriRowCount  = 0;

  Object.keys(sheetPatches).forEach(sheetPath => {{
    const fileKey = Object.keys(files).find(k => k === sheetPath || k.endsWith(sheetPath.replace('xl/', '')));
    if (!fileKey) return;

    let wsXml = dec.decode(files[fileKey]);
    const rowSet = sheetPatches[sheetPath];

    // ── 単一パス：全 <row> を1回のスキャンでグレー化（大容量シート対応）──
    // 旧実装: rowSet.forEach で毎回 wsXml.replace() → 418行 × 30MB = OOM
    // 新実装: 1回の /g replace でシート全体を走査し、対象行のみ変換
    function numToLetter(n) {{
      let s = '';
      while (n > 0) {{ n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); }}
      return s;
    }}

    wsXml = wsXml.replace(
      /(<row\b[^>]* r="(\d+)"[^>]*>)([\s\S]*?)(<\/row>)/g,
      function(full, rowOpenTag, rowNumStr, cells, closeTag) {{
        const excelRow = parseInt(rowNumStr, 10);
        if (!rowSet.has(excelRow)) return full;  // 対象外行はそのまま返す
        kuronuriRowCount++;

        // ── 既存 <c> 要素をインデックス化（colNum → 完全なセルXML）──
        const cellMap = new Map();
        let pos = 0;
        while (pos < cells.length) {{
          const cp = cells.indexOf('<c', pos);
          if (cp < 0) break;
          const nc = cells[cp + 2];
          if (nc !== ' ' && nc !== '\t' && nc !== '\n' && nc !== '/' && nc !== '>') {{ pos = cp + 2; continue; }}
          let gt = cp + 2;
          while (gt < cells.length && cells[gt] !== '>') gt++;
          if (gt >= cells.length) break;
          const ot = cells.slice(cp, gt + 1);
          const sc = ot[ot.length - 2] === '/';
          const rM = ot.match(/\br="([A-Z]{{1,3}})(\d+)"/);
          if (!rM || parseInt(rM[2], 10) !== excelRow) {{ pos = gt + 1; continue; }}
          const colN = colLetterToNum(rM[1]);
          const endP = sc ? gt + 1 : (() => {{ const cl = cells.indexOf('</c>', gt); return cl >= 0 ? cl + 4 : gt + 1; }})();
          cellMap.set(colN, cells.slice(cp, endP));
          pos = endP;
        }}

        const parts = [];

        // A(1)より前の列（通常なし、念のため保持）
        [...cellMap.entries()].filter(([c]) => c < KURONURI_COL_MIN)
          .sort(([a],[b]) => a - b).forEach(([,h]) => parts.push(h));

        // A(1)〜AO(41): 全41列を確実にグレー化
        for (let col = KURONURI_COL_MIN; col <= KURONURI_COL_MAX; col++) {{
          if (cellMap.has(col)) {{
            // 既存セル: 開始タグのスタイル属性をGRAY_XF_IDに置換、子要素（値・数式）は保持
            let h = cellMap.get(col);
            h = h.replace(/^<c\b([^>]*?)(\/?)>/, function(m, at, selfCl) {{
              return '<c' + at.replace(/\bs="\d+"/g, '') + ' s="' + GRAY_XF_ID + '"' + selfCl + '>';
            }});
            parts.push(h);
          }} else {{
            // 空セル: グレースタイルの空セルを新規挿入
            parts.push('<c r="' + numToLetter(col) + excelRow + '" s="' + GRAY_XF_ID + '"/>');
          }}
        }}

        // AO(41)より後の列（変更なし、そのまま保持）
        [...cellMap.entries()].filter(([c]) => c > KURONURI_COL_MAX)
          .sort(([a],[b]) => a - b).forEach(([,h]) => parts.push(h));

        return rowOpenTag + parts.join('') + closeTag;
      }}
    );

    kuronuriItemCount += DATA.mitsumori.filter(row =>
      row.status === '消し込み済み' &&
      (Object.keys(sheetNameMap).find(k => sheetNameMap[k] === row.sheet) || null) === sheetPath
    ).length;

    files[fileKey] = enc.encode(wsXml);
  }});

  // styles.xml は行処理前に確定済み（cellXfsも含む）
  files[stylesKey] = enc.encode(stylesXml);

  // ── 再圧縮してダウンロード ──
  const now = new Date();
  const ymd = now.toISOString().slice(0, 10).replace(/-/g, '');
  const hm  = String(now.getHours()).padStart(2,'0') + String(now.getMinutes()).padStart(2,'0');
  // 元ファイルの拡張子を維持（.xlsm はマクロ付きなので .xlsm で出力）
  const _isXlsm = ORIGINAL_FILE_EXT === '.xlsm';
  const _outExt  = _isXlsm ? '.xlsm' : '.xlsx';
  const _mimeType = _isXlsm
    ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const filename = '消し込みされた元データ_' + ymd + '_' + hm + _outExt;

  try {{
    const zipped = fflate.zipSync(files, {{ level: 6 }});
    const blob = new Blob([zipped], {{
      type: _mimeType
    }});
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function() {{ URL.revokeObjectURL(a.href); }}, 1000);

    // 完了トースト
    const toast = document.createElement('div');
    toast.style.cssText = 'position:fixed;bottom:32px;left:50%;transform:translateX(-50%);'
      + 'background:#1a1a1a;color:#fff;font-size:13px;font-weight:700;padding:13px 26px;'
      + 'border-radius:2px;z-index:9999;box-shadow:0 4px 16px rgba(0,0,0,0.18);'
      + 'opacity:0;transition:opacity 0.3s;white-space:nowrap;';
    toast.textContent = '⬛ ' + kuronuriItemCount + ' 箇所（' + kuronuriRowCount + ' 行）を黒塗りした Excel を出力しました';
    document.body.appendChild(toast);
    requestAnimationFrame(function() {{ toast.style.opacity = '1'; }});
    setTimeout(function() {{
      toast.style.opacity = '0';
      setTimeout(function() {{ toast.remove(); }}, 400);
    }}, 3500);

  }} catch(err) {{
    alert('エクスポートエラー: ' + err.message);
  }}
}}
// ── Excel パース & 列マッピング ─────────────────────────

// シートが原価対比消込の入力シートかどうか判定
function isDataSheet(name) {{
  return /^\d{{3}}$/.test(name);  // 071, 072, … 3桁数字
}}

// セルの塗り色からステータスを返す
function getCellStatus(cell, cdi) {{
  if (!cell || !cell.s || !cell.s.fgColor) return null;
  const fg = cell.s.fgColor;

  // ── Theme grey: theme=0, tint < 0 → 消し込み済み
  if (fg.theme === 0 && typeof fg.tint === 'number' && fg.tint < 0) {{
    return '消し込み済み';
  }}

  if (fg.rgb) {{
    const rgb = fg.rgb.toUpperCase().replace(/^FF(?=[0-9A-F]{{6}}$)/, ''); // strip alpha FF prefix
    // 黄: FFFF00 → 分割（細目に '-' があれば分割未発注残り）
    if (rgb === 'FFFF00' || rgb === 'FFFF99') {{
      return String(cdi || '').includes('-') ? '分割未発注残り' : '分割発注済み';
    }}
    // 橙: FFA500, FFC000 等
    if (/^(FFA500|FF8C00|FFC000|FFB347|FFBF00)$/.test(rgb)) return '分割未発注残り';
    // 赤: FF0000, FF9999 等
    if (/^(FF0000|FF9999|FFB3B3|FFC7C7|FFCCCC|FF6666)$/.test(rgb)) return '不一致アラート';
    // RGB グレー
    if (/^(D9D9D9|C0C0C0|BFBFBF|A6A6A6|808080|969696|B2B2B2)$/.test(rgb)) return '消し込み済み';
  }}

  return null;
}}

// cell-by-cell でシートを読む（値 + セル色）
function parseSheet(ws, sheetName, isInput) {{
  if (!ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);

  // ヘッダー行（最初の行）
  const hName = {{}};  // colIdx → column name
  const hIdx  = {{}};  // column name → colIdx
  for (let c = range.s.c; c <= range.e.c; c++) {{
    const cell = ws[XLSX.utils.encode_cell({{r: range.s.r, c}})];
    if (cell && cell.v != null) {{
      const name = String(cell.v);
      hName[c] = name;
      hIdx[name] = c;
    }}
  }}

  // 列名で値を取得するヘルパー
  const getV = (r, ...names) => {{
    for (const n of names) {{
      if (hIdx[n] == null) continue;
      const cell = ws[XLSX.utils.encode_cell({{r, c: hIdx[n]}})];
      if (cell && cell.v != null && cell.v !== '') return cell.v;
    }}
    return null;
  }};
  const numV = (r, ...names) => {{
    const v = getV(r, ...names);
    return v != null ? (parseFloat(String(v).replace(/,/g,'')) || null) : null;
  }};

  const result = [];
  let lastParentIdx = -1;  // 直前アイテムのインデックス（サブ行摘要の付加先）
  let lastRenbanVal = null; // 直前に確認した連番（連番なし行への継承用）
  // ※ 同じ連番で細目が分かれるケース（例: 連番10444 が 細目70-2 と 細目70-1 に分割）があるため、
  //   連番のない行には直前の連番を引き継がせる。

  for (let r = range.s.r + 1; r <= range.e.r; r++) {{
    // 非表示行（hidden="1"）チェック
    // ★ スキップではなく _hidden: true フラグを付けて登録する。
    const _rowMeta = ws['!rows'] && ws['!rows'][r];
    const _isHiddenRow = !!(_rowMeta && _rowMeta.hidden);

    const renbanVal = getV(r, '連番');
    const unitVal   = getV(r, '単位', 'unit');
    const tek1Val   = getV(r, '摘要１', '摘要1', '適用1', '適用', 'tekiyo');
    const tek2Val   = getV(r, '摘要２', '摘要2', '仕様２', '仕様2');

    // 連番があれば記録（後続の連番なし行に継承させる）
    if (renbanVal) lastRenbanVal = renbanVal;

    // ── サブ行の検出：連番なし・単位なし → 前のアイテムの摘要ペアリストに追加 ──
    // 非表示行はサブ行処理もスキップ
    if (!renbanVal && !unitVal) {{
      if (!_isHiddenRow && lastParentIdx >= 0) {{
        result[lastParentIdx]._endRowNum = r;  // サブ行末尾行を追跡（エクスポート用）
        if (tek1Val || tek2Val) {{
          result[lastParentIdx].tekiyoPairs.push({{
            t1: String(tek1Val || ''),
            t2: String(tek2Val || ''),
          }});
        }}
      }}
      continue;
    }}

    const nameVal = getV(r, '名称下段', '名称');
    const amtVal  = getV(r, '見積原価金額', '見積金額', '金額');

    // 単位はあるが名称も金額もない行（ヘッダー付近の空白行）はスキップ
    if (!renbanVal && !nameVal && !amtVal) continue;

    const cdiVal = String(getV(r, '細目', '細目CD') || '');

    // 列 A（range.s.c）のセル色からステータスを決定
    const cellA = ws[XLSX.utils.encode_cell({{r, c: range.s.c}})];
    const colorStatus = getCellStatus(cellA, cdiVal);

    // Python出力なら 消し込み状態 列を優先、なければ色判定
    const statusCol = getV(r, '消し込み状態', 'status');
    const status = statusCol || colorStatus || '未消し込み';

    // 摘要ペア（摘要1・摘要2 を1ペアとして管理。以降のサブ行でペアが追加される）
    const tekiyoPairs = [];
    if (tek1Val || tek2Val) tekiyoPairs.push({{ t1: String(tek1Val || ''), t2: String(tek2Val || '') }});

    // 連番なし行は直前の連番を継承（細目が分かれても同一連番となるケースへの対応）
    const effectiveId = Number(renbanVal || lastRenbanVal || getV(r, '見積ID', 'ID')) || result.length + 1;

    result.push({{
      id:          effectiveId,
      sheet:       sheetName,
      sci:         String(getV(r, '整理科目', '整理科目CD', 'sci') || ''),
      cdi:         cdiVal,
      name:        String(nameVal || ''),
      jodan:       String(getV(r, '名称上段', 'jodan') || ''),
      tekiyo:      String(tek1Val || ''),   // 照合スコア用（摘要1のみ）
      tekiyoPairs,  // 摘要1・摘要2 をペアで管理（サブ行で追加）
      unit:        String(unitVal || ''),
      qty:         numV(r, '見積原価数量', '見積数量', '数量', 'qty'),
      price:       numV(r, '見積原価単価', '見積単価', '単価', 'price'),
      amt:         numV(r, '見積原価金額', '見積金額', '金額', 'amt') || 0,
      status,
      rule:        String(getV(r, '照合ルール', 'rule') || ''),
      target:      String(getV(r, '照合先', 'target') || ''),
      conf:        numV(r, '照合信頼度', 'conf'),
      alert:       String(getV(r, 'アラート', 'alert') || ''),
      _rowNum:     r,
      _endRowNum:  r,  // サブ行追加のたびに更新される
      _hidden:     _isHiddenRow,  // 非表示行フラグ
    }});
    lastParentIdx = _isHiddenRow ? lastParentIdx : result.length - 1;
  }}
  return result;
}}

// ── 進捗表示ヘルパー ────────────────────────────────────
function setProgress(pct, status) {{
  document.getElementById('loading-pct').textContent  = Math.round(pct) + '%';
  document.getElementById('loading-bar').style.width  = pct + '%';
  if (status) document.getElementById('loading-status').textContent = status;
}}
function showLoading(fileName) {{
  document.getElementById('loading-file').textContent = fileName;
  setProgress(0, '読み込み中...');
  document.getElementById('loading-overlay').classList.add('show');
}}
function hideLoading() {{
  document.getElementById('loading-overlay').classList.remove('show');
}}

// ── colVal: 行オブジェクトから複数キー候補で値を取得 ──
function colVal(row) {{
  var keys = Array.prototype.slice.call(arguments, 1);
  for (var i = 0; i < keys.length; i++) {{
    var v = row[keys[i]];
    if (v != null && String(v).trim() !== '') return v;
  }}
  return null;
}}

// ── Excel 読み込み＆パース ────────────────────────────
function parseExcel(file) {{
  var errEl = document.getElementById('drop-error');
  errEl.style.display = 'none';

  if (typeof XLSX === 'undefined') {{
    errEl.style.display = 'block';
    errEl.textContent = 'SheetJSが読み込まれていません。インターネット接続を確認してください。';
    return;
  }}

  showLoading(file.name);

  var reader = new FileReader();

  reader.onprogress = function(e) {{
    if (e.lengthComputable) setProgress(e.loaded / e.total * 60, 'ファイルを読み込み中...');
  }};

  reader.onerror = function() {{
    hideLoading();
    errEl.style.display = 'block';
    errEl.textContent = 'ファイルの読み込みに失敗しました。';
  }};

  reader.onload = function(e) {{
    var buf = e.target.result;
    ORIGINAL_FILE_BUFFER = buf;   // エクスポート時に元ファイルをそのまま使う
    // 元ファイルの拡張子を保持（.xlsm はマクロ付き → 出力も .xlsm として扱う）
    const _ext = file.name.match(/\.[^.]+$/);
    ORIGINAL_FILE_EXT = _ext ? _ext[0].toLowerCase() : '.xlsx';
    setProgress(65, 'Excelを解析中...');

    setTimeout(function() {{
      // ── Step1: cellStyles:true で試みる（色読み取り優先）
      // ── Step2: 失敗したら cellStyles:false でリトライ（xlsm/VBA対策）
      var wb = null;
      var withStyles = false;

      try {{
        setProgress(70, 'セル書式を読み込み中...');
        wb = XLSX.read(new Uint8Array(buf), {{
          type: 'array', cellStyles: true, bookVBA: false
        }});
        withStyles = true;
      }} catch(e1) {{
        try {{
          setProgress(72, '書式なしで再試行中...');
          wb = XLSX.read(new Uint8Array(buf), {{
            type: 'array', cellStyles: false, bookVBA: false
          }});
          withStyles = false;
        }} catch(e2) {{
          hideLoading();
          errEl.style.display = 'block';
          errEl.textContent = '読み込みエラー: ' + e2.message;
          return;
        }}
      }}

      try {{
        setProgress(80, 'シートを検索中... (' + wb.SheetNames.length + 'シート)');

        var mitsumori = [];
        var logRows   = [];
        var usedSheets = [];

        // ── ケース1: Python出力（消し込み結果シートがある）
        var resultSheet = wb.SheetNames.find(function(n) {{
          return n.indexOf('消し込み結果') >= 0 || n.indexOf('消込結果') >= 0 || n.indexOf('照合結果') >= 0;
        }});
        if (resultSheet) {{
          mitsumori  = parseSheet(wb.Sheets[resultSheet], resultSheet, false);
          usedSheets = [resultSheet];
          var logSheet = wb.SheetNames.find(function(n) {{
            return n.indexOf('照合ログ') >= 0 || n.indexOf('ログ') >= 0;
          }});
          if (logSheet) {{
            logRows = XLSX.utils.sheet_to_json(wb.Sheets[logSheet], {{defval:null, raw:true}})
              .map(function(r) {{ return {{
                rule:  String(colVal(r,'ルール','rule') || ''),
                mid:   String(colVal(r,'見積ID','mid') || ''),
                cid:   String(colVal(r,'調達ID','cid') || ''),
                score: Number(colVal(r,'スコア','score')) || 0,
                keys:  String(colVal(r,'一致キー','keys') || ''),
                alert: String(colVal(r,'アラート','alert') || ''),
              }}; }});
          }}
        }}

        // ── ケース2: 作業所_２ 入力フォーマット（3桁数字シート: 071, 072, …）
        if (mitsumori.length === 0) {{
          var inputSheets = wb.SheetNames.filter(isDataSheet);
          setProgress(82, 'データシートを読み込み中... (' + inputSheets.length + 'シート)');
          if (inputSheets.length > 0) {{
            for (var si = 0; si < inputSheets.length; si++) {{
              var sn = inputSheets[si];
              setProgress(82 + si / inputSheets.length * 10, sn + ' を処理中...');
              var rows = parseSheet(wb.Sheets[sn], sn, true);
              mitsumori = mitsumori.concat(rows);
            }}
            usedSheets = inputSheets;
          }}
        }}

        // ── ケース3: フォールバック — 先頭の非空シート
        if (mitsumori.length === 0) {{
          setProgress(83, 'データシートを検索中...');
          for (var fi = 0; fi < wb.SheetNames.length; fi++) {{
            var fsn = wb.SheetNames[fi];
            if (fsn === '貼付用フォーム') continue;
            var frows = parseSheet(wb.Sheets[fsn], fsn, false);
            if (frows.length > 0) {{ mitsumori = frows; usedSheets = [fsn]; break; }}
          }}
        }}

        setProgress(95, '画面を構築中...');

        if (mitsumori.length === 0) {{
          hideLoading();
          errEl.style.display = 'block';
          errEl.textContent = 'データ行が見つかりませんでした（' +
            (withStyles ? 'セル書式あり' : 'セル書式なし') +
            ' / シート: ' + wb.SheetNames.join(', ') + '）';
          return;
        }}

        DATA = {{mitsumori: mitsumori, log: logRows}};
        var label = usedSheets.length > 3
          ? usedSheets[0] + '〜' + usedSheets[usedSheets.length-1] + ' (' + usedSheets.length + 'シート)'
          : usedSheets.join(', ');

        setProgress(100, mitsumori.length + '件のデータを読み込みました');
        setTimeout(function() {{
          hideLoading();
          activateApp(file.name, label);
        }}, 500);

      }} catch(err) {{
        hideLoading();
        errEl.style.display = 'block';
        errEl.textContent = 'パースエラー: ' + err.message;
      }}
    }}, 50);
  }};

  reader.readAsArrayBuffer(file);
}}

function activateApp(fileName, sheetName) {{
  const label = fileName ? fileName + ' — ' + (sheetName || '') : '{ts}';
  document.getElementById('ts-label').textContent = label;
  document.getElementById('empty-overlay').classList.add('hidden');
  document.getElementById('app-layout').classList.add('visible');
  const btnExp = document.getElementById('btn-export');
  if (btnExp) btnExp.style.display = '';
  buildKPIs();
  buildProgress();
  buildTables();
  aiInit();
}}

// ── ドラッグビジュアルフィードバック（カウンター方式）────
var _dragDepth = 0;
document.addEventListener('dragenter', function(e) {{
  e.preventDefault();
  _dragDepth++;
  var oz = document.getElementById('drop-zone');
  var ov = document.getElementById('empty-overlay');
  if (oz && ov && !ov.classList.contains('hidden')) oz.classList.add('dragover');
}});
document.addEventListener('dragleave', function(e) {{
  _dragDepth = Math.max(0, _dragDepth - 1);
  if (_dragDepth === 0) {{
    var oz = document.getElementById('drop-zone');
    if (oz) oz.classList.remove('dragover');
  }}
}});
document.addEventListener('drop', function() {{ _dragDepth = 0; }});

// ── ファイル選択ダイアログ ────────────────────────────
document.getElementById('dz-file-input').addEventListener('change', function(e) {{
  if (e.target.files[0]) parseExcel(e.target.files[0]);
}});

// ── html ondrop で保存されたファイルを処理（parseExcel 定義前にドロップされた場合）
if (window.__heldFile) {{ parseExcel(window.__heldFile); window.__heldFile = null; }}

// 初期状態: オーバーレイのみ表示（データなし）

// ══════════════════════════════════════════════════════
// AI 消し込み実行 ─ JavaScript
// ══════════════════════════════════════════════════════

// テキスト正規化（名称比較用）
function normText(s) {{
  if (!s) return '';
  return String(s)
    .replace(/　/g,' ')
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[・･]/g,'')
    .replace(/\s+/g,' ')
    .trim()
    .toLowerCase();
}}

// 単位の正規化（表記ゆれ吸収: m2↔㎡、m3↔㎥、全角↔半角 等）
function normUnit(s) {{
  if (!s) return '';
  return String(s)
    .replace(/　/g,' ')
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .trim()
    .toLowerCase()
    .replace(/㎡|m²/g, 'm2')
    .replace(/㎥|m³/g, 'm3')
    .replace(/ｍ/g, 'm')
    .replace(/\s+/g, '');
}}

// 数値正規化
function normNum(v) {{
  if (v == null || v === '' || v === '—') return null;
  const n = parseFloat(String(v).replace(/,/g,''));
  return isNaN(n) ? null : n;
}}

// STEP 初期化: DATA から整理科目一覧を生成
function aiInit() {{
  if (!DATA) return;
  const sel = document.getElementById('ai-sci-sel');
  // 全ステータスの整理科目を列挙（未消し込み以外も含む）
  const scis = [...new Set(
    DATA.mitsumori
      .map(r => r.sci)
      .filter(Boolean)
  )].sort();
  sel.innerHTML = '<option value="">— 選択してください —</option>';
  scis.forEach(s => {{
    const o = document.createElement('option');
    o.value = s; o.textContent = '整理科目 ' + s;
    sel.appendChild(o);
  }});
  // リセット
  AI_STEP = 1; AI_CHYOUTATSU = null; AI_MATCHED_RESULTS = [];
  AI_TARGET_SCI = ''; AI_TARGET_CDI = '';
  aiGoStep(1);
}}

// 整理科目が変わったら細目ドロップダウンを更新
function aiSciChange() {{
  const sci = document.getElementById('ai-sci-sel').value;
  AI_TARGET_SCI = sci;
  AI_TARGET_CDI = '';
  const cdiSel = document.getElementById('ai-cdi-sel');
  cdiSel.innerHTML = '<option value="">— 全細目 —</option>';
  cdiSel.disabled = !sci;
  if (!sci) {{
    document.getElementById('ai-target-info').style.display = 'none';
    document.getElementById('ai-preview-wrap').style.display = 'none';
    document.getElementById('ai-step1-next').disabled = true;
    document.getElementById('scroll-to-next-btn').classList.remove('visible');
    return;
  }}
  // 選択科目内の全細目（実際の値をそのまま表示、70 と 70-1 は別々にリストアップ）
  const cdis = [...new Set(
    DATA.mitsumori
      .filter(r => r.sci === sci)
      .map(r => r.cdi)
      .filter(Boolean)
  )].sort((a, b) => {{
    // 数値部分で自然順ソート（70, 70-1, 70-2, 71, ...）
    const [an, as] = [parseFloat(a), a];
    const [bn, bs] = [parseFloat(b), b];
    return an !== bn ? an - bn : as.localeCompare(bs);
  }});
  cdis.forEach(c => {{
    const o = document.createElement('option');
    // ベース細目（「-」を含まない）の場合、サブ細目（例: 01-1, 01-2）が存在すれば
    // ドロップダウンラベルに「（XX-1・XX-2 含む）」と表示する
    const isBase = !c.includes('-');
    let label = '細目 ' + (c || '（空）');
    if (isBase) {{
      const subs = cdis.filter(d => d.startsWith(c + '-'));
      if (subs.length > 0) label += '（' + subs.join('・') + ' 含む）';
    }}
    o.value = c; o.textContent = label;
    cdiSel.appendChild(o);
  }});
  cdiSel.disabled = false;
  aiCdiChange();
}}

// 細目が変わったらプレビューを更新
function aiCdiChange() {{
  AI_TARGET_CDI = document.getElementById('ai-cdi-sel').value;
  aiUpdatePreview();
}}

// 細目の比較：ベース細目を選択した場合はサブ細目（例: 01-1, 01-2）も含む
// 例: selectedCdi="01" → r.cdi が "01", "01-1", "01-2" などすべてマッチ
//     selectedCdi="01-1" → r.cdi が "01-1" のみマッチ（完全一致）
function normCdiVal(c) {{ return c ? String(c).trim() : ''; }}
function cdiMatches(rowCdi, selectedCdi) {{
  if (!selectedCdi) return true;  // 細目未選択 → 全件対象
  const rc = normCdiVal(rowCdi);
  const sc = normCdiVal(selectedCdi);
  if (rc === sc) return true;                   // 完全一致
  if (!sc.includes('-') && rc.startsWith(sc + '-')) return true;  // ベース選択 → サブも含む
  return false;
}}

// 対象行プレビューとサマリーカードを更新
function aiUpdatePreview() {{
  const sci = AI_TARGET_SCI;
  const cdi = AI_TARGET_CDI;
  if (!sci) return;
  // 全ステータス対象（未消し込み・消し込み済み・分割等すべて表示）
  const targets = DATA.mitsumori.filter(r =>
    r.sci === sci &&
    (!cdi || cdiMatches(r.cdi, cdi))
  );
  const unmatchCnt = targets.filter(r => r.status === '未消し込み').length;
  const totalAmt   = targets.reduce((s, r) => s + (r.amt || 0), 0);

  document.getElementById('ai-target-cnt').textContent =
    targets.length + ' 件（うち未消し込み ' + unmatchCnt + ' 件）';
  document.getElementById('ai-target-amt').textContent = fmt(totalAmt) + ' 円';
  document.getElementById('ai-target-info').style.display = targets.length ? 'flex' : 'none';

  // プレビューテーブル（連番・名称・摘要1/2・数量・金額を表示）
  let h = '';
  targets.forEach(r => {{
    const pairs = r.tekiyoPairs && r.tekiyoPairs.length
      ? r.tekiyoPairs
      : (r.tekiyo ? [{{t1: r.tekiyo, t2: ''}}] : [{{t1: '', t2: ''}}]);

    // 摘要1・摘要2 は全ペアをそのまま縦に並べて表示（ペアの関係性を保持）
    const SEP = `<div style="height:1px;background:#efefef;margin:2px 0"></div>`;
    const tek1Cell = pairs.map(p =>
      `<div style="font-size:11px;color:#555;line-height:1.5">${{p.t1 || ''}}</div>`
    ).join(SEP);
    const tek2Cell = pairs.map(p =>
      `<div style="font-size:11px;color:#555;line-height:1.5">${{p.t2 || ''}}</div>`
    ).join(SEP);

    h += `<tr>
      <td class="muted" style="white-space:nowrap;vertical-align:top">${{r.id}}</td>
      <td class="tbl-name" style="max-width:140px;vertical-align:top">${{r.jodan || '—'}}</td>
      <td class="tbl-name" style="vertical-align:top">${{r.name || '—'}}</td>
      <td style="max-width:220px;vertical-align:top">${{tek1Cell}}</td>
      <td style="max-width:220px;vertical-align:top">${{tek2Cell}}</td>
      <td class="r tbl-amt" style="vertical-align:top">${{r.price != null ? fmt(r.price) : '—'}}</td>
      <td class="r tbl-amt" style="vertical-align:top">${{r.qty != null ? r.qty.toLocaleString() : '—'}}</td>
      <td class="r tbl-amt" style="vertical-align:top">${{fmt(r.amt)}}</td>
    </tr>`;
  }});
  document.getElementById('ai-tbody-preview').innerHTML = h;
  document.getElementById('ai-preview-wrap').style.display = targets.length ? 'block' : 'none';
  document.getElementById('ai-step1-next').disabled = targets.length === 0;
  document.getElementById('scroll-to-next-btn').classList.toggle('visible', targets.length > 0);
}}

// スクロールダウンボタン：現在のステップに応じた「次へ」ボタンへスクロール
function scrollToCurrentNext() {{
  const targetId = AI_STEP === 3 ? 'ai-step3-next'
                 : AI_STEP === 2 ? 'ai-step2-next'
                 : 'ai-step1-next';
  const el = document.getElementById(targetId);
  if (el) el.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
}}

// ステッパーの表示を切り替える
function aiGoStep(n) {{
  AI_STEP = n;
  // STEP1/2/3 以外ではスクロールボタンを非表示
  if (n !== 1 && n !== 2 && n !== 3) document.getElementById('scroll-to-next-btn').classList.remove('visible');
  // STEP2 に入る際はデータ未読込のためいったん非表示（データ読込完了時に再表示）
  if (n === 2) document.getElementById('scroll-to-next-btn').classList.remove('visible');
  // STEP3 に入る際は照合完了前なのでいったん非表示（aiRunMatching 完了時に再表示）
  if (n === 3) document.getElementById('scroll-to-next-btn').classList.remove('visible');
  [1,2,3,4].forEach(i => {{
    const stepEl = document.getElementById('ai-step-' + i);
    const panelEl = document.getElementById('ai-panel-' + i);
    const lineEl  = document.getElementById('ai-line-' + i);
    if (stepEl) {{
      stepEl.className = 'step' + (i === n ? ' active' : i < n ? ' done' : '');
    }}
    if (panelEl) panelEl.style.display = i === n ? 'block' : 'none';
    if (lineEl)  lineEl.className = 'step-line' + (i < n ? ' done' : '');
  }});
  // STEP 4 に進んだら集計を表示
  if (n === 4) aiShowAggregate();
  // ① STEP 1→2、② STEP 2→3、③ STEP 3→4 はセクション先頭へスクロール
  const aiSection = document.getElementById('s-ai');
  if (aiSection && n >= 2) {{
    setTimeout(() => {{
      aiSection.scrollIntoView({{ behavior: 'smooth', block: 'start' }});
    }}, 60);
  }}
}}

// ── STEP 2: 調達部 Excel の読み込み ──────────────────

function aiHandleDrop(e) {{
  e.preventDefault();
  e.stopPropagation();  // 体のondropへのバブリングを防ぎORIGINAL_FILE_BUFFERの上書きを防ぐ
  const zone = document.getElementById('ai-drop-zone');
  zone.classList.remove('dragover');
  const file = e.dataTransfer.files[0];
  if (file) aiLoadFile(file);
}}

function aiLoadFile(file) {{
  if (!file) return;
  if (typeof XLSX === 'undefined') {{ alert('SheetJS が読み込まれていません'); return; }}
  const reader = new FileReader();
  reader.onload = ev => {{
    try {{
      // xlsm/VBA ファイルはスタイル読み込みでクラッシュするためフォールバック
      let wb;
      try {{ wb = XLSX.read(new Uint8Array(ev.target.result), {{type:'array', cellStyles: true, bookVBA: false}}); }}
      catch(e1) {{ wb = XLSX.read(new Uint8Array(ev.target.result), {{type:'array', cellStyles: false, bookVBA: false}}); }}

      let rows = [], usedSheets = [], rawTotal = 0, detectedCols = [];
      let renbanColName = null;  // 連番列の列名（STEP2診断・STEP3フィルター共有）
      const hikakuZeroRenbans = new Set();  // BZ/CA=0だった連番を記録（クロスシート除外用）

      // サマリー系・空シートはスキップ（明細データなし）
      const SKIP_SHEET_RE = /^(工事概要|集計表|比較表|Sheet\d*|シート\d*|目次|表紙|仕様書|凡例)$/;

      for (const sn of wb.SheetNames) {{
        const ws = wb.Sheets[sn];
        if (!ws['!ref']) continue;
        if (SKIP_SHEET_RE.test(sn.trim())) continue;

        // 生の2次元配列で取得（header:1 = 行番号ヘッダーなし・配列モード）
        const raw2d = XLSX.utils.sheet_to_json(ws, {{header: 1, defval: null, raw: true}});
        rawTotal += raw2d.length;
        if (raw2d.length === 0) continue;

        // ── 結合セルを展開（SheetJS は先頭セルにしか値を入れないため右・下方向へ伝播）──
        const merges = ws['!merges'] || [];
        for (const m of merges) {{
          const baseVal = raw2d[m.s.r] ? raw2d[m.s.r][m.s.c] : null;
          for (let ri = m.s.r; ri <= m.e.r; ri++) {{
            if (!raw2d[ri]) continue;
            for (let ci = m.s.c; ci <= m.e.c; ci++) {{
              if (raw2d[ri][ci] == null) raw2d[ri][ci] = baseVal;
            }}
          }}
        }}

        // ── ヘッダー行を自動検出 ──
        // パス1: 強い一致 ── 名称系列 AND 連番/数量系列の両方を持つ行（誤検知防止）
        // パス2: 弱い一致 ── HDR_KW に該当するセルを含む行（元の動作）
        // パス3: 最後手段 ── 文字列セルが3個以上ある最初の行
        const HDR_KW = /名称|品名|品目|数量|単位|単価|金額|連番|摘要|規格|仕様|通番|No[^a-z]|番号/;
        const HDR_NAME_KW = /名称|品名|品目名/;
        const HDR_ID_KW   = /連番|通番|番号|No[^a-z]/;
        const HDR_QTY_KW  = /^数量$|見積.*数量/;
        let hdrIdx = -1;
        // パス1: 強い一致
        for (let i = 0; i < Math.min(40, raw2d.length); i++) {{
          const cells = (raw2d[i] || []).filter(v => typeof v === 'string' && v.trim().length > 0);
          if (cells.length >= 3
              && cells.some(v => HDR_NAME_KW.test(v))
              && cells.some(v => HDR_ID_KW.test(v) || HDR_QTY_KW.test(v))) {{
            hdrIdx = i; break;
          }}
        }}
        // パス2: 弱い一致
        if (hdrIdx === -1) {{
          for (let i = 0; i < Math.min(40, raw2d.length); i++) {{
            const cells = (raw2d[i] || []).filter(v => typeof v === 'string' && v.trim().length > 0);
            if (cells.length >= 3 && cells.some(v => HDR_KW.test(v))) {{ hdrIdx = i; break; }}
          }}
        }}
        // パス3: 最後手段
        if (hdrIdx === -1) {{
          for (let i = 0; i < Math.min(40, raw2d.length); i++) {{
            const strCnt = (raw2d[i] || []).filter(v => typeof v === 'string' && v.trim().length > 0).length;
            if (strCnt >= 3) {{ hdrIdx = i; break; }}
          }}
        }}
        if (hdrIdx === -1) continue;

        // ── 2行ヘッダー判定 ──
        // ・右端にある比較列の数値に誤反応しないよう「最初の20列」のみ確認
        // ・サブヘッダーキーワード（数量/単価/金額/科目/細目）が含まれれば確実にサブヘッダー
        const nextRow = raw2d[hdrIdx + 1] || [];
        const SUB_KW  = /数量|単価|金額|科目|細目|種別|区分/;
        const next20  = nextRow.slice(0, 20);
        const next20HasNum = next20.some(v => typeof v === 'number');
        const next20HasSubHdr = next20.filter(v => typeof v === 'string' && v.trim()).some(v => SUB_KW.test(v));
        const nextIsData = next20HasNum && !next20HasSubHdr;
        const dataStart  = hdrIdx + (nextIsData ? 1 : 2);

        // ── 列名を正規化するヘルパー（改行・制御文字除去）──
        const normHdr = v => v != null ? String(v).replace(/[\\n\\r\\t]/g, '').trim() : '';

        // ── 列名を結合（例: 「見積原価」+「数量」→「見積原価数量」）──
        const row1 = raw2d[hdrIdx] || [];
        const row2 = nextIsData ? [] : nextRow;
        const colNames = row1.map((v, ci) => {{
          const h1 = normHdr(v);
          const h2 = normHdr(row2[ci]);
          if (h1 && h2 && h2 !== h1) return h1 + h2;
          return h1 || h2;
        }});
        detectedCols = colNames.filter(Boolean);

        // ── 列インデックスを取得するヘルパー ──
        const findCol = (...pats) => {{
          for (const p of pats) {{
            const re = new RegExp(p);
            const idx = colNames.findIndex(c => c && re.test(c));
            if (idx >= 0) return idx;
          }}
          return -1;
        }};
        // 同名ヘッダーが複数ある場合、実データのある列を優先して返す
        const findColWithData = (...pats) => {{
          for (const p of pats) {{
            const re = new RegExp(p);
            const cands = [];
            colNames.forEach((c, i) => {{ if (c && re.test(c)) cands.push(i); }});
            if (cands.length === 1) return cands[0];
            if (cands.length > 1) {{
              for (const ci of cands) {{
                for (let di = dataStart; di < Math.min(dataStart + 20, raw2d.length); di++) {{
                  const v = (raw2d[di] || [])[ci];
                  if (typeof v === 'number' && v !== 0) return ci;
                }}
              }}
              return cands[0];
            }}
          }}
          return -1;
        }};

        // 各列のインデックスを優先度順で解決
        const nameIdx   = findCol('名称下段', '品名下', '品目名称', '名称下');
        const jodanIdx  = findCol('名称上段', '品名上', '名称上');
        const tek1Idx   = findCol('摘要１', '摘要1', '仕様１', '仕様1', '摘要');
        const tek2Idx   = findCol('摘要２', '摘要2', '仕様２', '仕様2');
        const unitIdx   = findCol('単位');
        const qtyIdx    = findColWithData('見積原価数量', '見積数量', '数量');
        let priceIdx    = findColWithData('法定福利費含む単価', '見積原価単価', '見積単価', '単価');
        let amtIdx      = findColWithData('法定福利費含む金額', '見積原価金額', '見積金額', '金額');

        // ── 見積比較表形式を検出（通連番+連番があり、BZ/CA列に法定福利費列が存在）──
        // このフォーマットは複数ベンダーを横並びにした比較表。ユーザー指定通り
        // BZ(77)=法定福利費含む単価, CA(78)=法定福利費含む金額 を強制使用する。
        // ※ colNames[77/78] は改行文字を含む場合があるため replace で除去して検査
        const _c77 = (colNames[77] || '').replace(/[\n\r\s]/g, '');
        const _c78 = (colNames[78] || '').replace(/[\n\r\s]/g, '');
        const isHikakuHyo = colNames[0] === '通連番' && colNames[1] === '連番' &&
            (_c77.includes('法定福利費') || _c77.includes('法定福利費含む単価')) &&
            (_c78.includes('法定福利費') || _c78.includes('法定福利費含む金額'));
        if (isHikakuHyo) {{
          priceIdx = 77;  // BZ列: 常にデフォルト使用（isHikakuHyo条件がcol 77/78を保証）
          amtIdx   = 78;  // CA列: 常にデフォルト使用
        }}

        // ── 協力会社列を多段階で検出 ──
        // 共通除外パターン（金額・単価・合計などは会社名列ではない）
        const vendorNumExclude = /金額|取極|単価|合計|予算|原価|差額|率|数量|未取極/;
        // 戦略1: 完全一致（「協力会社取極め金額」などの数値列を除外）
        // 戦略2: ヘッダー行の上の行群から会社名を列グループとして抽出
        const vendorIdx = (() => {{
          // 完全一致
          const exactKeys = ['協力会社', '協力会社名', '業者名', '発注先', '会社名', 'vendor'];
          for (const k of exactKeys) {{
            const i = colNames.findIndex(c => normHdr(c) === k);
            if (i >= 0) return i;
          }}
          // 前方一致（金額系除外）
          for (const k of ['協力会社', '業者', '発注先']) {{
            const i = colNames.findIndex(c => c && c.startsWith(k) && !vendorNumExclude.test(c));
            if (i >= 0) return i;
          }}
          // 部分一致: '協力会社名'を含む列（原価設定協力会社名 等）
          const nameSubMatch = colNames.findIndex(c => c && c.includes('協力会社名'));
          if (nameSubMatch >= 0) return nameSubMatch;
          return -1;
        }})();

        // ── 列グループ→会社名マップ（行ヘッダー型ファイル対応）──
        // hdrIdx より前の行（最大5行分）をスキャンし、会社名らしき文字列が入った
        // セルの列インデックスを記録。データ行でその列に金額がある場合にその会社名を返す。
        // 棟名・階数・場所系の除外パターン（会社名と誤認しないよう）
        const vendorBldgExclude = /棟$|^外部$|^共用$|^全体$|^合計$|^小計$|[0-9]+F$|^[A-Z]{{1,3}}[0-9]|^備考$|^エリア$|^ゾーン/;
        // 見積比較表ファイルで「会社名」「担当者」等のラベルを会社名と誤認しないよう除外
        const vendorLabelExclude = /^(会社名|担当者|提出日|NET提示金額|合計金額|端数値引|法定福利費|NETに含む|含む|未取極|備考|合計|小計)$/;
        const vendorColMap = {{}};  // colIdx → vendorName
        const vendorGroups = {{}};  // vendorName → {{qtyCol, priceCol, amtCol}}（複数ベンダー列型）
        // 見積比較表形式はベンダー列マップ不要（BZ/CA固定使用 + sheetVendor で会社名取得）
        if (!isHikakuHyo) {{
          for (let ri = 0; ri < hdrIdx; ri++) {{
            const scanRow = raw2d[ri] || [];
            for (let ci = 0; ci < scanRow.length; ci++) {{
              const v = scanRow[ci];
              if (v == null || typeof v !== 'string') continue;
              const s = v.trim();
              // 2〜30文字・金額系除外・棟名除外・ラベル除外・数字始まり除外
              if (s.length >= 2 && s.length <= 30
                  && !vendorNumExclude.test(s)
                  && !vendorBldgExclude.test(s)
                  && !vendorLabelExclude.test(s)
                  && !/^[0-9]/.test(s)
                  && !/^[A-Z]{{2,}}$/.test(s)) {{
                // その列と後ろ3列に同じ会社名を割り当て
                const cleanName = s.replace(/[（(].*$/, '').trim();
                if (cleanName.length >= 2 && !vendorBldgExclude.test(cleanName) && !vendorLabelExclude.test(cleanName)) {{
                  for (let dc = 0; dc <= 3; dc++) {{
                    if (!vendorColMap[ci + dc]) vendorColMap[ci + dc] = cleanName;
                  }}
                  // 最初の出現位置をqty列として登録（+0=数量, +1=単価, +2=金額）
                  if (!vendorGroups[cleanName]) {{
                    vendorGroups[cleanName] = {{ qtyCol: ci, priceCol: ci + 1, amtCol: ci + 2 }};
                  }}
                }}
              }}
            }}
          }}
        }}

        // ── シートレベルの会社名を検出（見積比較表形式）──
        // 見積比較表形式（isHikakuHyo）:
        //   ① SheetJS ワークシートオブジェクトから BY〜CB列(col 76〜79)のrow0を直接参照
        //      （raw2d + merge展開に依存しない最も確実な方法）
        //   ② フォールバック: raw2d のmerge展開済みデータからもスキャン
        // 通常形式: 「会社名」ラベル直後の最大3セルのみ確認（遠いグループへの誤検出を防止）
        let sheetVendor = '';
        if (isHikakuHyo) {{
          // ① 直接セル参照: row=0, col=priceIdx-1(BY=76) 〜 priceIdx+2(CB=79)
          for (let ci = priceIdx - 1; ci <= priceIdx + 2 && !sheetVendor; ci++) {{
            const cellKey = XLSX.utils.encode_cell({{r: 0, c: ci}});
            const cell = ws[cellKey];
            if (!cell || cell.v == null) continue;
            const v = String(cell.v).trim();
            if (v && !vendorLabelExclude.test(v) && !vendorNumExclude.test(v)
                && !/^[0-9]/.test(v) && v.length >= 3) {{
              sheetVendor = v;
            }}
          }}
          // ② フォールバック: raw2d merge展開後データからもスキャン
          if (!sheetVendor && hdrIdx > 0) {{
            const svMin = Math.max(0, priceIdx - 1);
            const svMax = Math.min((raw2d[0] || []).length - 1, priceIdx + 2);
            outerSV:
            for (let ri = 0; ri < hdrIdx; ri++) {{
              const row = raw2d[ri] || [];
              for (let ci = svMin; ci <= svMax; ci++) {{
                const v = String(row[ci] || '').trim();
                if (v && !vendorLabelExclude.test(v) && !vendorNumExclude.test(v)
                    && !/^[0-9]/.test(v) && v.length >= 3) {{
                  sheetVendor = v; break outerSV;
                }}
              }}
            }}
          }}
        }} else if (priceIdx >= 0 && hdrIdx > 0) {{
          const svMin = Math.max(0, priceIdx - 12);
          const svMax = Math.min((raw2d[0] || []).length - 1, priceIdx + 12);
          outerSV:
          for (let ri = 0; ri < hdrIdx; ri++) {{
            const row = raw2d[ri] || [];
            // ① 「会社名」ラベルを探してその直後3セルのみ確認（遠いグループへの誤検出を防止）
            for (let ci = svMin; ci <= svMax; ci++) {{
              if (String(row[ci] || '').trim() === '会社名') {{
                for (let ni = ci + 1; ni <= Math.min(ci + 3, row.length - 1); ni++) {{
                  const v = String(row[ni] || '').trim();
                  if (v && !vendorLabelExclude.test(v) && !vendorNumExclude.test(v) && !/^[0-9]/.test(v)) {{
                    sheetVendor = v; break outerSV;
                  }}
                }}
              }}
            }}
            // ② フォールバック: priceIdx の1〜3列前に会社名らしき文字列
            if (!sheetVendor) {{
              for (let offset = 1; offset <= 3; offset++) {{
                const ci = priceIdx - offset;
                if (ci < 0) continue;
                const v = String(row[ci] || '').trim();
                if (v && !vendorLabelExclude.test(v) && !vendorNumExclude.test(v)
                    && !/^[0-9]/.test(v) && v.length >= 3) {{
                  sheetVendor = v; break outerSV;
                }}
              }}
            }}
          }}
        }}

        const touIdx    = findCol('棟', '棟名', '建物名', '建物', 'building');
        // ── 連番・通連番列の検出 ──
        // 見積比較表（isHikakuHyo）の場合:
        //   col 0 = '通連番'（作業所対応キー）、col 1 = '連番'（業者内部番号 or 作業所連番）
        //   通連番 に実データがある → 通連番を renbanIdx として使用
        //   通連番 が全空 → col 1 の '連番' を使用
        //     ※ '連番' はシートによって「作業所連番」か「業者内部番号」のどちらかのケースがある。
        //        誤一致防止のため、照合時は名称トークン一致を条件に連番ボーナスを適用
        //        （aiRunMatching の isRenbanTrusted / trustedHikakuSheets で対応）
        let renbanIdx;
        if (isHikakuHyo) {{
          // 通連番（col 0）に1件でもデータがあれば優先、なければ連番（col 1）を使用
          let tsurenbanHasData = false;
          const _rng = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null;
          const _maxR = _rng ? Math.min(_rng.e.r + 1, dataStart + 500) : dataStart + 500;
          for (let ri = dataStart; ri < _maxR; ri++) {{
            const cell = ws[XLSX.utils.encode_cell({{r: ri, c: 0}})];
            if (cell && cell.v != null && String(cell.v).trim() !== '') {{ tsurenbanHasData = true; break; }}
          }}
          renbanIdx = tsurenbanHasData ? 0 : 1;  // 通連番あり→col0（通連番）、全空→col1（連番）
        }} else {{
          renbanIdx = findCol(
            '^連番$',                                   // 最優先: 完全一致「連番」
            '^通番$', '^番号$',                         // 完全一致
            '^No\\.?$', '^No\\.$', '^№$',              // No. / №
            '^通連番$',                                 // 通連番（連番列がない場合のフォールバック）
            '連番', '通番'                              // 部分一致（最低優先）
          );
        }}
        // 連番列の実際の列名を保存（STEP2診断表示用）
        renbanColName = renbanIdx >= 0 ? (colNames[renbanIdx] || '列' + renbanIdx) : null;
        // 名称下段が見つからなければ名称系の最初の列にフォールバック
        const nameFinal = nameIdx >= 0 ? nameIdx
                        : findCol('名称', '品名', '品目', '内容', '明細', '項目');

        // 合計・集計行を示す名称キーワード
        const sumNameRe = /^(合計|小計|計|総計|grand.?total|sub.?total)$/i;

        // ── セル色によるグレーアウト判定（全列インデックス確定後に定義）──
        // cellStyles:true で読んだ場合のみ有効。セルオブジェクトが存在しない/スタイルなしは false。
        const GRAY_RGB = /^(D9D9D9|C0C0C0|BFBFBF|A6A6A6|808080|969696|B2B2B2|AEAAAA|A5A5A5|7F7F7F)$/;
        const isCellGray = cell => {{
          if (!cell || !cell.s) return false;
          const fg = cell.s.fgColor;
          if (!fg) return false;
          if (fg.theme === 0 && typeof fg.tint === 'number' && fg.tint < 0) return true;
          if (fg.rgb) {{
            const rgb = fg.rgb.toUpperCase().replace(/^FF(?=[0-9A-F]{{6}}$)/, '');
            return GRAY_RGB.test(rgb);
          }}
          return false;
        }};
        // 名称列・金額列・行頭の列のどれかがグレーなら行全体をグレーとみなす
        const checkGrayCols = [nameFinal, amtIdx, 0, 1, 2].filter(c => c >= 0);
        const isRowGrayed = rowIdx => checkGrayCols.some(ci =>
          isCellGray(ws[XLSX.utils.encode_cell({{r: rowIdx, c: ci}})])
        );

        // ── データ行を抽出（シートごとのローカル配列 → 後でグローバル rows に統合）──
        let sheetRows = [];
        let lastChyoutatsuParentIdx = -1;  // サブ行の摘要を付加する親行インデックス

        // 連番を文字列として取得（Excel数値 5 / 5.0 / "5" → "5" に正規化）
        const normRenbanVal = v => {{
          if (v == null) return null;
          const s = String(v).trim();
          if (s === '') return null;
          const n = Number(s);
          return isNaN(n) ? s : String(Math.round(n));
        }};
        const toNum = v => {{ const n = parseFloat(String(v ?? '').replace(/[,¥\\s]/g, '')); return isNaN(n) ? null : n; }};

        for (let i = dataStart; i < raw2d.length; i++) {{
          const r = raw2d[i] || [];

          // 全フィールドを先に読む（サブ行判定で摘要が必要なため）
          const nameStr   = nameFinal  >= 0 && r[nameFinal]  != null ? String(r[nameFinal]).trim()  : '';
          const jodanStr  = jodanIdx   >= 0 && r[jodanIdx]   != null ? String(r[jodanIdx]).trim()   : '';
          const tek1Str   = tek1Idx    >= 0 && r[tek1Idx]    != null ? String(r[tek1Idx]).trim()    : '';
          const tek2Str   = tek2Idx    >= 0 && r[tek2Idx]    != null ? String(r[tek2Idx]).trim()    : '';
          const unitStr   = unitIdx    >= 0 && r[unitIdx]    != null ? String(r[unitIdx]).trim()    : '';
          // 見積比較表形式（isHikakuHyo）: 協力会社名は常に三和シヤッター工業㈱を使用
          // 理由: 見積比較表のCA列（amtIdx）は三和シヤッター工業㈱の法定福利費含む金額列であり、
          // row0 の会社名が別会社（例: 鈴木シャッター）のシートでも照合対象は三和のみ。
          let vendorStr = isHikakuHyo
            ? '三和シヤッター工業㈱'
            : (vendorIdx >= 0 && r[vendorIdx] != null ? String(r[vendorIdx]).trim() : '');
          // フォールバック1: 直接列から取れない場合、列グループマップで推定（非比較表のみ）
          if (!isHikakuHyo && !vendorStr && Object.keys(vendorColMap).length > 0) {{
            for (let ci = 0; ci < r.length; ci++) {{
              if (r[ci] != null && typeof r[ci] === 'number' && r[ci] !== 0 && vendorColMap[ci]) {{
                vendorStr = vendorColMap[ci];
                break;
              }}
            }}
          }}
          // フォールバック2: シートレベルの会社名（非比較表の場合）
          if (!isHikakuHyo && !vendorStr && sheetVendor) vendorStr = sheetVendor;
          const touStr    = touIdx     >= 0 && r[touIdx]     != null ? String(r[touIdx]).trim()     : '';
          const qty   = toNum(qtyIdx   >= 0 ? r[qtyIdx]   : null);
          const price = toNum(priceIdx >= 0 ? r[priceIdx] : null);
          const amtRaw = amtIdx >= 0 ? r[amtIdx] : null;
          const amt   = toNum(amtRaw) ?? (qty != null && price != null ? qty * price : null);

          // ① 連番列あり、かつ連番が空 → サブ行（摘要のみ）として親行に追加
          if (renbanIdx >= 0) {{
            const rv = r[renbanIdx];
            if (rv == null || String(rv).trim() === '') {{
              if (lastChyoutatsuParentIdx >= 0 && (tek1Str || tek2Str)) {{
                sheetRows[lastChyoutatsuParentIdx].tekiyoPairs.push({{ t1: tek1Str, t2: tek2Str }});
              }}
              continue;
            }}
          }}

          // ② 名称・数量・金額が全て空の行はスキップ
          if (!nameStr && qty == null && amt == null) continue;

          // ③ 名称が「合計」「小計」等の集計ラベルの行はスキップ
          if (nameStr && sumNameRe.test(nameStr)) continue;

          // ④ 見積比較表（isHikakuHyo）: CA列（amtIdx）が空欄の行はスキップ
          // 三和シヤッター工業㈱の法定福利費含む金額が入っている行のみ照合対象とする
          // ※ amtRaw == null はセルが空欄（三和の未提出行）、0 は単価・金額ゼロ行（照合対象外）
          if (isHikakuHyo && !amtRaw) {{
            continue;  // CA列が null・0・空欄の行はこのシートではスキップ
          }}

          const renbanStr = renbanIdx >= 0 ? normRenbanVal(r[renbanIdx]) : null;
          // ── 見積比較表（isHikakuHyo）用: 標準見積原価参照値 ──
          // qtyIdx の右隣（+1 = 単価列 = L列）・右々隣（+2 = 金額列 = M列）を genka 基準として読む。
          // price/amt は priceIdx/amtIdx（BZ/CA = 法定福利費含む単価/金額 = ベンダー見積）なので別に保持。
          const hikakuGenkaPrice = isHikakuHyo && qtyIdx >= 0
            ? toNum(r[qtyIdx + 1] ?? null) : undefined;
          const hikakuGenkaAmt   = isHikakuHyo && qtyIdx >= 0
            ? toNum(r[qtyIdx + 2] ?? null) : undefined;
          // ── 複数ベンダー列対応：ベンダーごとに別行を生成 ──
          // （例: トロイムqty=55.2行 + 三興qty=94.5行 → 細目の数量と照合して正しいベンダーを選択）
          const baseRowData = {{
            _row:         i + 1,
            renban:       renbanStr,
            grayed:       isRowGrayed(i),
            name:         nameStr   || null,
            jodan:        jodanStr  || null,
            tekiyo:       [tek1Str, tek2Str].filter(Boolean).join(' ') || null,
            tek1:         tek1Str   || null,
            tek2:         tek2Str   || null,
            tekiyoPairs:  (tek1Str || tek2Str) ? [{{ t1: tek1Str, t2: tek2Str }}] : [],
            unit:         unitStr   || null,
            tou:          touStr    || null,
            _isHikakuHyo: isHikakuHyo,  // 見積比較表フラグ
            _sheetSrc:    sn,            // シート名（シート単位の連番信頼性評価に使用）
            _raw:         r,
            genkaPrice:   hikakuGenkaPrice,  // 標準見積原価単価（isHikakuHyo のみ）
            genkaAmt:     hikakuGenkaAmt,    // 標準見積原価金額（isHikakuHyo のみ）
          }};
          const vEntries = Object.entries(vendorGroups);
          let vPushed = 0;
          if (vEntries.length > 1) {{
            for (const [vName, vCols] of vEntries) {{
              const vQty   = toNum(r[vCols.qtyCol]);
              const vPrice = toNum(r[vCols.priceCol]);
              const vAmt   = toNum(r[vCols.amtCol]) ?? (vQty != null && vPrice != null ? vQty * vPrice : null);
              if (vQty == null && vAmt == null) continue;  // このベンダーはこの行に値なし
              // genkaPrice/genkaAmt: 見積原価単価/金額（Excel col K/L の標準列値 = 見積超過判定の基準）
              // ※ price/amt はベンダー固有列（BN/BO等）に上書きされるため別フィールドで保持
              sheetRows.push({{ ...baseRowData, vendor: vName, qty: vQty, price: vPrice, amt: vAmt,
                               genkaPrice: price ?? null, genkaAmt: amt ?? null }});
              lastChyoutatsuParentIdx = sheetRows.length - 1;
              vPushed++;
            }}
          }}
          if (vPushed === 0) {{
            // 単一ベンダーまたはベンダー列なし → 従来の1行生成
            sheetRows.push({{ ...baseRowData, vendor: vendorStr || null, qty, price, amt }});
            lastChyoutatsuParentIdx = sheetRows.length - 1;
          }}
        }}

        // ④ 金額の外れ値除去：全行の中央値の10000倍超のみ合計行と判定して除外
        // 大型工事の費目は数千万〜数億円になるため閾値を10000倍に設定
        // ④ 金額の外れ値除去（シート単位）：中央値の10000倍超 → 合計行と判定して除外
        let filteredSheet = sheetRows;
        if (sheetRows.length > 3) {{
          const amts = sheetRows.map(r => r.amt || 0).filter(a => a > 0).sort((a,b) => a-b);
          const median = amts[Math.floor(amts.length / 2)] || 0;
          if (median > 0) filteredSheet = sheetRows.filter(r => (r.amt || 0) <= median * 10000);
        }}

        // ── 全シートのデータをグローバル rows に統合（マルチタブ対応）──
        if (filteredSheet.length > 0) {{
          rows.push(...filteredSheet);
          usedSheets.push(sn);
        }}
      }}
      const usedSheet = usedSheets.length > 0 ? usedSheets.join('、') : '';

      AI_CHYOUTATSU = rows;

      // ── ドロップゾーンを「読み込み済み」状態に更新 ──
      const zone = document.getElementById('ai-drop-zone');
      zone.classList.add('loaded');
      const diagMsg = rows.length === 0
        ? `<div style="font-size:11px;color:#bf5000;margin-top:6px">⚠ データ行を認識できませんでした。認識した列: ${{detectedCols.slice(0,12).join(' / ')}}（全${{rawTotal}}行）</div>`
        : '';
      zone.innerHTML = `
        <div class="ai-loaded-tag">✓ ${{file.name}}</div>
        <div style="font-size:12px;color:#2e6b3e;margin-bottom:2px">
          <b>${{rows.length}} 行</b>のデータを読み込みました
          <span style="color:#666;font-weight:400">（${{usedSheets.length > 1 ? usedSheets.length + ' シート統合' : 'シート: ' + usedSheet}} / 元の行数: ${{rawTotal}} 行）</span>
        </div>
        ${{diagMsg}}`;

      // ── 協力会社サマリーを描画 ──
      const vsEl = document.getElementById('ai-vendor-summary');
      const hikakuRows = rows.filter(r => r._isHikakuHyo);

      if (hikakuRows.length > 0) {{
        // ── 見積比較表（isHikakuHyo）: シート別 CA列（法定福利費含む金額）合計を表示 ──
        // CA列（col 78）は三和シヤッター工業㈱の法定福利費含む金額列
        const sheetAmtMap = {{}};
        const sheetOrder  = [];
        hikakuRows.forEach(r => {{
          const sn = r._sheetSrc || '（不明）';
          if (!sheetAmtMap[sn]) {{ sheetAmtMap[sn] = {{ amt: 0, cnt: 0 }}; sheetOrder.push(sn); }}
          if (r.amt != null) sheetAmtMap[sn].amt += r.amt;
          sheetAmtMap[sn].cnt++;
        }});

        const sanwaVendorName = '三和シヤッター工業㈱';
        const totalAmt    = sheetOrder.reduce((s, sn) => s + sheetAmtMap[sn].amt, 0);
        const totalCnt    = hikakuRows.length;
        const totalAmtStr = totalAmt > 0 ? fmt(Math.round(totalAmt)) + '&thinsp;円' : '—';

        const rowsHtml = sheetOrder.map(sn => {{
          const d = sheetAmtMap[sn];
          const amtStr = d.amt > 0 ? fmt(Math.round(d.amt)) + '&thinsp;円' : '—';
          return `<tr style="border-bottom:1px solid #e5e7eb">
            <td style="padding:5px 12px;font-size:12px;color:#374151">${{sn}}</td>
            <td style="padding:5px 12px;font-size:12px;text-align:right;font-family:monospace;color:#1e3a5f;font-weight:600">${{amtStr}}</td>
            <td style="padding:5px 12px;font-size:11px;text-align:center;color:#6b7280">${{d.cnt}}行</td>
          </tr>`;
        }}).join('');

        vsEl.innerHTML = `
          <div class="vendor-summary-wrap" style="max-width:680px">
            <div class="vendor-summary-label" style="margin-bottom:8px">
              協力会社：<strong>${{sanwaVendorName}}</strong>
              &ensp;—&ensp;シート別 CA列（法定福利費含む金額）合計（${{sheetOrder.length}}シート）
            </div>
            <table style="border-collapse:collapse;width:100%;background:#fff;border:1px solid #d1fae5;border-radius:6px;overflow:hidden">
              <thead>
                <tr style="background:#ecfdf5">
                  <th style="padding:7px 12px;text-align:left;font-size:12px;color:#065f46;border-bottom:2px solid #a7f3d0;font-weight:700">シート名</th>
                  <th style="padding:7px 12px;text-align:right;font-size:12px;color:#065f46;border-bottom:2px solid #a7f3d0;font-weight:700">CA列合計金額</th>
                  <th style="padding:7px 12px;text-align:center;font-size:12px;color:#065f46;border-bottom:2px solid #a7f3d0;font-weight:700">行数</th>
                </tr>
              </thead>
              <tbody>${{rowsHtml}}</tbody>
              <tfoot>
                <tr style="background:#ecfdf5;font-weight:700">
                  <td style="padding:7px 12px;font-size:12px;color:#065f46;border-top:2px solid #a7f3d0">合計</td>
                  <td style="padding:7px 12px;font-size:12px;text-align:right;font-family:monospace;color:#065f46;border-top:2px solid #a7f3d0">${{totalAmtStr}}</td>
                  <td style="padding:7px 12px;font-size:11px;text-align:center;color:#6b7280;border-top:2px solid #a7f3d0">${{totalCnt}}行</td>
                </tr>
              </tfoot>
            </table>
          </div>`;
        vsEl.style.display = 'block';

      }} else {{
        // ── 通常調達ファイル: 協力会社別サマリー ──
        // STEP1 で選択した整理科目・細目に対応するベンダーのみ表示する
        const vendorRows = rows.filter(r => r.vendor);
        if (vendorRows.length > 0) {{
          // ── STEP1 スコープに基づくベンダーフィルター（STEP3と同じ2段階ロジック）──
          const _s2VendorNames = [...new Set(rows.map(r => r.vendor).filter(Boolean))];
          let _s2TargetVendors = null;
          if (_s2VendorNames.length > 1 && DATA && AI_TARGET_SCI) {{
            const _normRb = v => {{ if (v == null) return null; const s = String(v).trim(); if (!s) return null; const n = Number(s); return isNaN(n) ? s : String(Math.round(n)); }};
            const _s2ScopePool = DATA.mitsumori.filter(r =>
              !r._hidden && r.sci === AI_TARGET_SCI && (!AI_TARGET_CDI || cdiMatches(r.cdi, AI_TARGET_CDI))
            );
            const _s2ScopeRenban = new Set(_s2ScopePool.map(r => _normRb(r.id)).filter(Boolean));
            // 手順①: 連番在圏率
            if (_s2ScopeRenban.size > 0) {{
              const _s2Frac = {{}};
              _s2VendorNames.forEach(v => {{
                const vR = rows.filter(r => r.vendor === v && r.renban != null);
                if (vR.length === 0) {{ _s2Frac[v] = null; return; }}
                _s2Frac[v] = vR.filter(r => _s2ScopeRenban.has(_normRb(r.renban))).length / vR.length;
              }});
              const _s2In  = _s2VendorNames.filter(v => _s2Frac[v] != null && _s2Frac[v] >= 0.5);
              const _s2No  = _s2VendorNames.filter(v => _s2Frac[v] == null);
              const _s2Out = _s2VendorNames.filter(v => _s2Frac[v] != null && _s2Frac[v] < 0.5);
              if (_s2In.length > 0 && _s2Out.length > 0) _s2TargetVendors = new Set([..._s2In, ..._s2No]);
            }}
            // 手順②: 金額比較フォールバック
            if (!_s2TargetVendors) {{
              const _s2ScopeTotal = _s2ScopePool.reduce((s, r) => s + (r.amt || 0), 0);
              if (_s2ScopeTotal > 0) {{
                const _s2VT = {{}};
                _s2VendorNames.forEach(v => {{ _s2VT[v] = rows.filter(r => r.vendor === v).reduce((s, r) => s + (r.amt || 0), 0); }});
                const _s2Sorted = [..._s2VendorNames].sort((a, b) => Math.abs(_s2VT[a] - _s2ScopeTotal) - Math.abs(_s2VT[b] - _s2ScopeTotal));
                const _d0 = Math.abs(_s2VT[_s2Sorted[0]] - _s2ScopeTotal);
                const _d1 = _s2Sorted.length > 1 ? Math.abs(_s2VT[_s2Sorted[1]] - _s2ScopeTotal) : Infinity;
                if (_d0 < _d1 * 0.5) _s2TargetVendors = new Set([_s2Sorted[0]]);
              }}
            }}
          }}
          // フィルター適用（対象外ベンダーをサマリーから除外）
          const _s2Rows = (_s2TargetVendors && _s2TargetVendors.size < _s2VendorNames.length)
            ? rows.filter(r => !r.vendor || _s2TargetVendors.has(r.vendor))
            : rows;
          const vmap = {{}};
          _s2Rows.forEach(r => {{
            const v = r.vendor || '（不明）';
            if (!vmap[v]) vmap[v] = {{ amt: 0, cnt: 0, tous: new Set() }};
            if (r.amt != null) vmap[v].amt += r.amt;
            vmap[v].cnt++;
            if (r.tou) vmap[v].tous.add(r.tou);
          }});
          const vendors = Object.keys(vmap);
          const thCells = vendors.map(v => `<th>${{v}}</th>`).join('');
          const tdCells = vendors.map(v => {{
            const d = vmap[v];
            const amtStr = d.amt > 0 ? fmt(Math.round(d.amt)) + '&thinsp;円' : '—';
            return `<td>
              <div class="vs-qty">${{amtStr}}</div>
              <div class="vs-rows">${{d.cnt}}行</div>
            </td>`;
          }}).join('');
          vsEl.innerHTML = `
            <div class="vendor-summary-wrap">
              <div class="vendor-summary-label">協力会社別 金額・棟サマリー（${{vendors.length}}社）</div>
              <table class="vendor-summary-table">
                <thead><tr>${{thCells}}</tr></thead>
                <tbody><tr>${{tdCells}}</tr></tbody>
              </table>
            </div>`;
          vsEl.style.display = 'block';
        }} else {{
          vsEl.style.display = 'none';
          vsEl.innerHTML = '';
        }}
      }}

      // ── プレビューテーブルを描画 ──
      const grayCnt   = rows.filter(r => r.grayed).length;
      const renbanCnt = rows.filter(r => r.renban != null).length;
      // 分割発注（複数ベンダー）行の連番を特定
      const renbanVendorCounts = {{}};
      rows.forEach(r => {{
        if (r.renban && r.vendor) {{
          if (!renbanVendorCounts[r.renban]) renbanVendorCounts[r.renban] = new Set();
          renbanVendorCounts[r.renban].add(r.vendor);
        }}
      }});
      const splitOrderRenban = Object.entries(renbanVendorCounts).filter(([, vs]) => vs.size > 1);
      const grayNoteEl = document.getElementById('ai-gray-note');
      if (grayNoteEl) {{
        const parts = [];
        if (grayCnt > 0)
          parts.push(`グレー塗りつぶし ${{grayCnt}} 件を検出（STEP 3の照合対象に含む）`);
        if (renbanColName)
          parts.push(`連番列「${{renbanColName}}」を検出（${{renbanCnt}} 件 / STEP 3フィルターに使用）`);
        else
          parts.push(`連番列が未検出のため照合フィルターには名称スコアを使用`);
        if (splitOrderRenban.length > 0) {{
          const splitDetail = splitOrderRenban.slice(0, 5).map(([rb, vs]) =>
            `連番${{rb}}: ${{[...vs].join('／')}}`).join('、') +
            (splitOrderRenban.length > 5 ? `他${{splitOrderRenban.length - 5}}件` : '');
          parts.push(`⚡ 分割発注検出（${{splitOrderRenban.length}} 連番に複数協力会社）: ${{splitDetail}}`);
        }}
        // 見積比較表（isHikakuHyo）: シート別行数 / 通常調達: 協力会社別行数
        const _hikakuRowsNote = rows.filter(r => r._isHikakuHyo);
        if (_hikakuRowsNote.length > 0) {{
          const sheetCntMap = {{}};
          const sheetCntOrder = [];
          _hikakuRowsNote.forEach(r => {{
            const sn = r._sheetSrc || '（不明）';
            if (!sheetCntMap[sn]) {{ sheetCntMap[sn] = 0; sheetCntOrder.push(sn); }}
            sheetCntMap[sn]++;
          }});
          parts.push(`シート別行数: ${{sheetCntOrder.map(sn => `${{sn}} ${{sheetCntMap[sn]}}行`).join(' / ')}}`);
        }} else {{
          const vendorRowCounts = {{}};
          rows.forEach(r => {{ if (r.vendor) {{ vendorRowCounts[r.vendor] = (vendorRowCounts[r.vendor] || 0) + 1; }} }});
          const vcEntries = Object.entries(vendorRowCounts);
          if (vcEntries.length > 0) {{
            parts.push(`協力会社別行数: ${{vcEntries.map(([v,c]) => `${{v}} ${{c}}行`).join(' / ')}}`);
          }}
        }}
        grayNoteEl.style.display = '';
        grayNoteEl.innerHTML = parts.map(p => `<div>${{p}}</div>`).join('');
      }}

      // プレビュー：全行表示
      const previewRows = rows;
      const totalAmt = rows.reduce((s, r) => s + (r.amt || 0), 0);
      let h = '';
      const SEP_C = `<div style="height:1px;background:#efefef;margin:2px 0"></div>`;
      previewRows.forEach((r, idx) => {{
        // 摘要ペアを全件縦積み表示
        const pairs2 = (r.tekiyoPairs && r.tekiyoPairs.length)
          ? r.tekiyoPairs
          : (r.tek1 || r.tek2 ? [{{t1: r.tek1 || '', t2: r.tek2 || ''}}] : [{{t1: '', t2: ''}}]);
        const tek1Disp = pairs2.map(p => `<div style="line-height:1.5">${{p.t1 || ''}}</div>`).join(SEP_C);
        const tek2Disp = pairs2.map(p => `<div style="line-height:1.5">${{p.t2 || ''}}</div>`).join(SEP_C);

        if (r.grayed) {{
          h += `<tr style="background:#f0f0f0">
            <td class="muted" style="vertical-align:top">${{r.renban ?? '—'}}</td>
            <td style="font-size:11px;color:#888;vertical-align:top">${{r.jodan ?? ''}}</td>
            <td class="tbl-name" style="vertical-align:top">
              ${{r.name ?? '—'}}
              <span style="font-size:10px;background:#d9d9d9;color:#555;padding:1px 5px;
                border-radius:3px;margin-left:5px;font-weight:600">グレー</span>
            </td>
            <td style="font-size:11px;color:#888;max-width:200px;vertical-align:top">${{tek1Disp}}</td>
            <td style="font-size:11px;color:#888;max-width:200px;vertical-align:top">${{tek2Disp}}</td>
            <td class="r" style="vertical-align:top">${{r.price != null ? fmt(r.price) : '—'}}</td>
            <td class="r" style="vertical-align:top">${{r.qty ?? '—'}}</td>
            <td class="r tbl-amt" style="vertical-align:top">${{r.amt != null ? fmt(r.amt) : '—'}}</td>
            <td style="font-size:11px;color:#555;vertical-align:top">${{r.vendor ?? '—'}}</td>
          </tr>`;
        }} else {{
          h += `<tr>
            <td class="muted" style="vertical-align:top">${{r.renban ?? '—'}}</td>
            <td style="font-size:11px;color:#888;vertical-align:top">${{r.jodan ?? ''}}</td>
            <td class="tbl-name" style="vertical-align:top">${{r.name ?? '—'}}</td>
            <td style="font-size:11px;color:#888;max-width:200px;vertical-align:top">${{tek1Disp}}</td>
            <td style="font-size:11px;color:#888;max-width:200px;vertical-align:top">${{tek2Disp}}</td>
            <td class="r" style="vertical-align:top">${{r.price != null ? fmt(r.price) : '—'}}</td>
            <td class="r" style="vertical-align:top">${{r.qty ?? '—'}}</td>
            <td class="r tbl-amt" style="vertical-align:top">${{r.amt != null ? fmt(r.amt) : '—'}}</td>
            <td style="font-size:11px;color:#555;vertical-align:top">${{r.vendor ?? '—'}}</td>
          </tr>`;
        }}
      }});
      h += `<tr style="border-top:2px solid var(--tc-border);background:var(--tc-surface)">
        <td class="muted"></td>
        <td colspan="4" style="font-size:12px;font-weight:700;color:var(--tc-dark);text-align:right;padding-right:8px">合計金額（全${{rows.length}}行）</td>
        <td></td>
        <td></td>
        <td class="r tbl-amt" style="font-weight:700">${{fmt(totalAmt)}}</td>
        <td></td>
      </tr>`;
      document.getElementById('ai-tbody-chyoutatsu').innerHTML = h;
      document.getElementById('ai-chyoutatsu-preview').style.display = rows.length > 0 ? 'block' : 'none';
      document.getElementById('ai-step2-next').disabled = rows.length === 0;
      // STEP2 データ読み込み完了 → スクロールダウンボタンを表示
      document.getElementById('scroll-to-next-btn').classList.toggle('visible', rows.length > 0);

    }} catch(err) {{
      alert('読み込みエラー: ' + err.message);
    }}
  }};
  reader.readAsArrayBuffer(file);
}}

// ── STEP 3: 照合ロジック ──────────────────────────────

// ── 7項目スコア算出（共通ヘルパー）──────────────────────────
// 採点基準: 名称上段35 + 名称下段30 + 摘要1 20 + 摘要2 10 + 単位2 + 数量1 + 金額2 = 最大100点
// ※ 協力会社名は見積側に対応フィールドなしのためスコア外（結果表示のみ）
// ※ aggAmt: 連番合計金額（分割発注対応。指定時は個別行のamtの代わりに使用）
function calcMatchScore(cRow, mRow, aggAmt = null) {{
  let score = 0;

  // 照合優先順位: 名称上段 > 名称下段 > 摘要１ > 摘要２ >> 単位 > 数量 > 金額
  // （金額・数量は参考値。テキスト4項目が一致する行が確実に勝つよう重み設計）

  // ① 名称（上段） — 35点 ★最重要: 品番・場所等の主識別子
  const cJodan = normText(cRow.jodan || '');
  const mJodan = normText(mRow.jodan || '');
  if (cJodan && mJodan) {{
    if (cJodan === mJodan || cJodan.includes(mJodan) || mJodan.includes(cJodan)) score += 35;
    else {{
      const ct = cJodan.split(/\s+/), mt = mJodan.split(/\s+/);
      const hit = ct.filter(t => t.length > 1 && mt.some(m => m.includes(t) || t.includes(m)));
      score += Math.round(35 * hit.length / Math.max(ct.length, mt.length, 1));
    }}
  }}

  // ② 名称（下段） — 30点
  const cName = normText(cRow.name || '');
  const mName = normText(mRow.name || '');
  if (cName && mName) {{
    if (cName === mName || cName.includes(mName) || mName.includes(cName)) score += 30;
    else {{
      const ct = cName.split(/\s+/), mt = mName.split(/\s+/);
      const hit = ct.filter(t => t.length > 1 && mt.some(m => m.includes(t) || t.includes(m)));
      score += Math.round(30 * hit.length / Math.max(ct.length, mt.length, 1));
    }}
  }}

  // ③ 摘要１ — 20点
  const cTek1 = normText(cRow.tek1 || cRow.tekiyo || '');
  const mTek1 = normText(
    (mRow.tekiyoPairs && mRow.tekiyoPairs.length) ? mRow.tekiyoPairs[0].t1 : (mRow.tekiyo || '')
  );
  if (cTek1 && mTek1) {{
    if (cTek1 === mTek1 || cTek1.includes(mTek1) || mTek1.includes(cTek1)) score += 20;
    else if (cTek1.length >= 4 && mTek1.length >= 4 &&
             cTek1.substring(0, 4) === mTek1.substring(0, 4)) score += 10;
  }}

  // ④ 摘要２ — 10点
  const cTek2 = normText(cRow.tek2 || '');
  const mTek2 = normText(
    (mRow.tekiyoPairs && mRow.tekiyoPairs.length) ? mRow.tekiyoPairs[0].t2 : ''
  );
  if (cTek2 && mTek2) {{
    if (cTek2 === mTek2 || cTek2.includes(mTek2) || mTek2.includes(cTek2)) score += 10;
  }}

  // ⑤ 単位 — 2点（表記ゆれ吸収済み完全一致）
  const cUnit = normUnit(cRow.unit || '');
  const mUnit = normUnit(mRow.unit || '');
  if (cUnit && mUnit) {{
    if (cUnit === mUnit) score += 2;
  }}

  // ⑥ 見積原価数量 — 1点（参考値）
  const cQty = cRow.qty, mQty = mRow.qty;
  if (cQty != null && mQty != null && mQty !== 0) {{
    const d = Math.abs(cQty - mQty) / Math.max(Math.abs(mQty), 0.0001);
    if (d < 0.001)      score += 1;
  }}

  // ⑦ 見積原価金額 — 2点（参考値。連番一致時は aggAmt=連番合計金額 を優先使用）
  const cAmt = cRow.amt || 0;
  const mAmtForScore = aggAmt != null ? aggAmt : (mRow.amt || 0);
  if (cAmt && mAmtForScore) {{
    const d = Math.abs(cAmt - mAmtForScore) / Math.max(cAmt, 0.0001);
    if (d < 0.001)      score += 2;
    else if (d < 0.05)  score += 1;
  }}

  // ⑧ 協力会社名 — 見積側に対応フィールドなし（スコア外・結果表示のみ）

  return score; // 最大 100（①35+②30+③20+④10+⑤2+⑥1+⑦2）
}}

function aiRunMatching() {{
  const sci = AI_TARGET_SCI;
  const cdi = AI_TARGET_CDI;

  // 見積データ側：照合候補プール
  // 未消し込み・分割未発注残り・分割発注済み をすべて照合対象に含める
  const targets = DATA.mitsumori.filter(r =>
    !r._hidden &&
    r.sci === sci &&
    (r.status === '未消し込み' || r.status === '分割未発注残り' || r.status === '分割発注済み') &&
    (!cdi || cdiMatches(r.cdi, cdi))
  );
  // 既消し込み行プール（グレー＝消し込み済みのみ）★ 非表示行除外
  const alreadyDone = DATA.mitsumori.filter(r =>
    !r._hidden &&
    r.sci === sci &&
    r.status === '消し込み済み' &&
    (!cdi || cdiMatches(r.cdi, cdi))
  );
  const alreadyDoneExact = DATA.mitsumori.filter(r =>
    !r._hidden &&
    r.sci === sci &&
    r.status === '消し込み済み' &&
    (!cdi || normCdiVal(r.cdi) === normCdiVal(cdi))
  );
  const alreadyDoneAll = DATA.mitsumori.filter(r =>
    !r._hidden &&
    r.sci === sci && r.status === '消し込み済み'
  );

  let allChyoutatsu = (AI_CHYOUTATSU || []).slice();

  // ── スコープフィルター：STEP1の整理科目・細目に関連しない調達行を除外 ──
  // scopePool: 選択細目の可視行のみ（非表示行を除外）
  const scopePool = DATA.mitsumori.filter(r =>
    !r._hidden &&
    r.sci === sci && (!cdi || cdiMatches(r.cdi, cdi))
  );
  const SCOPE_THRESHOLD = 20;  // これ未満は無関係とみなし除外
  const outOfScopeRows = [];   // スコープ外（STEP1の科目・細目と無関係）
  const extraRenbanCdis = new Set(); // 異なるベース細目（自動スコープ拡張用）
  const selBase = cdi ? normCdiVal(cdi).split('-')[0] : ''; // 例: "01", "70"

  // 連番の正規化ヘルパー（Excel数値 5 / 5.0 / "5" → "5"）
  const normRenban = v => {{
    if (v == null) return null;
    const s = String(v).trim();
    if (s === '') return null;
    const n = Number(s);
    return isNaN(n) ? s : String(Math.round(n));
  }};

  // ── 連番別集計（分割発注対応）────────────────────────────
  // 同一連番の見積原価金額を合算し、調達部データの見積原価金額合計と照合するための集計マップ
  // ★ 細目フィルターを外して整理科目全体で集計する
  //   （例: 細目70-1を選択していても、同一連番の細目70-2の金額も含めて合算）
  // ★ 分割発注済み（黄色）行も含めた全ステータスで集計する
  const renbanAggAll = {{}};
  const renbanCdiMap = {{}};  // renban → Set<cdi>（整理科目全体。自動スコープ拡張に使用）
  DATA.mitsumori
    .filter(r => r.sci === sci)   // 整理科目のみ、細目は問わない
    .forEach(mRow => {{
      const rb = normRenban(mRow.id);
      if (!rb) return;
      if (!renbanAggAll[rb]) renbanAggAll[rb] = {{ totalAmt: 0, totalQty: 0, cnt: 0 }};
      renbanAggAll[rb].totalAmt += (mRow.amt || 0);
      renbanAggAll[rb].totalQty += (mRow.qty || 0);
      renbanAggAll[rb].cnt++;
      if (mRow.cdi) {{
        if (!renbanCdiMap[rb]) renbanCdiMap[rb] = new Set();
        renbanCdiMap[rb].add(normCdiVal(mRow.cdi));
      }}
    }});

  // ── シート単位の連番信頼性評価（isHikakuHyo 専用）──────────────────
  const RENBAN_TRUST_THRESHOLD = 0.20;
  const _sheetRenbanStats = {{}};
  (AI_CHYOUTATSU || []).forEach(cRow => {{
    if (!cRow._isHikakuHyo || !cRow._sheetSrc) return;
    if (!_sheetRenbanStats[cRow._sheetSrc]) _sheetRenbanStats[cRow._sheetSrc] = {{ match: 0, total: 0 }};
    _sheetRenbanStats[cRow._sheetSrc].total++;
    const rb = normRenban(cRow.renban);
    if (rb && renbanAggAll[rb]) _sheetRenbanStats[cRow._sheetSrc].match++;
  }});
  const trustedHikakuSheets = new Set();
  Object.entries(_sheetRenbanStats).forEach(([sn, st]) => {{
    if (st.total >= 3 && st.match / st.total >= RENBAN_TRUST_THRESHOLD)
      trustedHikakuSheets.add(sn);
  }});
  const isRenbanTrusted = cRow => {{
    if (!cRow._isHikakuHyo) return true;
    return trustedHikakuSheets.has(cRow._sheetSrc);
  }};
  // 連番ボーナス適用可否を名称で検証するヘルパー（v2: 日本語検出）
  const renbanNameValid = (cRow, mRow) => {{
    const cJ = normText(cRow.jodan || '');
    if (!cJ || /[぀-鿿ｦ-ﾟ]/.test(cJ)) return true;
    const mJ = normText(mRow ? (mRow.jodan || '') : '');
    if (!mJ) return true;
    if (cJ === mJ || cJ.includes(mJ) || mJ.includes(cJ)) return true;
    const cTokens = cJ.split(/[\s\-・／]+/).filter(t => t.length >= 3);
    if (cTokens.some(t => mJ.includes(t))) return true;
    return false;
  }};

  // 作業所の連番セット：選択した細目のみ（整理科目全体は含めない）
  // ★ 分割発注行も含む scopePool から生成するため、
  //   同一連番が複数細目にまたがる場合（例：連番10444が細目70-1と70-2）も
  //   選択中の細目に該当する連番は正しく含まれる
  const scopeRenbanSet = new Set(
    scopePool.map(r => normRenban(r.id)).filter(Boolean)
  );

  // ── 複数ベンダー調達部ファイル：選択細目に対応しないベンダー行を事前除外 ──
  // 細目=70-1（三興）選択時に同ファイルの70-2（トロイム）・鈴屋金物等を除外する。
  // ★ 2段階判定:
  //   手順①: 連番在圏率 — ベンダー行のうち scopeRenbanSet に含まれる連番の割合
  //           分割発注（連番共有）で一部行が偽陽性になるため「割合 ≥ 50%」を閾値とする
  //           例: 三興 20/23=87% ≥ 50% → 対象, トロイム 3/11=27% < 50% → 除外
  //   手順②: 金額比較フォールバック — 作業所細目合計と各ベンダー合計を比較
  //           最近傍ベンダーが次近傍の 50% 未満の差 → 明確な勝者 → そのベンダーのみ保持
  if (scopePool.length > 0) {{
    const _vendorNames = [...new Set(allChyoutatsu.map(r => r.vendor).filter(Boolean))];
    if (_vendorNames.length > 1) {{
      let _targetVendors = null;

      // ── 手順①: 連番在圏率判定（分割発注対応）──
      if (scopeRenbanSet.size > 0) {{
        const IN_SCOPE_FRAC = 0.5;
        const _vFrac = {{}};
        _vendorNames.forEach(v => {{
          const vWithRenban = allChyoutatsu.filter(r => r.vendor === v && r.renban != null);
          if (vWithRenban.length === 0) {{ _vFrac[v] = null; return; }}
          const inScope = vWithRenban.filter(r => scopeRenbanSet.has(normRenban(r.renban)));
          _vFrac[v] = inScope.length / vWithRenban.length;
        }});
        const _vInScope  = _vendorNames.filter(v => _vFrac[v] != null && _vFrac[v] >= IN_SCOPE_FRAC);
        const _vNoRenban = _vendorNames.filter(v => _vFrac[v] == null);
        const _vOutScope = _vendorNames.filter(v => _vFrac[v] != null && _vFrac[v] < IN_SCOPE_FRAC);
        if (_vInScope.length > 0 && _vOutScope.length > 0) {{
          _targetVendors = new Set([..._vInScope, ..._vNoRenban]);
          console.log('[aiRunMatching] ベンダーフィルター(連番在圏率):', [..._targetVendors].join(','),
            '在圏率:', _vendorNames.map(v => `${{v}}=${{_vFrac[v]!=null ? Math.round(_vFrac[v]*100)+'%' : 'n/a'}}`).join(','));
        }}
      }}

      // ── 手順②: 金額比較フォールバック ──
      if (!_targetVendors) {{
        const _scopeTotal = scopePool.reduce((s, r) => s + (r.amt || 0), 0);
        if (_scopeTotal > 0) {{
          const _vTotals = {{}};
          _vendorNames.forEach(v => {{
            _vTotals[v] = allChyoutatsu.filter(r => r.vendor === v).reduce((s, r) => s + (r.amt || 0), 0);
          }});
          const _sorted = [..._vendorNames].sort((a, b) =>
            Math.abs(_vTotals[a] - _scopeTotal) - Math.abs(_vTotals[b] - _scopeTotal)
          );
          const _d0 = Math.abs(_vTotals[_sorted[0]] - _scopeTotal);
          const _d1 = _sorted.length > 1 ? Math.abs(_vTotals[_sorted[1]] - _scopeTotal) : Infinity;
          if (_d0 < _d1 * 0.5) {{
            _targetVendors = new Set([_sorted[0]]);
            console.log('[aiRunMatching] ベンダーフィルター(金額比較):', _sorted[0],
              '合計', Math.round(_vTotals[_sorted[0]]), '≈ 作業所', Math.round(_scopeTotal));
          }}
        }}
      }}

      if (_targetVendors && _targetVendors.size > 0 && _targetVendors.size < _vendorNames.length) {{
        allChyoutatsu = allChyoutatsu.filter(r => !r.vendor || _targetVendors.has(r.vendor));
        console.log('[aiRunMatching] ベンダーフィルター適用後:', allChyoutatsu.length,
          '行（元:', (AI_CHYOUTATSU||[]).length, '行）');
      }}
    }}
  }}

  // 調達部データに連番が存在するかどうか確認
  const chyoutatsuHasRenban = allChyoutatsu.some(r => r.renban != null);

  const inScopeChyoutatsu = (() => {{
    if (scopePool.length === 0) return allChyoutatsu;

    return allChyoutatsu.filter(cRow => {{
      const rb = cRow.renban != null ? normRenban(cRow.renban) : null;

      // ── 見積比較表（isHikakuHyo）スコープフィルター ──
      if (cRow._isHikakuHyo) {{
        if (rb) {{
          // ★ 信頼シート（連番=作業所連番）かつ選択細目と別の細目に属する連番 → 除外
          //   ★ 非信頼シート（連番=業者内部番号）は除外しない
          //     理由: 業者番号が偶然に別細目の作業所連番と一致しても、
          //           それは同一細目の照合対象行である可能性がある
          if (renbanAggAll[rb] && !scopeRenbanSet.has(rb)) {{
            const _rbCdis = renbanCdiMap[rb];
            const _hasSameBase = selBase && _rbCdis &&
              [..._rbCdis].some(c => c.split('-')[0] === selBase);
            const _hasForeignBase = selBase && _rbCdis &&
              [..._rbCdis].some(c => c.split('-')[0] !== selBase);
            const _shouldExclude = isRenbanTrusted(cRow) && (_hasSameBase || !_hasForeignBase);
            if (_shouldExclude) {{
              outOfScopeRows.push(cRow);
              return false;
            }}
            // 異なるベース細目（または非信頼シート）→ 除外しない、スコープ拡張キューに追加
            if (_rbCdis) _rbCdis.forEach(c => extraRenbanCdis.add(c));
          }}

          const siblings = allChyoutatsu.filter(r => r !== cRow && normRenban(r.renban) === rb);
          if (siblings.length > 0) {{
            const cVendor = normText(cRow.vendor || '');
            const allSameVendor = siblings.every(r => normText(r.vendor || '') === cVendor);
            if (!allSameVendor && cRow.qty != null) {{
              const sameRbMRows = scopePool.filter(mRow => normRenban(mRow.id) === rb && mRow.qty != null);
              if (sameRbMRows.length > 0) {{
                const myMinDiff = sameRbMRows.reduce(
                  (mn, mRow) => Math.min(mn, Math.abs(cRow.qty - mRow.qty)), Infinity);
                const siblingMinDiffs = siblings
                  .filter(r => r.qty != null)
                  .map(r => sameRbMRows.reduce(
                    (mn, mRow) => Math.min(mn, Math.abs(r.qty - mRow.qty)), Infinity));
                const isBest = siblingMinDiffs.every(d => myMinDiff <= d);
                if (!isBest) {{ outOfScopeRows.push(cRow); return false; }}
              }}
            }}
          }}
        }}
        return true;  // 見積比較表行：細目除外チェック通過後はスコープ内
      }}

      // ── 通常調達ファイルの既存スコープフィルター ──────────────────
      if (rb != null) {{
        // ① 選択細目の連番と一致 → 原則スコープ内
        if (scopeRenbanSet.has(rb)) {{
          const siblings = allChyoutatsu.filter(r => r !== cRow && normRenban(r.renban) === rb);
          const hasSiblings = siblings.length > 0;
          const cVendor = normText(cRow.vendor || '');
          const allSameVendor = hasSiblings && siblings.every(r => normText(r.vendor || '') === cVendor);
          if (hasSiblings && !allSameVendor && cRow.qty != null) {{
            const sameRbMRows = scopePool.filter(mRow => normRenban(mRow.id) === rb && mRow.qty != null);
            if (sameRbMRows.length > 0) {{
              const myMinDiff = sameRbMRows.reduce(
                (mn, mRow) => Math.min(mn, Math.abs(cRow.qty - mRow.qty)), Infinity);
              const siblingMinDiffs = siblings
                .filter(r => r.qty != null)
                .map(r => sameRbMRows.reduce(
                  (mn, mRow) => Math.min(mn, Math.abs(r.qty - mRow.qty)), Infinity));
              const isBest = siblingMinDiffs.every(d => myMinDiff <= d);
              if (!isBest) {{ outOfScopeRows.push(cRow); return false; }}
            }} else {{
              const qtyMatches = scopePool.some(mRow =>
                mRow.qty != null &&
                Math.abs(cRow.qty - mRow.qty) / Math.max(Math.abs(mRow.qty), 0.001) < 0.05
              );
              if (!qtyMatches) {{ outOfScopeRows.push(cRow); return false; }}
            }}
          }}
          return true;
        }}
        // ② 整理科目内に存在する連番だが選択細目にない
        //    → ハード除外せずスコアで再判定（別細目の連番でも名称/金額が一致すれば照合対象）
        //    ※ isHikakuHyo 行は上の独立ブロックで処理済みのためここには来ない
        // ③ 作業所データに存在しない連番 → 同上
        const maxScore = scopePool.reduce((best, mRow) => {{
          const s = calcMatchScore(cRow, mRow);
          return s > best ? s : best;
        }}, 0);
        if (maxScore >= SCOPE_THRESHOLD) return true;
        outOfScopeRows.push(cRow);
        return false;
      }}
      // 連番なし → スコアで関連度を判定
      const maxScore = scopePool.reduce((best, mRow) => {{
        const s = calcMatchScore(cRow, mRow);
        return s > best ? s : best;
      }}, 0);
      if (maxScore >= SCOPE_THRESHOLD) return true;
      outOfScopeRows.push(cRow);
      return false;
    }});
  }})();

  // ── 自動スコープ拡張：異なるベース細目（AG等）を targets/scopePool に追加 ──
  // SD（01/01-1/01-2）とAG（02-x）が同一見積比較表に混在する場合、
  // AG行の連番は scopeRenbanSet 外だが別ベースなのでフィルター通過 → extraRenbanCdis に蓄積。
  // ここで 02-x 細目の作業所行を targets/scopePool に追加し、AG行が正しく照合されるようにする。
  if (extraRenbanCdis.size > 0) {{
    console.log('[aiRunMatching] 自動スコープ拡張: 細目', [...extraRenbanCdis].join(','));
    const _addedKeys = new Set(targets.map(r => r._rowNum + '|' + r.sheet));
    DATA.mitsumori
      .filter(r =>
        !r._hidden && r.sci === sci &&
        extraRenbanCdis.has(normCdiVal(r.cdi || '')) &&
        !_addedKeys.has(r._rowNum + '|' + r.sheet)
      )
      .forEach(r => {{
        scopePool.push(r);
        const rb = normRenban(r.id);
        if (rb) scopeRenbanSet.add(rb);
        if (r.status === '未消し込み' || r.status === '分割未発注残り' || r.status === '分割発注済み') {{
          targets.push(r);
        }}
        _addedKeys.add(r._rowNum + '|' + r.sheet);
      }});
    console.log('[aiRunMatching] 拡張後 targets:', targets.length, 'scopePool:', scopePool.length);
  }}

  // ── STEP①：調達行を「消し込み済みと一致」「未一致」に振り分け ──
  // スコア ≥ 60（名称一致レベル）で既消し込み行に対応とみなし照合から除外
  const EXCLUDE_THRESHOLD = 60;
  const excludedConfirmed = [];  // 消し込み済み かつ 数量一致 → サイレント除外
  const excludedWarning   = [];  // 消し込み済みだが数量不一致 → dup-alertパネルで警告
  const activeRows        = [];  // 照合対象（通常照合を実行）

  const qtyMatch = (cQty, mQty) => {{
    if (cQty == null || mQty == null) return false;
    return Math.abs(cQty - mQty) < 0.001;
  }};

  inScopeChyoutatsu.forEach(cRow => {{
    const cRb = normRenban(cRow.renban);

    // 優先チェック：連番の完全一致
    // ★ フィルター方針（誤検出防止）：
    //   ① 連番が scopeRenbanSet に含まれる → alreadyDone（細目フィルターあり）のみで判定
    //   ② 連番が scopeRenbanSet に含まれない → alreadyDoneAll（細目フィルターなし）で照合
    if (cRb) {{
      const inScope = scopeRenbanSet.has(cRb);
      const _rbTrusted = isRenbanTrusted(cRow);
      if (inScope) {{
        if (_rbTrusted) {{
          const renbanInScope = alreadyDone.find(m => normRenban(m.id) === cRb && renbanNameValid(cRow, m));
          if (renbanInScope) {{
            const aggEntry = renbanAggAll[cRb];
            const mQtyEff = (aggEntry && aggEntry.totalQty > 0) ? aggEntry.totalQty : renbanInScope.qty;
            if (qtyMatch(cRow.qty, mQtyEff)) {{
              excludedConfirmed.push({{ cRow, dupMatch: {{...renbanInScope, _score: 100, _aggQty: mQtyEff}} }});
            }} else {{
              excludedWarning.push({{ cRow, dupMatch: {{...renbanInScope, _score: 100, _aggQty: mQtyEff}} }});
            }}
            return;
          }}
          activeRows.push(cRow);
          return;
        }}
        // 非信頼シート: スコアベース判定に委ねる（fall through）
      }} else {{
        const renbanCrossMatch = _rbTrusted
          ? alreadyDoneAll.find(m => normRenban(m.id) === cRb && renbanNameValid(cRow, m))
          : null;
        if (renbanCrossMatch) {{
          const aggEntry = renbanAggAll[cRb];
          const mQtyEff = (aggEntry && aggEntry.totalQty > 0) ? aggEntry.totalQty : renbanCrossMatch.qty;
          if (qtyMatch(cRow.qty, mQtyEff)) {{
            excludedConfirmed.push({{ cRow, dupMatch: {{...renbanCrossMatch, _score: 100, _aggQty: mQtyEff}} }});
          }} else {{
            excludedWarning.push({{ cRow, dupMatch: {{...renbanCrossMatch, _score: 100, _aggQty: mQtyEff}} }});
          }}
          return;
        }}
      }}
    }}

    // スコアベース（連番なし or 連番不一致）alreadyDoneExact（完全一致細目）を使用
    const dupAggAmt = cRb && renbanAggAll[cRb] ? renbanAggAll[cRb].totalAmt : null;
    const dupScored = alreadyDoneExact
      .map(mRow => {{
        const mRb = normRenban(mRow.id);
        const useAgg = (cRb && mRb === cRb) ? dupAggAmt : null;
        return {{...mRow, _score: calcMatchScore(cRow, mRow, useAgg)}};
      }})
      .sort((a,b) => b._score - a._score);
    const bestDup = dupScored[0] || null;
    if (bestDup && bestDup._score >= EXCLUDE_THRESHOLD) {{
      // 分割発注対応：スコア一致でも連番が同じなら集計数量で照合
      const bdRb = normRenban(bestDup.id);
      const dupAggEntry = (cRb && bdRb === cRb) ? renbanAggAll[cRb] : null;
      const mQtyForExcl = (dupAggEntry && dupAggEntry.totalQty > 0) ? dupAggEntry.totalQty : bestDup.qty;
      if (qtyMatch(cRow.qty, mQtyForExcl)) {{
        excludedConfirmed.push({{ cRow, dupMatch: {{...bestDup, _aggQty: mQtyForExcl}} }});
      }} else {{
        excludedWarning.push({{ cRow, dupMatch: {{...bestDup, _aggQty: mQtyForExcl}} }});
      }}
    }} else {{
      activeRows.push(cRow);
    }}
  }});
  const excludedRows = [...excludedConfirmed, ...excludedWarning];

  // ── STEP②前処理：同バッチ内重複行除去 ─────────────────────────
  // 見積比較表の複数シートに同一業者・同連番・同金額の行が重複して現れた場合
  //（例: 連番13957 が複数シートにわたって同じ業者・同じ金額で掲載）、
  // 先頭行のみ照合対象とし、2行目以降はサイレント除外する。
  // ※ 分割発注（同連番・同業者だが金額が異なる）は除外しない。
  // ※ 非信頼シート（業者固有番号）および連番なし行はデデュプ対象外。
  const _batchSeenKeys = new Set();
  const dedupActiveRows = activeRows.filter(cRow => {{
    const rb = normRenban(cRow.renban) || '';
    if (!rb || !isRenbanTrusted(cRow)) return true;   // 対象外 → 残す
    const vd  = normText(cRow.vendor || '');
    const amt = Math.round(cRow.amt  || 0);
    const key = `${{rb}}__${{vd}}__${{amt}}`;
    if (_batchSeenKeys.has(key)) return false;         // 重複行 → 除去
    _batchSeenKeys.add(key);
    return true;
  }});

  // ── 除外パネルを更新 ──────────────────────────────────
  const panel     = document.getElementById('dup-alert-panel');
  const summaryEl = document.getElementById('dup-alert-summary');
  const tbodyEl   = document.getElementById('dup-alert-rows');
  if (panel) {{
    if (excludedWarning.length > 0) {{
      panel.style.display = '';
      const silentNote = excludedConfirmed.length > 0
        ? `（数量一致で確認済み ${{excludedConfirmed.length}} 件はアラートなし）` : '';
      summaryEl.textContent =
        excludedWarning.length + ' 件の調達データが消し込み済みですが数量が不一致です。内容を確認してください。'
        + (silentNote ? ' ' + silentNote : '');
      let dh = '';
      excludedWarning.forEach(item => {{
        const c  = item.cRow;
        const dm = item.dupMatch;
        const statusLabel = dm.status === '消し込み済み'
          ? '<span style="background:#d9d9d9;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:600">消し込み済み</span>'
          : '<span style="background:#ffff00;border:1px solid #ccc;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:600">分割発注済み</span>';
        const scoreBar = dm._score >= 70 ? '●●●' : dm._score >= 50 ? '●●○' : '●○○';
        const cQty = c.qty != null ? c.qty : null;
        const mQty = dm._aggQty != null ? dm._aggQty : (dm.qty != null ? dm.qty : null);
        const qtyDiffStr = (cQty != null && mQty != null)
          ? `調達: ${{cQty}} / 作業所: ${{mQty}}`
          : (cQty != null ? `調達: ${{cQty}}` : '—');
        dh += `<tr style="border-bottom:1px solid #fde68a">
          <td style="padding:5px 8px;color:#78350f">${{c.vendor || '—'}}</td>
          <td style="padding:5px 8px;font-weight:500">${{c.name || '—'}}</td>
          <td style="padding:5px 8px;text-align:right;font-family:monospace">${{c.amt ? fmt(c.amt) : '—'}}</td>
          <td style="padding:5px 8px">${{statusLabel}}</td>
          <td style="padding:5px 8px;font-size:11px;color:#555">${{(dm.name || '—').substring(0, 30)}}</td>
          <td style="padding:5px 8px;text-align:right;font-family:monospace">${{dm.amt ? fmt(dm.amt) : '—'}}</td>
          <td style="padding:5px 8px;font-size:11px;color:#bf5000">${{qtyDiffStr}}</td>
          <td style="padding:5px 8px;text-align:center;letter-spacing:2px;color:#d97706"
              title="スコア ${{dm._score}}">${{scoreBar}}</td>
        </tr>`;
      }});
      tbodyEl.innerHTML = dh;
    }} else {{
      panel.style.display = 'none';
    }}
  }}

  // ── STEP②：除外されなかった行のみ通常照合を実行 ─────────
  AI_MATCHED_RESULTS = dedupActiveRows.map(cRow => {{
    const cAmt    = cRow.amt || 0;
    const cRenban = normRenban(cRow.renban);
    // 連番一致時は集計金額で金額スコアを算出（分割発注対応）
    const aggInfo  = cRenban ? renbanAggAll[cRenban] : null;
    const aggAmt   = aggInfo ? aggInfo.totalAmt : null;

    const scored = targets
      .map(mRow => {{
        const mRb = normRenban(mRow.id);
        const useAgg = (cRenban && mRb === cRenban) ? aggAmt : null;
        let s = calcMatchScore(cRow, mRow, useAgg);
        // 連番一致ボーナス（信頼シートのみ +80、品番行は名称照合も必須）
        if (cRenban && mRb === cRenban && isRenbanTrusted(cRow) && renbanNameValid(cRow, mRow)) s += 80;
        // ── isHikakuHyo 複数シートボーナス ──────────────────────────────────
        // 同一連番が複数シート（1F/2F/4F等）に存在する場合、シート名が見積の名称上段に
        // 合致する行を優先（例: sheet='2F' ↔ jodan='2F' → +20点）。
        // 後段の重複除去と組み合わせて、jodan不一致の誤シート行を自動除外する。
        if (cRow._isHikakuHyo && cRow._sheetSrc && mRow.jodan) {{
          const _ns = normText(cRow._sheetSrc);
          const _nj = normText(mRow.jodan);
          if (_ns && _nj && (_nj.includes(_ns) || _ns.includes(_nj))) s += 20;
        }}
        return {{...mRow, _score: s, _dataRef: mRow}};  // _dataRef: DATA.mitsumori直接参照（aiApplyFinalで使用）
      }})
      .sort((a,b) => b._score - a._score);

    const mRow      = scored[0] || null;
    const bestScore = mRow ? mRow._score : 0;
    // 見積原価金額の有効値：連番一致時は集計金額、それ以外は個別行金額
    const mRbBest   = mRow ? normRenban(mRow.id) : null;
    const mAmtEff   = (aggAmt != null && mRbBest === cRenban) ? aggAmt : (mRow ? (mRow.amt || 0) : null);
    const aggCnt    = (aggAmt != null && mRbBest === cRenban) ? aggInfo.cnt : 1;
    // 見積数量の有効値：連番一致時は連番合計数量（分割発注対応）
    const aggQty    = (aggInfo && mRbBest === cRenban && aggInfo.totalQty > 0) ? aggInfo.totalQty : null;
    const diffAmt   = (mAmtEff != null) ? mAmtEff - cAmt : null;

    // 判定（7項目スコアベース: 名称上段35 + 名称下段30 + 摘要1 20 + 摘要2 10 + 単位2 + 数量1 + 金額2 = 最大100点）
    // テキスト4項目が優先。金額・数量はテキスト一致を覆せない参考値。
    // 二択: 完全一致 or 不一致（部分一致・候補あり廃止）
    let judgment, cls;
    if (bestScore < 20 || !mRow) {{
      judgment = '不一致'; cls = 's-red';
    }} else {{
      judgment = '完全一致'; cls = 's-matched';
    }}

    return {{ cRow, mRow, bestScore, cAmt, mAmtEff, aggAmt, aggCnt, aggQty, diffAmt, judgment, cls }};
  }});

  // ── isHikakuHyo 複数シート照合後重複除去 ──────────────────────────────
  // 同一連番×同一見積項目に複数の調達行がマッチした場合（例: 1Fと2Fの連番16268が
  // 同じ見積取付行にマッチ）、シートjodan一致ボーナスで高スコアになった方だけ残す。
  {{
    const _seenRm = new Map();  // key → {{ idx, score }}
    const _keepIdx = new Set();
    AI_MATCHED_RESULTS.forEach((res, idx) => {{
      if (!res.cRow._isHikakuHyo || !res.mRow) {{ _keepIdx.add(idx); return; }}
      const _k = `${{normRenban(res.cRow.renban)}}__${{normRenban(res.mRow.id)}}`;
      if (!_seenRm.has(_k)) {{
        _seenRm.set(_k, {{ idx, score: res.bestScore }});
        _keepIdx.add(idx);
      }} else {{
        const _prev = _seenRm.get(_k);
        if (res.bestScore > _prev.score) {{
          // 今のほうが高スコア → 前の行を除去してこちらを採用
          _keepIdx.delete(_prev.idx);
          _seenRm.set(_k, {{ idx, score: res.bestScore }});
          _keepIdx.add(idx);
        }}
        // 今のほうが低スコア → 前の行を維持（今の行を除去 = add しない）
      }}
    }});
    if (_keepIdx.size < AI_MATCHED_RESULTS.length) {{
      AI_MATCHED_RESULTS = AI_MATCHED_RESULTS.filter((_, idx) => _keepIdx.has(idx));
    }}
  }}

  // 照合結果テーブルを描画
  const badgeMap = {{
    '完全一致': '<span class="badge b-matched">完全一致</span>',
    '不一致':   '<span class="badge b-alert">不一致</span>',
  }};
  // ── フィールド別一致セルレンダラー ──────────────────────
  // テキスト: 正規化して包含一致判定
  const textMatch = (cVal, mVal) => {{
    const c = normText(cVal || ''), m = normText(mVal || '');
    if (!c && !m) return null;  // 両方空 → 判定不可
    if (!c || !m) return false; // 片方のみ空 → 不一致（一方に値あり）
    // includes マッチは文字列長が80%以上近似の場合のみ認める
    // （例: "ポディウム棟" vs "ポディウム棟3F" は 6/8=0.75 < 0.8 → 不一致）
    const _lr = Math.min(c.length, m.length) / Math.max(c.length, m.length);
    return c === m || (_lr >= 0.8 && (c.includes(m) || m.includes(c)));
  }};
  // 数値: 差異率で判定 (exact < 0.1%, near < 5%, far それ以外)
  const numLevel = (cVal, mVal) => {{
    if (cVal == null || mVal == null) return null;
    const d = Math.abs(cVal - mVal) / Math.max(Math.abs(mVal), 0.0001);
    return d < 0.001 ? 'exact' : d < 0.05 ? 'near' : 'far';
  }};
  // テキストセル生成
  const mkCell = (cVal, mVal) => {{
    const m = textMatch(cVal, mVal);
    const icon  = m === null ? '—' : m ? '✓' : '✗';
    const lbl   = m === null ? '—' : m ? '合致' : '不一致';
    const col   = m === null ? '#9ca3af' : m ? '#15803d' : '#b91c1c';
    const bg    = m === null ? '' : m ? '#f0fdf4' : '#fef2f2';
    const cDisp = (cVal || '—');
    const mDisp = (mVal || null);
    return `<td style="background:${{bg}};padding:5px 8px;vertical-align:top;max-width:160px">
      <div style="color:${{col}};font-weight:700;font-size:11px;margin-bottom:2px">${{icon}} ${{lbl}}</div>
      <div style="font-size:11px;color:#374151;line-height:1.4;word-break:break-all">${{cDisp}}</div>
      ${{mDisp ? `<div style="font-size:10px;color:#9ca3af;margin-top:2px;line-height:1.3">見積: ${{mDisp}}</div>` : ''}}
    </td>`;
  }};
  // 数値セル生成（noteLabel: 見積ラベルの上書き用、例: "連番合計2件"）
  // 表示は二択のみ（合致 or 不一致）— 近似（△）は廃止
  const mkNumCell = (cVal, mVal, fmtFn, noteLabel = null) => {{
    const lvl = numLevel(cVal, mVal);
    const isExact = lvl === 'exact';
    const icon  = lvl === null ? '—' : isExact ? '✓' : '✗';
    const lbl   = lvl === null ? '—' : isExact ? '合致' : '不一致';
    const col   = lvl === null ? '#9ca3af' : isExact ? '#15803d' : '#b91c1c';
    const bg    = lvl === null ? '' : isExact ? '#f0fdf4' : '#fef2f2';
    const mLabel = noteLabel ? noteLabel : '見積';
    return `<td class="r" style="background:${{bg}};padding:5px 8px;vertical-align:top">
      <div style="color:${{col}};font-weight:700;font-size:11px;margin-bottom:2px">${{icon}} ${{lbl}}</div>
      <div style="font-size:11px;color:#374151">${{cVal != null ? fmtFn(cVal) : '—'}}</div>
      ${{mVal != null ? `<div style="font-size:10px;color:#9ca3af;margin-top:2px">${{mLabel}}: ${{fmtFn(mVal)}}</div>` : ''}}
    </td>`;
  }};

  let h = '';
  AI_MATCHED_RESULTS.forEach(res => {{
    const c = res.cRow;
    let m = res.mRow;  // let: 要確認時に差し替え可能

    // ── 早期要確認チェック: c.jodan に棟名がある場合、同名称・同建物・フロア付き候補を探す ──
    let _yoKakuninMsg = null;
    if (c._isHikakuHyo && c._sheetSrc && c.name) {{
      const _jBM = c.jodan ? c.jodan.match(/([゠-ヿ一-龯぀-ゟ]+棟)/) : null;
      const _cBld = _jBM ? _jBM[1] : null;
      if (_cBld) {{
        const _cNm = normText(c.name);
        const _alts = DATA.mitsumori.filter(r => {{
          if (r.sci !== sci || !r.name || !r.jodan) return false;
          if (normText(r.name) !== _cNm) return false;
          return r.jodan.includes(_cBld) && /\d+[Ff]/.test(r.jodan);
        }});
        // シート自体が同じ建物名を含む場合は要確認不要
        // （例: "01SD ポディウム棟 １F" → ポディウム棟1Fのシートなので正常照合が正しい）
        // （例: "01SD ポディウム棟 PHF" → ポディウム棟PHFのシートなので正常照合が正しい）
        // 要確認が必要なのは "カジノ施設２F" 等ポディウム棟と無関係なシートで
        // jodanに"ポディウム棟"が出てくる場合のみ
        const _sheetHasBld = c._sheetSrc && c._sheetSrc.includes(_cBld);
        if (!_sheetHasBld && _alts.length > 0) {{
          const _ref = c.amt || c.price || 0;
          const _best = _alts.sort((a, b) =>
            Math.abs((a.price || a.amt || 0) - _ref) - Math.abs((b.price || b.amt || 0) - _ref)
          )[0];
          const _curId = m ? String(m.id) : '';
          if (String(_best.id) !== _curId || normText(_best.jodan || '') !== normText(m ? m.jodan || '' : '')) {{
            const _sn = c._sheetSrc.replace(/[０-９]/g, d => String.fromCharCode(d.charCodeAt(0) - 0xFEE0));
            const _sfm = _sn.match(/(\d+)\s*[Ff]/);
            const _ctx = _cBld + (_sfm ? _sfm[1] + 'F' : '');
            _yoKakuninMsg =
              `調達部データの連番${{c.renban}}と照合できそうなのは、作業所データの連番${{_best.id}}の` +
              `${{_best.jodan}}の単価${{fmt(_best.price || _best.amt || 0)}}と考えられますが、` +
              `調達部データで参照しているのが${{_ctx}}の為、確認してください。`;
            m = _best;
            res.mRow = _best;  // aiApplyFinal でも差し替え先をグレーアウト対象にするため res にも反映
            res._mRowRef = _best;  // _best は DATA.mitsumori の直接参照（aiApplyFinal で優先使用）
          }}
        }}
      }}
    }}

    // 見積側の各フィールド値
    const mJodan = m ? (m.jodan || null) : null;
    const mName  = m ? (m.name  || null) : null;
    const mTek1  = m ? ((m.tekiyoPairs && m.tekiyoPairs.length) ? m.tekiyoPairs[0].t1 : (m.tekiyo || null)) : null;
    const mTek2  = m ? ((m.tekiyoPairs && m.tekiyoPairs.length) ? m.tekiyoPairs[0].t2 : null) : null;
    const mPrice = m ? (m.price ?? null) : null;
    const mQty   = m ? m.qty : null;
    // ベンダー個別行判定：調達部行の数量が連番合計数量と異なる場合はベンダー個別行
    const isVendorSplit = res.aggQty != null && c.qty != null
      && Math.abs(c.qty - res.aggQty) > res.aggQty * 0.01;
    // 見積数量: ベンダー個別行は個別数量、集計行は連番合計数量を表示
    const mQtyEff = (res.aggQty != null && !isVendorSplit) ? res.aggQty : mQty;
    const qtyNote = (res.aggQty != null && res.aggCnt > 1 && !isVendorSplit)
      ? `連番合計${{res.aggCnt}}件`
      : null;
    // 調達側の摘要（effectiveJudgment の前に必要）
    const cTek1  = c.tek1 || c.tekiyo || null;
    const cTek2  = c.tek2 || null;
    // ── 名称テキスト不一致チェック ──────────────────────────────────
    // 名称上段・名称下段・摘要１・摘要２ の4項目のうち「2つ以上不一致」の場合、
    // 完全一致 → 不一致 に上書き。
    const _tfResults  = [
      textMatch(c.jodan, mJodan),
      textMatch(c.name,  mName),
      textMatch(cTek1,   mTek1),
      textMatch(cTek2,   mTek2),
    ];
    const _tfMismatch   = _tfResults.filter(v => v === false).length;
    // 2つ以上不一致 → 行全体を不一致と判定
    const textMismatchOverride = _tfMismatch >= 2;
    // ── 数量不一致チェック：協力会社見積数量 ≠ 見積数量（exact以外）→ 不一致に上書き ──
    // （分割発注で各ベンダー数量が見積数量と異なる場合も不一致扱い）
    const qtyLvl = numLevel(c.qty, mQtyEff);
    // 完全一致でも数量不一致 or テキスト2項目以上不一致なら 不一致 に上書き
    const effectiveJudgment = (res.judgment !== '不一致' && (
      (qtyLvl !== null && qtyLvl !== 'exact') || textMismatchOverride
    )) ? '不一致' : res.judgment;
    const effectiveCls = effectiveJudgment !== res.judgment ? 's-red' : res.cls;
    res.effectiveJudgment = effectiveJudgment;  // フッターカウント・STEP4・確定処理でも参照できるよう保存
    // 見積原価金額: ベンダー個別行は個別金額、集計行は連番合計金額を表示
    const mAmtV  = isVendorSplit ? (m ? (m.amt || null) : null) : res.mAmtEff;
    const amtNote = (res.aggAmt != null && res.aggCnt > 1 && !isVendorSplit)
      ? `連番合計${{res.aggCnt}}件`
      : null;

    // ── 連番相違チェック ─────────────────────────────────────────
    const cRenbanNorm = c.renban  != null ? normRenban(c.renban) : null;
    const mRenbanNorm = (m && m.id != null) ? normRenban(m.id)  : null;
    const renbanMismatch = cRenbanNorm != null && mRenbanNorm != null
                        && cRenbanNorm !== mRenbanNorm;
    const renbanCell = renbanMismatch
      ? `<td style="font-size:11px;vertical-align:top;white-space:nowrap;padding:5px 8px">
           <div>${{c.renban}}</div>
           <div style="margin-top:2px;font-size:10px;color:#92400e">見積: ${{m.id}}</div>
           <span style="display:inline-block;margin-top:3px;background:#fef3c7;color:#92400e;
                        padding:1px 6px;border-radius:3px;font-size:10px;font-weight:700;
                        border:1px solid #fcd34d">連番相違</span>
         </td>`
      : `<td style="font-size:11px;vertical-align:top;white-space:nowrap;padding:5px 8px">${{c.renban != null ? c.renban : '—'}}</td>`;

    // ── 見積単価超過 / 見積超過金額 判定 ─────────────────────────
    // 見積原価単価/金額 = Excel col K/L（genkaPrice/genkaAmt）の値を使用
    // 協力会社単価/金額 = 協力会社固有列（BN/BO等のvPrice/vAmt = cRow.price/amt）
    // エラー: 見積原価 < 協力会社（見積を超過）  なし: 見積原価 ≥ 協力会社
    // isHikakuHyo: 原価対比消込 Excel側（mPrice/m.amt）を見積単価・金額の基準とする
    const mitsuEstPrice    = c._isHikakuHyo ? (mPrice ?? c.genkaPrice ?? null) : (c.genkaPrice ?? mPrice ?? null);
    const mitsuVendorPrice = c.price ?? null;                 // 協力会社単価
    const mitsuEstAmt      = c._isHikakuHyo ? ((m ? (m.amt ?? null) : null) ?? c.genkaAmt ?? null) : (c.genkaAmt ?? (m ? (m.amt ?? null) : null));
    const mitsuVendorAmt   = c.amt ?? null;                   // 協力会社金額

    // ── 見積単価超過セル（見積原価単価列に配置）──
    // ※ vendorPrice = 0 は「本体に含む」（取付工事等が製品価格に包含）を意味するケースがある。
    const priceOverrun = (mitsuEstPrice != null && mitsuVendorPrice != null)
      ? mitsuEstPrice < mitsuVendorPrice : null;
    let priceOverrunCell;
    if (priceOverrun === true) {{
      priceOverrunCell = `<td style="vertical-align:top;padding:5px 8px;white-space:nowrap">
        <span style="background:#fee2e2;color:#b91c1c;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:700">🔴 超過エラー</span>
        <div style="font-size:10px;color:#9ca3af;margin-top:3px">見積単価: ${{fmt(mitsuEstPrice)}}<br>協力会社単価: ${{fmt(mitsuVendorPrice)}}</div>
      </td>`;
    }} else if (priceOverrun === false) {{
      priceOverrunCell = `<td style="vertical-align:top;padding:5px 8px;white-space:nowrap">
        <span style="background:#f0fdf4;color:#15803d;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:700">✅ 超過なし</span>
        <div style="font-size:10px;color:#9ca3af;margin-top:3px">見積単価: ${{fmt(mitsuEstPrice)}}<br>協力会社単価: ${{fmt(mitsuVendorPrice)}}</div>
      </td>`;
    }} else {{
      priceOverrunCell = `<td style="vertical-align:top;padding:5px 8px"><span style="color:#9ca3af;font-size:11px">—</span></td>`;
    }}

    // ── 見積超過金額セル（見積原価金額列に配置）──
    // ※ vendorAmt = 0 は「本体に含む」を意味するケースがある（取付工事等）。0 も有効な比較値。
    const amtOverrun = (mitsuEstAmt != null && mitsuVendorAmt != null)
      ? mitsuEstAmt < mitsuVendorAmt : null;
    let amtOverrunCell;
    if (amtOverrun === true) {{
      amtOverrunCell = `<td style="vertical-align:top;padding:5px 8px;white-space:nowrap">
        <span style="background:#fee2e2;color:#b91c1c;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:700">🔴 超過エラー</span>
        <div style="font-size:10px;color:#9ca3af;margin-top:3px">見積金額: ${{fmt(mitsuEstAmt)}}<br>協力会社金額: ${{fmt(mitsuVendorAmt)}}</div>
      </td>`;
    }} else if (amtOverrun === false) {{
      amtOverrunCell = `<td style="vertical-align:top;padding:5px 8px;white-space:nowrap">
        <span style="background:#f0fdf4;color:#15803d;padding:2px 7px;border-radius:3px;font-size:11px;font-weight:700">✅ 超過なし</span>
        <div style="font-size:10px;color:#9ca3af;margin-top:3px">見積金額: ${{fmt(mitsuEstAmt)}}<br>協力会社金額: ${{fmt(mitsuVendorAmt)}}</div>
      </td>`;
    }} else {{
      amtOverrunCell = `<td style="vertical-align:top;padding:5px 8px"><span style="color:#9ca3af;font-size:11px">—</span></td>`;
    }}

    h += `<tr class="${{effectiveCls}}">
      ${{renbanCell}}
      <td style="font-size:11px;vertical-align:top;padding:5px 8px">${{c.vendor || '—'}}</td>
      ${{mkCell(c.jodan, mJodan)}}
      ${{mkCell(c.name,  mName)}}
      ${{mkCell(cTek1,   mTek1)}}
      ${{mkCell(cTek2,   mTek2)}}
      ${{priceOverrunCell}}
      ${{mkNumCell(c.qty,  mQtyEff,  v => v.toLocaleString(), qtyNote)}}
      ${{amtOverrunCell}}
      <td class="r" style="font-size:11px;vertical-align:top;padding:5px 8px">${{res.bestScore || '—'}}</td>
      <td style="vertical-align:top;padding:5px 8px">${{badgeMap[effectiveJudgment] || effectiveJudgment}}</td>
    </tr>`;

    // ── 要確認アラート行の描画（早期検出で _yoKakuninMsg が設定された場合のみ）──
    if (_yoKakuninMsg) {{
      h += `<tr style="background:#fffbeb">
        <td colspan="11" style="padding:3px 8px 6px 28px">
          <span style="background:#fef3c7;color:#92400e;padding:1px 6px;border-radius:3px;
            font-size:10px;font-weight:700;border:1px solid #fcd34d">⚠ 要確認</span>
          <span style="font-size:11px;color:#92400e;margin-left:8px">${{_yoKakuninMsg}}</span>
        </td>
      </tr>`;
    }}
  }});

  // ── 合計行（完全一致 / 不一致 の件数）──
  const totalRows    = AI_MATCHED_RESULTS.length;
  const exclCnt      = excludedRows.length;
  const scopeCnt     = outOfScopeRows.length;
  const dedupRmvCnt  = activeRows.length - dedupActiveRows.length;
  const exactCnt     = AI_MATCHED_RESULTS.filter(r => (r.effectiveJudgment ?? r.judgment) === '完全一致').length;
  const alertCnt     = AI_MATCHED_RESULTS.filter(r => (r.effectiveJudgment ?? r.judgment) === '不一致').length;
  const colCount     = 11;
  const confirmedCnt = excludedConfirmed.length;
  const warningCnt   = excludedWarning.length;

  const totalIn = allChyoutatsu.length;
  const diagParts = [];
  if (scopeCnt   > 0) diagParts.push(`<span style="color:#6b7280">対象外: ${{scopeCnt}} 件</span>`);
  if (exclCnt    > 0) diagParts.push(`<span style="color:#d97706">消し込み済み: ${{exclCnt}} 件</span>`);
  if (dedupRmvCnt > 0) diagParts.push(`<span style="color:#9333ea">重複除去: ${{dedupRmvCnt}} 件</span>`);
  const diagNote = diagParts.length > 0
    ? ` &nbsp;— &nbsp;` + diagParts.join('&ensp;/&ensp;')
    : '';

  h += `<tr style="border-top:2px solid var(--tc-border);background:var(--tc-surface)">
    <td colspan="${{colCount - 2}}" style="text-align:right;font-size:12px;font-weight:700;
        color:var(--tc-dark);padding-right:12px">
      照合対象 <b>${{totalRows}}</b> 行
      <span style="font-size:11px;font-weight:400;color:#6b7280">（調達部データ ${{totalIn}} 行${{diagNote}}）</span>
    </td>
    <td style="text-align:center;padding:6px 4px">
      <span class="badge b-matched" style="display:inline-block;margin:1px">① 完全一致<br>${{exactCnt}} 件</span>
    </td>
    <td style="text-align:center;padding:6px 4px">
      <span class="badge b-alert" style="display:inline-block;margin:1px">② 不一致<br>${{alertCnt}} 件</span>
    </td>
  </tr>`;

  document.getElementById('ai-match-rows').innerHTML = h;

  aiGoStep(3);
  // 照合完了後、↓ボタンを表示して「集計確認へ」ボタンへのスクロールを案内
  document.getElementById('scroll-to-next-btn').classList.add('visible');
}}

// ── STEP 4: 集計確認 ──────────────────────────────────

function aiShowAggregate() {{
  const sci = AI_TARGET_SCI;
  const cdi = AI_TARGET_CDI;
  const targets = DATA.mitsumori.filter(r =>
    r.sci === sci &&
    (r.status === '未消し込み' || r.status === '分割未発注残り') &&
    (!cdi || cdiMatches(r.cdi, cdi))
  );
  const mTotalAmt = targets.reduce((s, r) => s + (r.amt || 0), 0);

  // 調達金額合計（照合結果のbestから）
  const cTotalAmt = AI_MATCHED_RESULTS.reduce((s, res) => s + (res.cAmt || 0), 0);
  const exactCnt  = AI_MATCHED_RESULTS.filter(r => (r.effectiveJudgment ?? r.judgment) === '完全一致').length;
  const alertCnt  = AI_MATCHED_RESULTS.filter(r => (r.effectiveJudgment ?? r.judgment) === '不一致').length;
  const diffAmtTotal = mTotalAmt - cTotalAmt;
  const diffAmtPct = mTotalAmt ? Math.abs(diffAmtTotal / mTotalAmt) : 0;

  const aggItems = [
    {{
      lbl: '見積合計金額',
      val: fmt(mTotalAmt) + ' 円',
      note: targets.length + ' 件の未消し込み',
      cls: ''
    }},
    {{
      lbl: '調達合計金額',
      val: cTotalAmt ? fmt(cTotalAmt) + ' 円' : '—',
      note: '照合候補データの合計',
      cls: ''
    }},
    {{
      lbl: '金額差異',
      val: cTotalAmt ? (diffAmtPct < 0.001 ? '±0（一致）' : (diffAmtTotal >= 0 ? '+' : '') + fmt(Math.round(diffAmtTotal)) + ' 円') : '—',
      note: diffAmtPct < 0.001 ? '完全一致' : (diffAmtPct < 0.05 ? '許容範囲内' : '要確認'),
      cls: diffAmtPct < 0.001 ? 'ok' : diffAmtPct < 0.05 ? 'warn' : 'err'
    }},
    {{
      lbl: '完全一致',
      val: exactCnt + ' 件',
      note: targets.length + ' 件中',
      cls: exactCnt === targets.length ? 'ok' : ''
    }},
    {{
      lbl: '不一致',
      val: alertCnt + ' 件',
      note: alertCnt ? alertCnt + ' 件が不一致' : '不一致なし',
      cls: alertCnt ? 'err' : 'ok'
    }},
  ];

  let h = '';
  aggItems.forEach(item => {{
    h += `<div class="agg-card">
      <div class="agg-lbl">${{item.lbl}}</div>
      <div class="agg-val ${{item.cls}}">${{item.val}}</div>
      ${{item.note ? `<div class="agg-note">${{item.note}}</div>` : ''}}
    </div>`;
  }});
  document.getElementById('ai-agg-grid').innerHTML = h;
}}

// ── 消し込みを確定 ────────────────────────────────────

function aiApplyFinal() {{
  if (!AI_MATCHED_RESULTS.length) return;

  const appliedCount = AI_MATCHED_RESULTS.length;

  // ── 消し込み中ポップアップを表示 ──
  const overlay = document.createElement('div');
  overlay.id = 'applying-overlay';
  overlay.style.cssText = 'position:fixed;inset:0;z-index:10001;background:rgba(62,58,57,0.82);'
    + 'display:flex;align-items:center;justify-content:center;';
  overlay.innerHTML = `
    <div style="background:#fff;border-radius:2px;padding:40px 52px;text-align:center;
                box-shadow:0 8px 32px rgba(0,0,0,0.22);min-width:260px;">
      <div style="font-size:32px;margin-bottom:16px;letter-spacing:0.04em">⏳</div>
      <div style="font-size:16px;font-weight:700;color:var(--tc-dark);margin-bottom:8px">消し込み中</div>
      <div style="font-size:12px;color:var(--tc-muted)">サマリーに反映しています...</div>
      <div style="margin-top:20px;height:3px;background:#eee;border-radius:2px;overflow:hidden">
        <div id="applying-bar" style="height:100%;width:0%;background:var(--tc-red);
             transition:width 0.8s ease;border-radius:2px"></div>
      </div>
    </div>`;
  document.body.appendChild(overlay);
  // プログレスバーアニメーション
  requestAnimationFrame(() => {{
    const bar = document.getElementById('applying-bar');
    if (bar) bar.style.width = '90%';
  }});

  // ── DATA に消し込み結果を反映 ──
  // 行特定の優先順位:
  //   1. res._mRowRef       : _sheetHasBld差し替えで _best が直接参照として保存された場合
  //   2. res.mRow._dataRef  : aiMatch() で scored.map 時に保存した DATA.mitsumori 直接参照
  //   3. find() フォールバック : _rowNum + sheet で検索（上記2つが取れない場合の安全網）
  let _aiApplyMatchCount = 0, _aiApplyFoundCount = 0, _newlyKeshikomi = 0;
  AI_MATCHED_RESULTS.forEach(res => {{
    if (!res.mRow) return;  // 照合候補なし（不一致）はスキップ
    _aiApplyMatchCount++;

    // 直接参照を優先使用（find() に頼らない）
    let row = res._mRowRef                                // _best差し替え後の直接参照
           || (res.mRow._dataRef || null)                 // scored.mapで付与した直接参照
           || DATA.mitsumori.find(r =>                    // フォールバック: _rowNum+sheet検索
                r._rowNum === res.mRow._rowNum && r.sheet === res.mRow.sheet);

    if (!row) {{
      console.warn('[aiApplyFinal] 行が見つかりません:', res.mRow._rowNum, res.mRow.sheet, res.mRow.id);
      return;
    }}
    _aiApplyFoundCount++;
    const effJ = res.effectiveJudgment ?? res.judgment;
    if (effJ === '完全一致') {{
      row.status = '消し込み済み';
      row.rule   = 'AI完全一致';
      _newlyKeshikomi++;
    }} else {{
      row.status = '不一致アラート';
      row.alert  = effJ;
      row.rule   = 'AI照合';
    }}
  }});

  const _totalKeshikomi = DATA.mitsumori.filter(r => r.status === '消し込み済み').length;
  console.log('[aiApplyFinal] mRow件数:', _aiApplyMatchCount,
    '/ find成功:', _aiApplyFoundCount,
    '/ 今回消し込み済みに更新:', _newlyKeshikomi,
    '/ 消し込み済み合計:', _totalKeshikomi);

  // ── サマリー全体を再描画 ──
  buildKPIs();
  buildProgress();
  buildTables();

  // ── AI セクションをリセット（STEP 1 選択前の状態に戻す）──
  // STEP 2 ドロップゾーンを初期状態に戻す
  const zone = document.getElementById('ai-drop-zone');
  if (zone) {{
    zone.className = 'ai-drop-zone';
    zone.innerHTML = `
      <div id="ai-dz-content">
        <div style="font-size:24px;color:#d1d1d1;margin-bottom:10px">↓</div>
        <div style="font-size:14px;font-weight:700;color:var(--tc-dark)">調達部 Excel をここにドロップ</div>
        <div style="font-size:12px;color:#b2b2b2;margin-top:4px">.xlsx / .xlsm ファイルに対応</div>
        <label style="display:inline-block;margin-top:16px;padding:6px 20px;border:1px solid var(--tc-border);border-radius:1px;font-size:13px;color:#565D64;cursor:pointer">
          ファイルを選択
          <input id="ai-file-input" type="file" accept=".xlsx,.xlsm,.xls" style="display:none" onchange="aiLoadFile(this.files[0])">
        </label>
      </div>`;
  }}
  const chyoutatsuPreview = document.getElementById('ai-chyoutatsu-preview');
  if (chyoutatsuPreview) chyoutatsuPreview.style.display = 'none';
  const vendorSummary = document.getElementById('ai-vendor-summary');
  if (vendorSummary) {{ vendorSummary.style.display = 'none'; vendorSummary.innerHTML = ''; }}
  const step2Next = document.getElementById('ai-step2-next');
  if (step2Next) step2Next.disabled = true;

  // STEP 1 の細目・プレビューをクリア
  const cdiSel = document.getElementById('ai-cdi-sel');
  if (cdiSel) {{ cdiSel.innerHTML = '<option value="">— 全細目 —</option>'; cdiSel.disabled = true; }}
  const targetInfo = document.getElementById('ai-target-info');
  if (targetInfo) targetInfo.style.display = 'none';
  const previewWrap = document.getElementById('ai-preview-wrap');
  if (previewWrap) previewWrap.style.display = 'none';

  // 整理科目ドロップダウンを未消し込み科目で再構築（消し込み後に減るため）
  aiInit();

  // ── 消し込み中ポップアップ → プログレスバーを 100% に → 閉じてトーストへ ──
  setTimeout(() => {{
    const bar = document.getElementById('applying-bar');
    if (bar) bar.style.width = '100%';
  }}, 100);

  setTimeout(() => {{
    // ポップアップを閉じる
    const ov = document.getElementById('applying-overlay');
    if (ov) {{
      ov.style.opacity = '0';
      ov.style.transition = 'opacity 0.3s';
      setTimeout(() => ov.remove(), 320);
    }}

    // 完了トースト表示
    const toast = document.createElement('div');
    toast.style.cssText = 'position:fixed;bottom:32px;left:50%;transform:translateX(-50%);'
      + 'background:#2e6b3e;color:#fff;font-size:13px;font-weight:700;padding:14px 28px;'
      + 'border-radius:2px;z-index:9999;box-shadow:0 4px 16px rgba(0,0,0,0.18);'
      + 'opacity:0;transition:opacity 0.3s;white-space:nowrap;';
    toast.textContent = '✓ ' + _newlyKeshikomi + ' 件を消し込み済みに更新しました（照合 ' + appliedCount + ' 件 / 消し込み済み合計 ' + _totalKeshikomi + ' 件）';
    document.body.appendChild(toast);
    requestAnimationFrame(() => {{ toast.style.opacity = '1'; }});

    setTimeout(() => {{
      toast.style.opacity = '0';
      setTimeout(() => toast.remove(), 300);
      // サマリーセクションへ遷移
      const navItem = document.querySelector('.nav-item[onclick*="s-summary"]');
      if (navItem) nav(navItem, 's-summary');
      else document.getElementById('s-summary')?.scrollIntoView({{ behavior:'smooth', block:'start' }});
    }}, 2200);
  }}, 900);
}}
</script>
</body>
</html>"""
    return html


# ══════════════════════════════════════════════
# 実行
# ══════════════════════════════════════════════

def main():
    print("消し込みAIエージェント デモ実行")
    print("="*50)

    df_m = build_demo_mitsumori()
    df_c = build_demo_chyoutatsu(df_m)
    print(f"見積データ: {len(df_m)} 行")
    print(f"調達データ: {len(df_c)} 行")

    df_m, df_c, log = run_matching(df_m, df_c, score_threshold=50)

    total   = len(df_m)
    matched = (df_m["消し込み状態"] == STATUS_MATCHED).sum()
    split_o = (df_m["消し込み状態"] == STATUS_SPLIT_ORD).sum()
    split_r = (df_m["消し込み状態"] == STATUS_SPLIT_REM).sum()
    alert   = (df_m["消し込み状態"] == STATUS_ALERT).sum()
    unmatch = (df_m["消し込み状態"] == STATUS_UNMATCH).sum()

    print(f"\n【照合結果】")
    print(f"  消し込み済み（グレー） : {matched} 件")
    print(f"  分割発注済み（黄色）   : {split_o} 件")
    print(f"  分割未発注残り（橙）   : {split_r} 件")
    print(f"  不一致アラート（赤）   : {alert} 件")
    print(f"  未消し込み（白）       : {unmatch} 件")
    print(f"  消し込み率             : {(matched+split_o)/total*100:.1f}%")

    # Excel出力
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    xl_path = os.path.join(OUTPUT_DIR, f"消し込み結果_{ts}.xlsx")
    write_output_excel(df_m, df_c, log, xl_path)
    print(f"\nExcel出力: {xl_path}")

    # HTML出力
    ts_str = datetime.now().strftime("%Y/%m/%d %H:%M")
    html = build_html_report(df_m, df_c, log, ts_str)
    html_path = "/Users/mak/Downloads/消し込みAIエージェント_竹中工務店.html"
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"HTML出力: {html_path}")

    import subprocess
    subprocess.run(["open", "-a", "Google Chrome", html_path])
    print("Chromeで開きました")


if __name__ == "__main__":
    main()
