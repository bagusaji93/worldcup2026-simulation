"""
FIFA World Cup 2026 — Run Simulation FROM Excel
================================================
Script ini baca data dari worldcup2026_data.xlsx:
  - Sheet RAW_DATA     : data mentah tiap tim
  - Sheet SIM_CONFIG   : parameter simulasi
  - Sheet COMPOSITE_SCORE: tidak dibaca (Excel hitung sendiri)

Cara pakai:
  1. Edit data di Excel (sheet RAW_DATA / SIM_CONFIG)
  2. Simpan Excel
  3. python worldcup2026_from_excel.py
"""

import random
import math
import sys
from collections import defaultdict
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    print("ERROR: openpyxl tidak terinstall.")
    print("Jalankan: pip install openpyxl")
    sys.exit(1)

# ── Cari file Excel ────────────────────────────────────────────
EXCEL_FILE = Path(__file__).parent / "worldcup2026_data.xlsx"
if not EXCEL_FILE.exists():
    print(f"ERROR: File tidak ditemukan → {EXCEL_FILE}")
    sys.exit(1)

print(f"\nMembaca data dari: {EXCEL_FILE.name}")
wb = load_workbook(EXCEL_FILE, data_only=True)

# ══════════════════════════════════════════════════════════════
# 1. BACA SIM_CONFIG
# ══════════════════════════════════════════════════════════════
ws_cfg = wb["SIM_CONFIG"]

cfg = {}
for row in ws_cfg.iter_rows(min_row=3, max_row=10, values_only=True):
    if row[0] and row[1] is not None:
        cfg[str(row[0]).strip()] = row[1]

N_SIM      = int(cfg.get("n_simulations",   20000))
SEED       = int(cfg.get("random_seed",      2026))
SCALE      = float(cfg.get("score_scale_factor", 15.0))
SHUFFLE    = str(cfg.get("shuffle_bracket", "YES")).upper() == "YES"
TOP_N      = int(cfg.get("top_n_display",     16))
SHOW_FACT  = str(cfg.get("show_factor_detail","YES")).upper() == "YES"
SHOW_GDP   = str(cfg.get("show_gdp_table",   "YES")).upper() == "YES"

print(f"  Simulasi      : {N_SIM:,}")
print(f"  Random seed   : {SEED}")
print(f"  Scale factor  : {SCALE}")
print(f"  Shuffle bracket: {SHUFFLE}")

random.seed(SEED)

# ══════════════════════════════════════════════════════════════
# 2. BACA RAW_DATA
# ══════════════════════════════════════════════════════════════
ws_raw = wb["RAW_DATA"]

teams_data = {}   # team -> dict of raw values
team_order = []   # preserve order for ROUND_OF_32

for row in ws_raw.iter_rows(min_row=3, values_only=True):
    team = row[0]
    if not team or not isinstance(team, str):
        continue
    if team.startswith("Source") or team.startswith("Warna"):
        continue
    try:
        teams_data[team] = {
            "conf":    row[1],
            "fifa":    float(row[2]),   # C
            "history": float(row[3]),   # D
            "club":    float(row[4]),   # E
            "gdp":     float(row[5]),   # F
            "pop":     float(row[6]),   # G
            "age":     float(row[7]),   # H
            "home":    float(row[8]),   # I
        }
        team_order.append(team)
    except (TypeError, ValueError):
        continue

print(f"  Tim terbaca   : {len(teams_data)}")

# ══════════════════════════════════════════════════════════════
# 3. HITUNG COMPOSITE SCORE (mirror Excel formula)
# ══════════════════════════════════════════════════════════════

WEIGHTS = {
    "fifa":    0.30,
    "history": 0.20,
    "club":    0.20,
    "gdp":     0.10,
    "pop":     0.10,
    "age":     0.05,
    "home":    0.05,
}

def normalize_factor(factor_key, invert=False):
    vals = {t: d[factor_key] for t, d in teams_data.items()}
    mn, mx = min(vals.values()), max(vals.values())
    result = {}
    for t, v in vals.items():
        if mx == mn:
            result[t] = 50.0
        elif invert:
            result[t] = (mx - v) / (mx - mn) * 100
        else:
            result[t] = (v - mn) / (mx - mn) * 100
    return result

n_fifa = normalize_factor("fifa",    invert=True)
n_hist = normalize_factor("history", invert=False)
n_club = normalize_factor("club",    invert=False)
n_gdp  = normalize_factor("gdp",     invert=False)
n_pop  = normalize_factor("pop",     invert=False)
n_age  = normalize_factor("age",     invert=False)
n_home = normalize_factor("home",    invert=False)

NORM = {"fifa": n_fifa, "history": n_hist, "club": n_club,
        "gdp": n_gdp,  "pop": n_pop,      "age":  n_age,
        "home": n_home}

COMPOSITE = {}
for team in teams_data:
    score = (
        n_fifa[team] * WEIGHTS["fifa"]    +
        n_hist[team] * WEIGHTS["history"] +
        n_club[team] * WEIGHTS["club"]    +
        n_gdp[team]  * WEIGHTS["gdp"]     +
        n_pop[team]  * WEIGHTS["pop"]     +
        n_age[team]  * WEIGHTS["age"]     +
        n_home[team] * WEIGHTS["home"]
    )
    COMPOSITE[team] = round(score, 2)

# ══════════════════════════════════════════════════════════════
# 4. ROUND OF 32 — ambil dari RAW_DATA (semua 32 tim)
# ══════════════════════════════════════════════════════════════
ROUND_OF_32 = team_order[:32]

# ══════════════════════════════════════════════════════════════
# 5. SIMULASI MONTE CARLO
# ══════════════════════════════════════════════════════════════

def match(a, b):
    diff = (COMPOSITE.get(a, 50) - COMPOSITE.get(b, 50)) / SCALE
    prob = 1 / (1 + math.exp(-diff))
    return a if random.random() < prob else b

def play_round(bracket):
    return [match(bracket[i], bracket[i+1])
            for i in range(0, len(bracket)-1, 2)]

def simulate():
    wins   = defaultdict(int)
    finals = defaultdict(int)
    semis  = defaultdict(int)
    qfs    = defaultdict(int)

    for _ in range(N_SIM):
        t = ROUND_OF_32[:]
        if SHUFFLE:
            random.shuffle(t)
        r16  = play_round(t)
        qf   = play_round(r16)
        sf   = play_round(qf)
        fin  = play_round(sf)
        champ = match(fin[0], fin[1])

        for x in qf:  qfs[x]    += 1
        for x in sf:  semis[x]  += 1
        for x in fin: finals[x] += 1
        wins[champ] += 1

    return {
        t: {
            "win":   round(wins[t]   / N_SIM * 100, 1),
            "final": round(finals[t] / N_SIM * 100, 1),
            "semi":  round(semis[t]  / N_SIM * 100, 1),
            "qf":    round(qfs[t]    / N_SIM * 100, 1),
            "score": COMPOSITE.get(t, 50),
            "conf":  teams_data.get(t, {}).get("conf", ""),
        }
        for t in set(list(wins)+list(finals)+list(semis)+list(qfs))
    }

# ══════════════════════════════════════════════════════════════
# 6. OUTPUT TERMINAL
# ══════════════════════════════════════════════════════════════

def bar(val, scale=2.5, width=20):
    filled = min(int(val / scale), width)
    return "[" + "#" * filled + "-" * (width - filled) + "]"

def print_results(res):
    ranked = sorted(res.items(), key=lambda x: x[1]["win"], reverse=True)

    print()
    print("=" * 76)
    print(f"  FIFA WORLD CUP 2026 — MULTI-FACTOR MONTE CARLO  ({N_SIM:,} simulasi)")
    print(f"  Data: {EXCEL_FILE.name}  |  Scale: {SCALE}  |  Seed: {SEED}")
    print("=" * 76)
    print(f"  Bobot: FIFA 30% | Historical 20% | Club 20% | GDP 10%")
    print(f"         Pop x Culture 10% | Squad Age 5% | Home Advantage 5%")
    print("=" * 76)

    # ── Top N ranking ──
    print(f"\n  {'#':<4} {'TEAM':<16} {'CONF':<10} {'SCORE':>6} "
          f"{'WIN%':>6} {'FINAL%':>7} {'SEMI%':>7} {'QF%':>6}  BAR")
    print("  " + "-" * 72)

    for i, (team, s) in enumerate(ranked[:TOP_N], 1):
        medal = {1: "[1]", 2: "[2]", 3: "[3]"}.get(i, f"[{i:2}]")
        print(f"  {medal} {team:<16} {s['conf']:<10} {s['score']:>6.1f} "
              f"{s['win']:>5.1f}% {s['final']:>6.1f}% {s['semi']:>6.1f}% "
              f"{s['qf']:>5.1f}%  {bar(s['win'])}")

    # ── Factor breakdown top 8 ──
    if SHOW_FACT:
        print()
        print("=" * 76)
        print("  FACTOR BREAKDOWN — Top 8 Tim (nilai 0-100 setelah normalisasi)")
        print("=" * 76)
        print(f"  {'TEAM':<16} {'FIFA':>5} {'Hist':>5} {'Club':>5} "
              f"{'GDP':>5} {'Pop':>5} {'Age':>5} {'Home':>5}  {'TOTAL':>6}")
        print("  " + "-" * 70)
        for team, s in ranked[:8]:
            print(f"  {team:<16} "
                  f"{n_fifa.get(team,50):>5.1f} "
                  f"{n_hist.get(team,50):>5.1f} "
                  f"{n_club.get(team,50):>5.1f} "
                  f"{n_gdp.get(team,50):>5.1f} "
                  f"{n_pop.get(team,50):>5.1f} "
                  f"{n_age.get(team,50):>5.1f} "
                  f"{n_home.get(team,50):>5.1f}  "
                  f"{s['score']:>6.1f}")

    # ── GDP vs Win ──
    if SHOW_GDP:
        print()
        print("=" * 76)
        print("  GDP per Capita vs Win Probability")
        print("=" * 76)
        print(f"  {'TEAM':<16} {'GDP (USD k)':>11} {'Win%':>6}  BAR GDP")
        print("  " + "-" * 55)
        gdp_sorted = sorted(
            [(t, teams_data[t]["gdp"], res[t]["win"])
             for t in ROUND_OF_32 if t in res],
            key=lambda x: -x[1]
        )
        for team, gdp, win in gdp_sorted:
            gdp_bar = "[" + "#" * min(int(gdp / 5), 18) + "]"
            print(f"  {team:<16} {gdp:>10.1f}k {win:>5.1f}%  {gdp_bar}")

    # ── Summary ──
    top    = ranked[0]
    runner = ranked[1]
    dark   = next(
        (t for t, s in ranked
         if 3 < s["win"] < 9
         and t not in {"Brazil","Argentina","Spain","France","Germany","England"}),
        None
    )
    qatar = [(t, teams_data[t]["gdp"], res[t]["win"])
             for t in ROUND_OF_32 if t in res
             and teams_data[t]["gdp"] > 40 and res[t]["win"] < 2.0]

    print()
    print("=" * 76)
    print("  PREDIKSI AKHIR")
    print("=" * 76)
    print(f"\n  Champion    : {top[0].upper()} — {top[1]['win']}% peluang")
    print(f"  Score       : {top[1]['score']:.1f}/100  |  Conf: {top[1]['conf']}")
    print(f"  Runner-up   : {runner[0]} ({runner[1]['win']}%)")
    if dark:
        print(f"  Dark Horse  : {dark} ({res[dark]['win']}%  — score {res[dark]['score']:.1f})")
    if qatar:
        print(f"\n  'Qatar Effect' (GDP tinggi tapi peluang kecil):")
        for t, g, w in sorted(qatar, key=lambda x: -x[1])[:4]:
            print(f"    {t:<16}  GDP ${g:.0f}k  ->  Win {w}%")
    print()
    print("  TIP: Ubah nilai di RAW_DATA atau bobot di SIM_CONFIG,")
    print("       lalu simpan Excel dan jalankan script ini lagi.")
    print()
    print("=" * 76)
    print()

# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    print(f"\nRunning {N_SIM:,} simulasi...")
    results = simulate()
    print_results(results)
