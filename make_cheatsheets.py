"""Generate shareable cheat-sheet PNGs (Chinese) for the calculator suite."""

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False

URL = "18182119-qq.github.io/elec-calc-tool"
NAVY = "#1a3a5c"
ORANGE = "#f5a623"


def table_sheet(path):
    rows = [
        ["截面\nmm²", "BV铜\n穿管", "BV铜\n明敷", "YJV铜\n穿管", "YJV铜\n明敷", "YJV铝\n穿管", "YJV铝\n明敷"],
        ["1.5", "15", "20", "20", "27", "-", "-"],
        ["2.5", "21", "28", "27", "36", "20", "27"],
        ["4", "28", "38", "36", "48", "27", "36"],
        ["6", "36", "49", "46", "61", "35", "47"],
        ["10", "50", "68", "63", "84", "48", "64"],
        ["16", "66", "90", "85", "112", "65", "86"],
        ["25", "88", "120", "112", "148", "85", "112"],
        ["35", "110", "150", "138", "183", "106", "141"],
        ["50", "140", "191", "168", "222", "130", "173"],
        ["70", "175", "239", "213", "281", "164", "217"],
        ["95", "210", "287", "258", "340", "197", "261"],
        ["120", "240", "328", "298", "392", "227", "301"],
        ["150", "275", "376", "340", "447", "260", "345"],
        ["240", "375", "513", "465", "612", "355", "471"],
    ]
    fig, ax = plt.subplots(figsize=(9, 12.5))
    ax.axis("off")
    fig.patch.set_facecolor("white")
    ax.text(0.5, 0.975, "电缆载流量速查表", ha="center", va="top",
            fontsize=26, fontweight="bold", color=NAVY, transform=ax.transAxes)
    ax.text(0.5, 0.930, "单位：A  ·  数据为典型值，实际按环境温度/并列敷设修正",
            ha="center", va="top", fontsize=11, color="#555", transform=ax.transAxes)
    table = ax.table(cellText=rows[1:], colLabels=[c.replace("\n", "\n") for c in rows[0]],
                     cellLoc="center", loc="center", bbox=[0.02, 0.085, 0.96, 0.815])
    table.auto_set_font_size(False)
    table.set_fontsize(12)
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#c9d4de")
        if r == 0:
            cell.set_facecolor(NAVY)
            cell.set_text_props(color="white", fontweight="bold", fontsize=11)
        elif r % 2 == 0:
            cell.set_facecolor("#f2f6fa")
        else:
            cell.set_facecolor("white")
    ax.text(0.5, 0.045, "在线自动选型：载流量 + 电压降双校验",
            ha="center", fontsize=13, color="#c2410c", fontweight="bold", transform=ax.transAxes)
    ax.text(0.5, 0.018, URL, ha="center", fontsize=15, color=NAVY,
            fontweight="bold", transform=ax.transAxes)
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK", path)


def formula_sheet(path):
    fig, ax = plt.subplots(figsize=(9, 12.5))
    ax.axis("off")
    fig.patch.set_facecolor("white")
    ax.text(0.5, 0.975, "电气常用计算公式速查卡", ha="center", va="top",
            fontsize=26, fontweight="bold", color=NAVY, transform=ax.transAxes)
    formulas = [
        ("负荷计算", "P30 = Pe × Kx\nQ30 = P30 × tanφ\nS30 = √(P30² + Q30²)"),
        ("计算电流", "三相：I30 = S30 / (√3 × Un)\n单相：I30 = P30 / (U × cosφ)"),
        ("电压降", "三相：ΔU% = √3·I·L·(Rcosφ + Xsinφ)/U × 100\n单相系数用 2"),
        ("电缆综合选型", "同时满足：I ≤ 载流量×修正系数\nΔU% ≤ 允许值（一般5%）"),
        ("变压器容量", "Sn ≥ S30 / β   （β = 0.75~0.85）\nS30 = P30 / cosφ"),
        ("短路电流", "Zt = uk%/100 × Un²/Sn\nIk = c·Un / (√3·Z_total)\nish = √2 × K × Ik"),
        ("蓄电池容量", "C = P·T / (U·η·DOD) × K_temp × K_age\n串联节数 = U系统 / U单体"),
        ("无功补偿", "Qc = P·(tanφ1 − tanφ2)"),
        ("照度计算", "N = E·A / (Φ × CU × MF)"),
        ("电费（分时）", "电费 = Σ(电量段×段电价) + Sn×基本电价"),
    ]
    y = 0.925
    for name, body in formulas:
        box = dict(boxstyle="round,pad=0.55", facecolor="#f2f6fa", edgecolor="#c9d4de")
        ax.text(0.04, y, name, fontsize=14, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.4", facecolor=NAVY, edgecolor="none"),
                va="top", transform=ax.transAxes)
        ax.text(0.27, y, body, fontsize=12.5, color="#222", va="top",
                bbox=box, transform=ax.transAxes, linespacing=1.5)
        y -= 0.089
    ax.text(0.5, 0.045, "全部公式均可在线自动计算", ha="center",
            fontsize=13, color="#c2410c", fontweight="bold", transform=ax.transAxes)
    ax.text(0.5, 0.018, URL, ha="center", fontsize=15, color=NAVY,
            fontweight="bold", transform=ax.transAxes)
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK", path)


if __name__ == "__main__":
    table_sheet("cheatsheet-ampacity.png")
    formula_sheet("cheatsheet-formulas.png")
