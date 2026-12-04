"""稟議用のロードマップ（v12）。VBA の DrawRoadmap と同じ手順で行・矢線・結合点・つながり・年度ごとの金額を
計算し、A4 横1枚の完成イメージを描く。

決めごと
・期・目的・まとめ（まとめが空欄の作業は工事ごと）の組ごとに1行。期ごとに行を分けて、次の期は前の期の下に並べる
  （上の行に戻らない）。期の中は目的の順、目的の中は始まりの早い順（同じなら出てきた順）。左に期と目的の列
・矢線図：作業のある期間を ○→○ の矢線で描く（14日まで、または狭くて描けないすき間はつなぐ）。短い矢線は最小の長さで描く
・つながり：作業の先行・後続を、行（の矢線）どうしのつながりにまとめて点線の矢印（ダミー）で描く。同じ組は余裕の
  最も少ない1本。付く点は作業の終わり・始まりの日（近くの結合点にまとめる）。日がずれるときは余裕の点線を引いてからダミー
・日数0の作業（マイルストーン）は◆と名前・日付
・目盛りは「月」（既定）か「年」（「設定」の「ロードマップの目盛り」）。月は年度（年度の始まりの月。既定は4月）と月の
  2段で、作業のある月が12か月までならその月だけ、それより長ければ最初の作業の年度の初めから最後の作業の年度の終わりまで。
  年は年度ごとの列。目盛りの上の見出しは、年度の範囲（2026年度～2029年度）を1つのマスに
・合計の行は、目盛りの部分を1つのマスにする
・金額は作業ごと。年度をまたぐ作業は、年度ごとの工事する日の数で分ける（工事する日がない作業は始まりの年度）

使い方：python tools/preview/roadmap.py 出力先 [--big] [--year]
  --big は 4期・約150件・4年の工程に金額を付けたもの。--year は目盛り「年」（年度ごとの列）
"""
import calendar
import datetime as dt
import math
import random
import sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, FancyBboxPatch, Polygon, Rectangle

import network_logic3 as v3
import network_logic5 as v5
from network_logic import compute
from network_logic3 import collect_phases, phase_levels
from network_logic4 import collect_zones

NAVY, PURP_FILL, PHASE_FILL, GRID, MID, DARK, MILE = "#1F3864", "#D9E1F2", "#D9E1F2", "#D9D9D9", "#767676", "#595959", "#C00000"
PALETTE = ["#2F5597", "#38761D", "#7030A0", "#8C5A2B", "#1B7F86", "#B4407E", "#1F3864", "#7F7F00"]  # VBA の AutoColor
CH = 7.0  # Excel の列幅1文字分のおおよその幅（pt。プレビューの決めごと）


def md(d):
    d = dt.date.fromordinal(d)
    return f"{d.month}/{d.day}"


def span_text(s, e):
    """VBA の RoadSpan"""
    a, b = dt.date.fromordinal(s), dt.date.fromordinal(e)
    if e <= s:
        return f"{a.year}/{a.month}/{a.day}"
    if a.year == b.year:
        return f"{a.year}/{a.month}/{a.day}～{b.month}/{b.day}"
    return f"{a.year}/{a.month}/{a.day}～{b.year}/{b.month}/{b.day}"


def span_text_md(s, e):
    """VBA の RoadSpanMD：「1/19～1/29」（1日だけなら「2/23」）"""
    return md(s) if e <= s else f"{md(s)}～{md(e)}"


def last_day(S, F, i):
    return F[i] - 1 if F[i] > S[i] else S[i]


def road_rows(acts, c, zn, aph):
    """VBA の RoadRows：期・目的・まとめ（まとめが空欄なら工事）の組ごと。期ごとに行を分け、次の期は下に並べる。
    並びは期のかたまり（いちばん早い始まりの順）→ 目的の順 → 始まりの早い順 → 出てきた順"""
    S, F = c["S"], c["F"]
    rows, idx, act_rw = [], {}, []
    for i, a in enumerate(acts):
        g = a.get("group", "")
        key = (aph[i], zn["pidx"][i], "G" if g else "K", g or a["kouji"])
        if key not in idx:
            idx[key] = len(rows)
            rows.append(dict(label=g or a["kouji"], phase=aph[i], purp=zn["pidx"][i], s=S[i], e=last_day(S, F, i),
                             mile=False))
        r = rows[idx[key]]
        r["s"] = min(r["s"], S[i])
        r["e"] = max(r["e"], last_day(S, F, i))
        r["mile"] = r["mile"] or F[i] <= S[i]
        act_rw.append(idx[key])
    blk = {}  # 期（0＝空欄）ごとのいちばん早い始まり
    for i in range(len(acts)):
        blk[aph[i]] = min(blk.get(aph[i], S[i]), S[i])
    seq = sorted(range(len(rows)),
                 key=lambda k: (blk[rows[k]["phase"]], rows[k]["phase"], rows[k]["purp"], rows[k]["s"], k))
    return rows, act_rw, seq


def fiscal_year(d, fy_m):
    d = dt.date.fromordinal(d)
    return d.year - (1 if d.month < fy_m else 0)


def road_amounts(acts, c, rows, act_rw, y0, n_fy, fy_m):
    """VBA の RoadAmounts：作業の金額を年度ごとの工事する日の数で分ける"""
    S, F = c["S"], c["F"]
    amt = [[0.0] * n_fy for _ in rows]
    for i, a in enumerate(acts):
        A = a.get("amount") or 0
        if not A:
            continue
        w = v3.work_days_in(S[i], F[i]) if F[i] > S[i] else 0
        for f in range(n_fy):
            fs = dt.date(y0 + f, fy_m, 1).toordinal()
            fe = dt.date(y0 + f + 1, fy_m, 1).toordinal()
            if w > 0:
                wf = v3.work_days_in(max(S[i], fs), min(F[i], fe))
                amt[act_rw[i]][f] += A * wf / w
            elif fs <= S[i] < fe:
                amt[act_rw[i]][f] += A
    for r in amt:  # VBA と同じ：行ごとに年度の順に足した額を四捨五入し、その差をその年度の金額にする
        cum = prev = 0.0
        for f in range(n_fy):
            cum += r[f]
            cr = round_amt(cum)
            r[f] = cr - prev
            prev = cr
    tot = [sum(r[f] for r in amt) for f in range(n_fy)]
    return amt, tot + [sum(tot)]


def round_amt(x):
    """VBA の RoundAmt（0 から遠い方へ）"""
    return math.floor(x + 0.5 + 1e-9) if x >= 0 else -math.floor(-x + 0.5 + 1e-9)


RM_NODE_D = 7.0      # 結合点（○）の直径（pt）
RM_SNAP = 9.0        # 結合点どうしの最小の間隔。つながりの付く点は、この距離までの結合点にまとめる
RM_GAP_PT = 14.0     # 矢線のすき間がこれより狭ければつなぐ
RM_MERGE_DAYS = 14   # 14日までのすき間はつなぐ
RM_VERT_TOL = 6.0    # 両端の x の差がこれまでなら、ダミーは結合点どうしをまっすぐ結ぶ
DUMMY, RED = "#595959", "#C00000"


def month_idx(d):
    d = dt.date.fromordinal(d)
    return d.year * 12 + d.month - 1


def road_timeline(min_s, max_e, y0, n_fy, fy_m):
    """VBA の DrawRoadmap：目盛りの最初の月（年×12＋月－1）と月の数。作業のある月が12か月までならその月だけ、
    それより長ければ年度の初めから終わりまで"""
    m1, m2 = month_idx(min_s), month_idx(max_e)
    if m2 - m1 + 1 <= 12:
        return m1, m2 - m1 + 1
    return y0 * 12 + fy_m - 1, n_fy * 12


def road_net(acts, c, act_rw, n_rows, road_x):
    """VBA の RoadNet：行ごとの矢線の区間、結合点、つながり（行どうし）"""
    S, F, FD, preds = c["S"], c["F"], c["FD"], c["preds"]
    n = len(acts)
    # 区間：行ごとに始まりの順（同じなら出てきた順）。14日まで、または狭いすき間はつなぐ
    sg, act_sg = [], [-1] * n
    for rw in range(n_rows):
        mem = sorted((i for i in range(n) if act_rw[i] == rw and F[i] > S[i]), key=lambda i: S[i])
        cur = None
        for i in mem:
            if cur is not None:
                if S[i] - cur["f"] <= RM_MERGE_DAYS or road_x(S[i]) - road_x(cur["f"]) < RM_GAP_PT:
                    cur["f"] = max(cur["f"], FD[i])
                    cur["e"] = max(cur["e"], F[i] - 1)
                    act_sg[i] = len(sg)
                    continue
                sg.append(cur)
            cur = dict(row=rw, s=S[i], f=FD[i], e=F[i] - 1)
            act_sg[i] = len(sg)
        if cur is not None:
            sg.append(cur)
    miles = [i for i in range(n) if F[i] <= S[i]]
    for g in sg:
        g["xs"], g["xe"] = road_x(g["s"]), road_x(g["f"])
        for m in miles:  # 近くの◆には、矢線の終点（始点）を合わせる
            if act_rw[m] == g["row"]:
                xm = road_x(S[m])
                if abs(g["xe"] - xm) < RM_SNAP and xm > g["xs"]:
                    g["xe"] = xm
                elif abs(g["xs"] - xm) < RM_SNAP and xm < g["xe"]:
                    g["xs"] = xm
        g["short"] = g["xe"] - g["xs"] < RM_SNAP  # 短い矢線は、両端の○をつないだ形（⊂⊃）で描く

    # 結合点（行ごと。[x, 種類]：S＝区間の端、I＝途中（つながりの付く点）、M＝◆）
    nodes = [[] for _ in range(n_rows)]
    for g in sg:
        nodes[g["row"]] += [[g["xs"], "S"], [g["xe"], "S"]]
    for m in miles:
        nodes[act_rw[m]].append([road_x(S[m]), "M"])

    def elem(i):
        return ("S", act_sg[i]) if F[i] > S[i] else ("M", i)

    def e_row(e):
        return sg[e[1]]["row"] if e[0] == "S" else act_rw[e[1]]

    # つながり：行（の区間・◆）の組ごとに、余裕の最も少ない1本（同じなら終わりの遅い方）
    lk, order = {}, []
    for a in range(n):
        for v in preds[a]:
            ev, ea = elem(v), elem(a)
            if ev == ea:
                continue
            fa = FD[v] if F[v] > S[v] else S[v]
            sb = S[a]
            key = (ev, ea)
            if key in lk:
                L = lk[key]
                if sb - fa < L[3] - L[2] or (sb - fa == L[3] - L[2] and fa > L[2]):
                    L[2], L[3] = fa, sb
            else:
                lk[key] = [ev, ea, fa, sb]
                order.append(key)

    def inner(rw, x):  # 区間の途中の点：近く（RM_SNAP 未満）の途中の結合点・◆に付ける。無ければ足す
        best = None
        for nd in nodes[rw]:
            if nd[1] != "S" and abs(nd[0] - x) < RM_SNAP and (best is None or abs(nd[0] - x) < abs(best[0] - x)):
                best = nd
        if best is not None:
            return best[0]
        nodes[rw].append([x, "I"])
        return x

    def at_point(e, d, is_end):
        """つながりの付く点。先行側（is_end）は作業の終わり、後続側は作業の始まり。区間の端の日ならその端、
        途中なら途中の結合点（両端から RM_SNAP 以上あける）。途中に余地がない区間は、近い方の端"""
        if e[0] == "M":
            return road_x(S[e[1]])
        g = sg[e[1]]
        if (is_end and d >= g["f"]) or (not is_end and d <= g["s"]):
            return g["xe"] if is_end else g["xs"]
        x = road_x(d)
        if g["xe"] - g["xs"] < 2 * RM_SNAP:
            if is_end:
                return g["xe"] if g["xe"] - x <= x - g["xs"] else g["xs"]
            return g["xs"] if x - g["xs"] <= g["xe"] - x else g["xe"]
        return inner(g["row"], min(max(x, g["xs"] + RM_SNAP), g["xe"] - RM_SNAP))

    links = []
    for key in order:
        ev, ea, fa, sb = lk[key]
        ra, rb = e_row(ev), e_row(ea)
        if ra == rb:  # 同じ行：前の矢線の終点から、後の矢線の始点へ
            xa = road_x(S[ev[1]]) if ev[0] == "M" else sg[ev[1]]["xe"]
            xb = road_x(S[ea[1]]) if ea[0] == "M" else sg[ea[1]]["xs"]
        else:
            xa, xb = at_point(ev, fa, True), at_point(ea, sb, False)
        links.append(dict(same=ra == rb, ra=ra, rb=rb, xa=xa, xb=xb, late=fa > sb))
    return sg, nodes, links, miles


def _line(ax, x1, y1, x2, y2, color, lw, style, arrow, z=3.0):
    """VBA の DrawLine（style：solid／dash＝破線／dot＝丸い点線。arrow なら終わりに小さな三角）"""
    if abs(x2 - x1) < 0.5 and abs(y2 - y1) < 0.5:
        return
    ls = {"solid": "-", "dash": (0, (3.5, 2.0)), "dot": (0, (0.6, 1.8))}[style]
    ax.plot([x1, x2], [y1, y2], color=color, lw=lw, ls=ls, solid_capstyle="butt",
            dash_capstyle="round" if style == "dot" else "butt", zorder=z)
    if arrow:
        L = math.hypot(x2 - x1, y2 - y1)
        ux, uy = (x2 - x1) / L, (y2 - y1) / L
        hl, hw = 1.5 + 1.4 * lw, 0.7 + 0.8 * lw
        bx, by = x2 - ux * hl, y2 - uy * hl
        ax.add_patch(Polygon([(x2, y2), (bx - uy * hw, by + ux * hw), (bx + uy * hw, by - ux * hw)], closed=True,
                             facecolor=color, edgecolor="none", zorder=z))


def draw_net(ax, acts, c, rows, act_rw, sg, nodes, links, miles, yrow, pos, road_x, x_left, x_right):
    """VBA の RoadDraw：矢線（区間を結合点で区切る。短いものは⊂⊃）→ つながり → 結合点 → マイルストーン"""
    S = c["S"]
    r = RM_NODE_D / 2
    by_pos = sorted(pos, key=lambda rw: pos[rw])

    def rad(kind):
        return 5.0 if kind == "M" else r

    def kind_at(rw, x):  # その点の結合点の種類（◆が優先）
        k = "O"
        for nd in nodes[rw]:
            if abs(nd[0] - x) < 0.5 and nd[1] == "M":
                k = "M"
        return k

    occ = [[] for _ in rows]  # 行の使っている範囲（矢線・余裕の点線）
    for g in sg:
        occ[g["row"]].append((g["xs"], g["xe"]))

    def row_free(rw, x1, x2):
        if any(o1 < x2 - 0.5 and x1 + 0.5 < o2 for o1, o2 in occ[rw]):
            return False
        return not any(nd[1] == "M" and x1 + 0.5 < nd[0] < x2 - 0.5 for nd in nodes[rw])

    def node_near(rw, x):
        return any(abs(nd[0] - x) < RM_NODE_D for nd in nodes[rw])

    def clear(x, ra, rb):  # 縦の線が、間の行の結合点を通らないか
        p1, p2 = sorted((pos[ra], pos[rb]))
        for rw in by_pos[p1 + 1:p2]:
            if any(abs(nd[0] - x) < rad(nd[1]) + 1.5 for nd in nodes[rw]):
                return False
        return True

    def straight(x1, y1, r1, x2, y2, r2, clr):  # 結合点どうしを結ぶ破線の矢印（円にかからないよう縮める）
        d = math.hypot(x2 - x1, y2 - y1)
        if d <= r1 + r2 + 1:
            return
        ux, uy = (x2 - x1) / d, (y2 - y1) / d
        _line(ax, x1 + ux * r1, y1 + uy * r1, x2 - ux * r2, y2 - uy * r2, clr, 0.75, "dash", True)

    # 1) 矢線：区間を、その中の結合点で区切って、区切りごとに矢印。短い区間は両端の○をつないだ形
    for g in sg:
        y = yrow[g["row"]]
        clr = PALETTE[(rows[g["row"]]["purp"] - 1) % 8]
        if g["short"]:
            ax.add_patch(FancyBboxPatch((g["xs"] - r, y - r), g["xe"] - g["xs"] + 2 * r, 2 * r,
                                        boxstyle=f"round,pad=0,rounding_size={r}", facecolor="white",
                                        edgecolor=clr, lw=1.25, zorder=5))
            continue
        pts = []
        for x in sorted(nd[0] for nd in nodes[g["row"]] if g["xs"] - 0.5 <= nd[0] <= g["xe"] + 0.5):
            if not pts or x - pts[-1] >= 0.5:
                pts.append(x)
        for x1, x2 in zip(pts, pts[1:]):
            r1, r2 = rad(kind_at(g["row"], x1)), rad(kind_at(g["row"], x2))
            if x2 - x1 > r1 + r2 + 1:
                _line(ax, x1 + r1, y, x2 - r2, y, clr, 1.75, "solid", True)

    # 2) つながり（ダミーは破線の矢印、余裕・待ちは点線）
    for L in links:
        ra, rb, xa, xb = L["ra"], L["rb"], L["xa"], L["xb"]
        ya, yb = yrow[ra], yrow[rb]
        rA, rB = rad(kind_at(ra, xa)), rad(kind_at(rb, xb))
        if L["same"] and L["late"]:  # 同じ行で日程が逆転：上を回る赤の破線
            yt = ya - r - 6
            _line(ax, xa, ya - rA, xa, yt, RED, 1, "dash", False)
            _line(ax, xa, yt, xb, yt, RED, 1, "dash", False)
            _line(ax, xb, yt, xb, ya - rB, RED, 1, "dash", True)
            continue
        if L["same"]:  # 同じ行：前の矢線の終点から後の矢線の始点まで点線（間に別の矢線があれば上を回る）
            if xb - xa > rA + rB + 1:
                if row_free(ra, xa, xb):
                    _line(ax, xa + rA, ya, xb - rB, ya, DUMMY, 0.9, "dot", False)
                    occ[ra].append((xa, xb))
                else:
                    yt = ya - r - 5
                    _line(ax, xa, ya - rA, xa, yt, DUMMY, 0.75, "dash", False)
                    _line(ax, xa, yt, xb, yt, DUMMY, 0.75, "dash", False)
                    _line(ax, xb, yt, xb, ya - rB, DUMMY, 0.75, "dash", True)
            continue
        sgn = 1 if yb > ya else -1
        dx = xb - xa
        if L["late"]:  # 先行作業の終わる前に始まる（工程データのチェック列にも指摘が出る）
            straight(xa, ya, rA, xb, yb, rB, RED)
        elif dx <= RM_VERT_TOL:  # ほぼ同じ日：縦のダミー
            if clear(xa, ra, rb) and clear(xb, ra, rb):
                straight(xa, ya, rA, xb, yb, rB, DUMMY)
            else:  # 間の行の結合点を通ってしまうときは、右に避ける
                xs2 = max(xa, xb) + r + 5
                y2, y3 = ya + sgn * (r + 6), yb - sgn * (r + 6)
                d = math.hypot(xs2 - xa, y2 - ya)
                _line(ax, xa + (xs2 - xa) / d * rA, ya + (y2 - ya) / d * rA, xs2, y2, DUMMY, 0.75, "dash", False)
                _line(ax, xs2, y2, xs2, y3, DUMMY, 0.75, "dash", False)
                d = math.hypot(xb - xs2, yb - y3)
                _line(ax, xs2, y3, xb - (xb - xs2) / d * rB, yb - (yb - y3) / d * rB, DUMMY, 0.75, "dash", True)
        elif row_free(ra, xa, xb) and not node_near(ra, xb) and clear(xb, ra, rb):
            _line(ax, xa + rA, ya, xb, ya, DUMMY, 0.9, "dot", False)  # 先行の行で余裕を引いてからダミー
            occ[ra].append((xa, xb))
            _line(ax, xb, ya, xb, yb - sgn * rB, DUMMY, 0.75, "dash", True)
        elif row_free(rb, xa, xb) and not node_near(rb, xa) and clear(xa, ra, rb):
            _line(ax, xa, ya + sgn * rA, xa, yb, DUMMY, 0.75, "dash", True)  # 後続の行へダミーを下ろしてから余裕
            _line(ax, xa, yb, xb - rB, yb, DUMMY, 0.9, "dot", False)
            occ[rb].append((xa, xb))
        else:
            straight(xa, ya, rA, xb, yb, rB, DUMMY)

    # 3) 結合点（○。◆と同じ点、短い区間の両端には描かない）
    shorts = [(g["row"], g["xs"]) for g in sg if g["short"]] + [(g["row"], g["xe"]) for g in sg if g["short"]]
    for rw in range(len(rows)):
        drawn = []
        for nd in nodes[rw]:
            if nd[1] == "M" or kind_at(rw, nd[0]) == "M" or any(abs(nd[0] - x) < 0.5 for x in drawn):
                continue
            if any(sr == rw and abs(sx - nd[0]) < 0.5 for sr, sx in shorts):
                continue
            drawn.append(nd[0])
            ax.add_patch(Circle((nd[0], yrow[rw]), r, facecolor="white", edgecolor="#404040", lw=0.75, zorder=5))

    # 4) マイルストーン：◆
    for i in miles:
        x, y = road_x(S[i]), yrow[act_rw[i]]
        ax.add_patch(Polygon([(x, y - 5), (x + 5, y), (x, y + 5), (x - 5, y)], closed=True, facecolor=MILE,
                             edgecolor="none", zorder=6))

    # 5) 文字（VBA の RoadDraw と同じ順）：◆の右上に名前と日付 → 矢線の上に項目（中央・始点から・終点まで）
    #    → 項目が1つも書けなかった行は、最初の矢線（◆）の左、矢線の下の段、それでもだめなら重なっても上に
    #    → 矢線の下に期間（中央・始点から・終点まで。入らなければ書かない）
    up = [[] for _ in rows]
    lo = [[] for _ in rows]

    def free(lst, x1, x2):
        return not any(a1 < x2 + 3 and x1 < a2 + 3 for a1, a2 in lst)

    def lab_x(x1, x2, m, w):  # VBA の RoadLabelX
        x = (x1 + x2) / 2 - w / 2 if m == 1 else (x1 - r if m == 2 else x2 + r - w)
        return min(max(x, x_left + 2), x_right - 2 - w)

    def put_name(rw, line, xl, w, txt):
        (up if line == 1 else lo)[rw].append((xl, xl + w))
        ax.text(xl + w / 2, yrow[rw] + (-9 if line == 1 else 9), txt, fontsize=7.5,
                color=PALETTE[(rows[rw]["purp"] - 1) % 8], weight="bold", ha="center", va="center", zorder=6)

    first_sg, first_l, first_m = {}, {rw: x_right for rw in range(len(rows))}, {}
    for k in range(len(sg) - 1, -1, -1):
        first_sg[sg[k]["row"]] = k
    for g in sg:
        first_l[g["row"]] = min(first_l[g["row"]], g["xs"] - r)
    for i in miles:
        rw, x = act_rw[i], road_x(S[i])
        first_l[rw] = min(first_l[rw], x - 5)
        if rw not in first_m or x < road_x(S[first_m[rw]]):
            first_m[rw] = i
    for i in miles:
        x, y = road_x(S[i]), yrow[act_rw[i]]
        nm = (acts[i].get("disp") or acts[i]["name"]).replace("\n", " ")
        txt = f"{nm} {md(S[i])}"
        w = v5.tw(txt, 8) + 6
        xl = min(x + 6, x_right - w)  # 右端からはみ出さない（VBA と同じ見積もり）
        if free(up[act_rw[i]], xl, xl + w):
            up[act_rw[i]].append((xl, xl + w))
            ax.text(xl, y - 9, txt, fontsize=7.5, color=MILE, weight="bold", va="center", zorder=6)
    done = set()
    for g in sg:  # 項目（矢線の上）
        rw = g["row"]
        txt = rows[rw]["label"]
        w = v5.tw(txt, 8) + 6
        for m in (1, 2, 3):
            xl = lab_x(g["xs"], g["xe"], m, w)
            if free(up[rw], xl, xl + w):
                put_name(rw, 1, xl, w, txt)
                done.add(rw)
                break
    for rw in range(len(rows)):  # 項目が1つも書けなかった行
        if rw in done:
            continue
        txt = rows[rw]["label"]
        w = v5.tw(txt, 8) + 6
        left = min(max(first_l[rw] - 3 - w, x_left + 2), x_right - 2 - w)
        if free(up[rw], left, left + w):
            put_name(rw, 1, left, w, txt)
            continue
        placed = False
        for m in (1, 2, 3, 4):
            if m == 4:
                xl = left
            elif rw in first_sg:
                g = sg[first_sg[rw]]
                xl = lab_x(g["xs"], g["xe"], m, w)
            else:
                x = road_x(S[first_m[rw]])
                xl = lab_x(x, x, 1, w)
            if free(lo[rw], xl, xl + w):
                put_name(rw, 2, xl, w, txt)
                placed = True
                break
        if not placed:
            xl = lab_x(sg[first_sg[rw]]["xs"], sg[first_sg[rw]]["xe"], 1, w) if rw in first_sg else left
            put_name(rw, 1, xl, w, txt)
    for g in sg:  # 期間（矢線の下）
        rw = g["row"]
        txt = span_text_md(g["s"], g["e"])
        w = v5.tw(txt, 7) + 6
        for m in (1, 2, 3):
            xl = lab_x(g["xs"], g["xe"], m, w)
            if free(lo[rw], xl, xl + w):
                lo[rw].append((xl, xl + w))
                ax.text(xl + w / 2, yrow[rw] + 9, txt, fontsize=6.5, color=DARK, ha="center", va="center", zorder=6)
                break


def render(acts, c, ph, zn, path, title, unit="千円", fy_m=4, year=False):
    S, F = c["S"], c["F"]
    rows, act_rw, seq = road_rows(acts, c, zn, ph["act_phase"])
    min_s, max_e = min(S), max(last_day(S, F, i) for i in range(len(acts)))
    y0, y_e = fiscal_year(min_s, fy_m), fiscal_year(max_e, fy_m)
    n_fy = y_e - y0 + 1
    if year:  # 目盛り「年」：年度ごとの列
        m0, n_mon = None, n_fy
    else:
        m0, n_mon = road_timeline(min_s, max_e, y0, n_fy, fy_m)
    use_amt = any(a.get("amount") for a in acts)
    if use_amt:
        amt, tot = road_amounts(acts, c, rows, act_rw, y0, n_fy, fy_m)

    # 列（pt）
    widths = []
    use_ph = bool(ph["names"])  # 期の列（期を使っているとき）
    if use_ph:
        widths.append(8 * CH)
    if zn["puse"]:
        widths.append(12 * CH)
    cq = 0 if use_ph else None
    cp = (1 if use_ph else 0) if zn["puse"] else None
    c0 = len(widths)
    mon_w = max(1.6, 110 / n_mon) * CH  # 目盛りの列（月か年度。全部で110文字分。項目・期間は矢線の上下に書く）
    widths += [mon_w] * n_mon
    cm = len(widths)
    if use_amt:
        widths += [11 * CH] * (n_fy + 1)
    xs = [10.0]
    for w in widths:
        xs.append(xs[-1] + w)

    # 行（pt）
    levels = phase_levels(ph) if ph["names"] else {}
    n_lv = max(levels.values()) if levels else 0
    hs = [24, 16, 8] + [16] * n_lv + [16, 16] + [32] * len(seq) + \
         ([22] if use_amt else []) + [10, 16]
    ys = [0.0]
    for h in hs:
        ys.append(ys[-1] + h)
    r_h1 = 3 + n_lv
    r_h2 = r_h1 + 1
    r_first = r_h2 + 1
    r_last = r_first + len(rows) - 1
    r_tot = r_last + 1 if use_amt else None
    r_note = (r_tot or r_last) + 2
    W, H = xs[-1] + 10, ys[-1] + 4

    fig = plt.figure(figsize=(W / 72, H / 72), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(H, 0)
    ax.axis("off")

    def cell(r1, c1, r2, c2):
        return xs[c1], ys[r1], xs[c2 + 1] - xs[c1], ys[r2 + 1] - ys[r1]

    def head(r1, c1, r2, c2, txt):
        x, y, w, h = cell(r1, c1, r2, c2)
        ax.add_patch(Rectangle((x, y), w, h, facecolor=NAVY, edgecolor="white", lw=0.5, zorder=1))
        ax.text(x + w / 2, y + h / 2, txt, fontsize=8, color="white", weight="bold", ha="center", va="center", zorder=2)

    def road_x(d):  # VBA の RoadX（目盛りの外は端に寄せる）
        if year:  # 年度の列の中を日割り
            fy = fiscal_year(int(d), fy_m)
            fs, fe = dt.date(fy, fy_m, 1).toordinal(), dt.date(fy + 1, fy_m, 1).toordinal()
            x = xs[c0] + (fy - y0 + (d - fs) / (fe - fs)) * mon_w
        else:
            d = dt.date.fromordinal(int(d))
            mi = d.year * 12 + d.month - 1 - m0
            x = xs[c0] + (mi + (d.day - 1) / calendar.monthrange(d.year, d.month)[1]) * mon_w
        return min(max(x, xs[c0]), xs[c0] + n_mon * mon_w)

    ax.text(10, ys[0] + 12, f"{title}　ロードマップ", fontsize=14, weight="bold", va="center")
    ax.text(10, ys[1] + 8, f"第1版　作成日：2026/11/05　工期：{span_text(min_s, max_e)}", fontsize=9, va="center",
            color="#333333")

    # 見出し
    if cq is not None:
        head(r_h1, cq, r_h2, cq, "期")
    if cp is not None:
        head(r_h1, cp, r_h2, cp, "目的")
    # 目盛りの見出し：上は年度の範囲を1つのマスに、下は「年」なら年度、「月」なら月
    def fy_txt(y):
        return f"{y}年度" if fy_m != 1 else f"{y}年"
    head(r_h1, c0, r_h1, c0 + n_mon - 1,
         fy_txt(y0) if n_fy == 1 else f"{fy_txt(y0)}～{fy_txt(y0 + n_fy - 1)}")
    for k in range(n_mon):
        x, y, w, h = cell(r_h2, c0 + k, r_h2, c0 + k)
        ax.add_patch(Rectangle((x, y), w, h, facecolor="#F2F2F2", edgecolor="none", zorder=0.5))
        ax.text(x + w / 2, y + h / 2, fy_txt(y0 + k) if year else str((m0 + k) % 12 + 1), fontsize=7, ha="center",
                va="center")
    if use_amt:
        head(r_h1, cm, r_h1, cm + n_fy, f"金額（{unit}）" if unit else "金額")
        for f in range(n_fy):
            head(r_h2, cm + f, r_h2, cm + f, f"{y0 + f}年度" if fy_m != 1 else f"{y0 + f}年")
        head(r_h2, cm + n_fy, r_h2, cm + n_fy, "合計")

    # 罫線
    r_end = r_tot if use_amt else r_last
    for k in range(n_mon + 1):  # 年度の境目は濃い線、月は薄い線（合計の行は結合しているので、両端だけ下まで）
        x = xs[c0 + k]
        if k == 0 or k == n_mon:
            ax.plot([x, x], [ys[r_h1], ys[r_end + 1]], color=MID, lw=0.8, zorder=1.2)
        elif year or (m0 + k) % 12 == fy_m - 1:  # 上の見出しは1つのマスなので、下の段から
            ax.plot([x, x], [ys[r_h2], ys[r_last + 1]], color=MID, lw=0.8, zorder=1.2)
        else:
            ax.plot([x, x], [ys[r_h2], ys[r_last + 1]], color=GRID, lw=0.5, zorder=0.6)
    for r in range(r_first, r_end + 1):
        ax.plot([xs[0], xs[-1]], [ys[r + 1], ys[r + 1]], color=GRID, lw=0.5, zorder=0.6)
    for cc in range(1, c0 + 1):  # 左の欄の区切り（合計の行は結合しているので、目盛りの始まりだけ）
        ax.plot([xs[cc], xs[cc]], [ys[r_h1], ys[(r_end if cc == c0 else r_last) + 1]], color=MID, lw=0.6, zorder=1.2)
    if use_amt:
        ax.plot([xs[cm], xs[cm]], [ys[r_h1], ys[r_end + 1]], color=DARK, lw=1.5, zorder=1.3)
    ax.add_patch(Rectangle((xs[0], ys[r_h1]), xs[-1] - xs[0], ys[r_end + 1] - ys[r_h1], facecolor="none",
                           edgecolor=DARK, lw=0.8, zorder=1.4))
    ax.plot([xs[0], xs[-1]], [ys[r_h2 + 1], ys[r_h2 + 1]], color=DARK, lw=0.8, zorder=1.4)

    # 項目の行
    for q, rw in enumerate(seq):
        r = r_first + q
        if use_amt:
            for f in range(n_fy + 1):
                v = amt[rw][f] if f < n_fy else sum(amt[rw])
                if v:
                    x, y, w, h = cell(r, cm + f, r, cm + f)
                    ax.text(x + w - 4, y + h / 2, f"{v:,.0f}", fontsize=7.5, ha="right", va="center",
                            weight="bold" if f == n_fy else "normal")
    # 矢線図（行ごとの矢線の区間・結合点・つながり）
    yrow, pos = {}, {}
    for q, rw in enumerate(seq):
        yrow[rw] = ys[r_first + q] + 17  # 矢線の上に項目、下に期間
        pos[rw] = q
    x_right = xs[c0] + n_mon * mon_w
    sg, nodes, links, miles = road_net(acts, c, act_rw, len(rows), road_x)
    draw_net(ax, acts, c, rows, act_rw, sg, nodes, links, miles, yrow, pos, road_x, xs[c0], x_right)
    # 期・目的（続く行を結合して塗る。目的は期の中で）
    for col, keyf, namef in ((cq, lambda k: rows[k]["phase"],
                              lambda k: ph["names"][rows[k]["phase"] - 1] if rows[k]["phase"] else "共通"),
                             (cp, lambda k: (rows[k]["phase"], rows[k]["purp"]),
                              lambda k: zn["pnames"][rows[k]["purp"] - 1])):
        if col is None:
            continue
        q0 = 0
        for q in range(len(seq)):
            if q == len(seq) - 1 or keyf(seq[q + 1]) != keyf(seq[q]):
                x, y, w, h = cell(r_first + q0, col, r_first + q, col)
                ax.add_patch(Rectangle((x, y), w, h, facecolor=PURP_FILL, edgecolor="none", zorder=0.8))
                ax.text(x + w / 2, y + h / 2, namef(seq[q]), fontsize=8, weight="bold",
                        color=NAVY, ha="center", va="center", zorder=2)
                ax.plot([x, x + w], [y + h, y + h], color=MID, lw=0.6, zorder=1.2)
                q0 = q + 1
    if use_amt:
        x, y, w, h = cell(r_tot, 0, r_tot, len(widths) - 1)
        ax.add_patch(Rectangle((x, y), w, h, facecolor="#F2F2F2", edgecolor="none", zorder=0.5))
        ax.plot([x, x + w], [y + 1, y + 1], color=DARK, lw=0.6, zorder=1.5)
        ax.plot([x, x + w], [y - 1, y - 1], color=DARK, lw=0.6, zorder=1.5)
        if c0 > 0:
            x, y, w, h = cell(r_tot, 0, r_tot, c0 - 1)
            ax.text(x + w / 2, y + h / 2, "合計", fontsize=8, weight="bold", ha="center", va="center")
        else:
            x, y, w, h = cell(r_tot, c0, r_tot, c0)
            ax.text(x + 6, y + h / 2, "合計", fontsize=8, weight="bold", va="center")
        for f in range(n_fy + 1):
            x, y, w, h = cell(r_tot, cm + f, r_tot, cm + f)
            ax.text(x + w - 4, y + h / 2, f"{tot[f]:,.0f}", fontsize=7.5, weight="bold", ha="right", va="center")

    # 期の帯
    if n_lv:
        if c0 > 0:
            ax.text(14, ys[3] + 8, "期", fontsize=8, va="center")
        for p, nm in enumerate(ph["names"], start=1):
            x1, x2 = road_x(ph["minS"][p]), road_x(ph["maxF"][p])
            t = ys[2 + levels[p]] + 2
            ax.add_patch(Rectangle((x1, t), max(x2 - x1, 6), 12, facecolor=PHASE_FILL, edgecolor="none", zorder=1))
            ax.text(x1 + 3, t + 6, f"{nm}（{span_text(ph['minS'][p], ph['last'][p])}）", fontsize=7.5, weight="bold",
                    color=NAVY, va="center", zorder=2)
    ax.text(10, ys[r_note] + 8, "矢線（○→○）＝作業のある期間（上に項目、下に期間。14日までのすき間はつなぐ）"
            "　破線の矢印＝前後のつながり（ダミー）　点線＝余裕・待ち　◆＝マイルストーン" +
            ("　金額は年度ごとの工事する日の数で分けています" if use_amt else ""), fontsize=8, color=DARK, va="center")
    fig.savefig(path, dpi=150, facecolor="white")
    plt.close(fig)
    return dict(rows=[(rows[k]["label"], span_text(rows[k]["s"], rows[k]["e"])) for k in seq],
                totals=(tot if use_amt else None), n_fy=n_fy, y0=y0)


def big_acts():
    """4期・約150件（2026～2029年度）。まとめあり。金額は作業ごとに適当に付ける"""
    import big_sample
    rows = big_sample.make_rows(use_groups=True)
    # big_sample は期の総合試運転・引渡し（F{期}-010/020）と第1～4工区の試験の作業IDが重なるので、
    # 期の総合試運転・引渡しを G{期}-010/020 にする（つながりを正しく描くため）
    for k, r in enumerate(rows):
        z, kj, p, g, aid, nm, disp, co, d, pr = r
        ph = p[:-1]
        if nm.endswith("総合試運転・検査"):
            aid = f"G{ph}-010"
        elif nm.endswith("引渡し"):
            aid, pr = f"G{ph}-020", f"G{ph}-010"
        elif aid.startswith("A") and pr:
            pr = f"G{int(ph) - 1}-020"
        rows[k] = (z, kj, p, g, aid, nm, disp, co, d, pr)
    starts = {f"{p}期": dt.date(2025 + p, 4, 1).toordinal() for p in range(1, 5)}
    acts = big_sample.make_acts(rows, starts)
    rnd = random.Random(7)
    for a in acts:
        a["amount"] = 0 if a["dur"] == 0 else rnd.choice([500, 800, 1200, 2000, 3500, 6000])
    return acts


if __name__ == "__main__":
    outdir = sys.argv[1]
    big = "--big" in sys.argv[2:]
    year = "--year" in sys.argv[2:]
    if big:
        v3.set_calendar({})
        acts = big_acts()
    else:
        v3.set_calendar(v3.load_sample_calendar())
        acts = v5.make_acts()
    c = compute(acts, is_hol=v3.is_hol)
    ph = collect_phases(acts, c)
    zn = collect_zones(acts)
    res = render(acts, c, ph, zn, f"{outdir}/roadmap{'_big' if big else ''}{'_year' if year else ''}.png",
                 "○○設備更新工事（サンプル）", year=year)
    print(f"行 {len(res['rows'])}  年度 {res['y0']}～{res['y0'] + res['n_fy'] - 1}")
    for lbl, sp in res["rows"]:
        print(f"  {lbl:16s} {sp}")
    if res["totals"]:
        print("  年度ごとの金額:", [f"{v:,.0f}" for v in res["totals"]])
