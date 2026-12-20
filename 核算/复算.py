"""从项目根目录运行 python3 核算/复算.py。依赖 openpyxl，重写同目录的分项核算.csv。"""
import csv
import math
import re
from pathlib import Path

from openpyxl import load_workbook

here = Path(__file__).resolve().parent
data = here.parent / "data"
rows = []


def record(system, name, value, unit, basis):
    rows.append((system, name, f"{value:.6f}".rstrip("0").rstrip("."), unit, basis))


def same(a, b):
    if not math.isclose(a, b, abs_tol=1e-6):
        raise ValueError(f"分项校核失败，{a} 与 {b} 不一致")


# data1 按单位及上下文提取，避免将千位分隔符、人均取整值或 m³ 中的 3 当新数据。
raw = (data / "data1").read_text(encoding="utf-8").replace(",", "")


def numbers(pattern):
    return [float(s) for s in re.search(pattern, raw).groups()]


med_e, med_kw = numbers(r"主医院\s*([\d.]+) GWh/a、([\d.]+) kW")
med_d, med_w = numbers(r"水：([\d.]+) m³/d、([\d.]+) m³/a")
med_peak, med_cold = numbers(r"冷：([\d.]+) kW、([\d.]+) MWh")
intensity, = numbers(r"终端电为\s*([\d.]+)")
annual = numbers(r"冷量按 (\d+)/(\d+)/(\d+)")
peak = numbers(r"峰值 (\d+)/(\d+)/(\d+)")
litres, hot, cold = numbers(r"淡水按 (\d+) L/人·天（其中热水 (\d+) L、冷水 (\d+) L")
same(med_d * 365, med_w)
same(hot + cold, litres)

book = load_workbook(data / "公共建筑电水冷核算.xlsx", data_only=True)
table, energy, water = (book[key] for key in ("建筑汇总", "电冷分项", "淡水分项"))
people = table["G21"].value
details = list(table.iter_rows(min_row=6, max_row=13, min_col=2, max_col=9, values_only=True))
totals = [sum(col) for col in list(zip(*details))[1:]]
for col, total in enumerate(totals, start=3):
    same(total, table.cell(14, col).value)
area, pub, pub_kw, pub_d, pub_w, pub_peak, pub_cold = totals
for col, total in zip("HIJK", [pub * 1000, pub_kw, pub_peak, pub_cold]):
    same(sum(c.value or 0 for c in energy[col][5:21]), total)
same(sum(c.value for c in water["I"][5:15]), pub_w)
same(pub_d * 365, pub_w)
same(water["C19"].value, hot)
same(water["C20"].value, cold)
for i, (name, _, e, kw, _, w, cp, cy) in enumerate(details, 6):
    for key, v, u in [("电", e * 1000, "MWh/a"), ("电峰", kw, "kW"), ("水", w, "m³/a"),
                      ("冷峰", cp, "kW"), ("冷量", cy, "MWh冷/a")]:
        record("公建", name + " · " + key, v, u, f"建筑汇总 第{i}行")
for key, v, u in [("年电", pub * 1000, "MWh/a"), ("电峰", pub_kw, "kW"), ("年水", pub_w, "m³/a"),
                  ("冷峰", pub_peak, "kW"), ("年冷", pub_cold, "MWh冷/a")]:
    record("公建", "八项合计 · " + key, v, u, "建筑汇总 第6至13行")
for key, v, u in [("年电", med_e * 1000, "MWh/a"), ("电峰", med_kw, "kW"), ("年水", med_w, "m³/a"),
                  ("冷峰", med_peak, "kW"), ("年冷", med_cold, "MWh冷/a")]:
    record("医疗", "主医院 · " + key, v, u, "data1，诊所在院坊")

areas = [200000, 16000, 6000]
home_e = sum(areas) * intensity / 1e6
home_cold = sum(a * q for a, q in zip(areas, annual)) / 1000
home_peak = sum(a * q for a, q in zip(areas, peak)) / 1000
record("院坊", "电", home_e, "GWh/a", "222000 m² × data1 强度")
record("院坊", "年冷", home_cold, "MWh冷/a", "住宅、配套、地下分算")
record("院坊", "冷峰", home_peak, "kW", "逐区面积乘峰值强度")
record("院坊", "建筑总冷峰", home_peak + med_peak + pub_peak, "kW", "院坊、主医院与公建八项直接相加")
record("院坊", "居民热水", people * hot * 365 / 1000 * 4.18 * 40 / 3600, "MWh/a", "按温升40 K")

# 交通与工业，所有总图折线均以米为单位。
def length(*points):
    return sum(math.dist(a, b) for a, b in zip(points, points[1:]))


t1, t2, g1, g2, g3 = (0, 294), (491.35, 246), (330.62, 459.20), (286.05, 388), (370, 385)
berth = (483.97, 347.43)
rail = length(t1, (0, 143.92), (143.92, 0), (347.43, 0), (491.35, 143.92), t2)
l1 = length(t1, (0, 268), (124, 268), (124, 198), (201, 198), (201, 132),
            (292, 132), (292, 198), (371, 198), (371, 246), t2)
l2 = length(t1, (10, 294), (10, 274), (124, 274), (124, 245), (201, 245))
for key, v in [("C", rail), ("L1", l1), ("L2", l2), ("WG", math.dist(berth, g3)),
               ("小船", math.dist((110.69, 347.43), g2)), ("G3—G1", math.dist(g3, g1)),
               ("G3—G2", math.dist(g3, g2)), ("G1—G2", math.dist(g1, g2))]:
    record("交通", key + " 站点中心距或折线", v, "m", "交通册第一节，坐标取到厘米")
dry = 296 + 49.5 + 13.2 + 39
record("农业", "玻璃步廊产量差额", dry + 129 - 4400 * 12 * 30 * 330 / 1e6, "t干基/a", "农业V1.5 组分减理论产量")
strips = []
with (here.parent / "交通设计" / "步廊分段.csv").open(encoding="utf-8-sig") as source:
    for label, x, y, width, height, run, surface, _ in list(csv.reader(source))[1:]:
        x, y, w, h = map(float, (x, y, width, height))
        same(min(w, h), 12)
        same(w * h, float(surface))
        same(max(w, h), float(run))
        if min(x, y, 491.35 - x - w, 347.43 - y - h, x + y - 143.92, 347.43 + y - x - w) < 0:
            raise ValueError(f"{label} 越过岸界")
        for name, a, b, c, d in strips:
            if min(x + w, a + c) > max(x, a) and min(y + h, b + d) > max(y, b):
                raise ValueError(f"{name} 与 {label} 的采光面重叠")
        strips.append((label, x, y, w, h))
surface = sum(w * h for _, x, y, w, h in strips)
record("农业", "候选步廊投影", surface, "m²", "步廊分段.csv 逐段核界与交叠")
record("农业", "候选步廊展开", surface / 12, "m", "只数水平采光段")
for ratio in [1, .95, .90]:
    record("农业", f"有效受光{ratio:.0%}时理论产量", surface * ratio * 30 * 330 / 1e6, "t干基/a", "年330天")
record("交通", "A1到T1", dry, "t干基/a", "P1 + P2 + P3，129 t纤维留场")
record("交通", "L1含回箱双倍峰日", 2 * (dry + 66) / 330, "t/d", "四班共4 t")
record("交通", "工业件保守运量", (245 + 229.72 + 11.08 + 130) / 250, "t/d", "进料、交付、跨厂各过磅一次")
same(245, 229.72 + 11.08 + 4.20)
same(6000, 5400 + 360 + 120 + 100 + 2.48 + 17.52)
# 逐小时核对供气和用气的相位，四种班次见工业排班册。非合格日停开这些批次。
cycle = "2342321323423"
calendar = cycle * 4 + "4" + cycle * 8 + "1" + cycle * 5
stock = [13.25]
for shift in calendar:
    for hour in range(8, 15):
        change = 4000 / 223 / 6 if hour >= 9 else 0
        if shift in "123" and hour in (8, 9, 10, 12, 13):
            change -= 2350 / 188 / 5
        if shift in "24" and 9 <= hour < 13:
            change -= 1080 / 120 / 4
        if shift in "34" and hour in (9, 10, 11, 13):
            change -= 570 / 120 / 4
        stock.append(stock[-1] + change)
same(stock[-1], stock[0])
if min(stock) < 0 or max(stock) > 21:
    raise ValueError("额定年氢周转超出可用库存范围")
record("工业", "氢周转低点", min(stock), "kg", "额定年223个有效日，期初13.25 kg")
record("工业", "氢周转高点", max(stock), "kg", "逐小时，未含开停损失")
traffic = (429600 + 20000 + 200 + 17600 + table["C20"].value * 1000) / 1e6
transport_work = (50 + 1000 + 300 + 700 + 1000 + 2000 + 1300) / 1e6
record("交通", "交通与充电", traffic, "GWh电/a", "交通稿§3 + 建筑汇总 C20")
record("交通", "物流", transport_work, "GWh轴/a", "交通稿§3 七项")

# 供回干线、池水和水厂。
trunk = length(t1, (124, 294), (124, 132), (371, 132), (371, 246), t2)
shared = length((270.5, 103.5), (270.5, 132), (371, 132), (371, 246))
sea = shared + length((371, 246), t2, (491.35, 347.43), berth, g3, g1)
record("管网", "季节单程", trunk, "m", "T1至T2，不含支管")
record("管网", "供回充水量", math.pi * 0.125**2 * trunk * 2, "m³", "净内径250 mm")
record("管网", "热站至陆泉", shared + 42, "m", "公共段加42 m")
record("管网", "热站至G1", sea, "m", "东岸、专泊、G3、G1")
land_heat = sum(25 * .12 * 7.2 + 250 * 4.18 * (t - 15) / 3600 for t in [42, 38, 34, 28])
island_heat = 180 * .12 * 7.2 + 1440 * 4.18 * 21 / 3600
record("温泉", "池体热", land_heat + island_heat, "MWh/a", "四热池及G1三阶，按选型温度")
record("温泉", "含25%附加", (land_heat + island_heat) * 1.25, "MWh/a", "管损已含，预算400")
for loss in [7, 10]:
    record("温泉", f"每米{loss}W时池体加管损", land_heat + island_heat + (sea + 42) * 2 * loss * .0072,
           "MWh/a", "池体加7200h管损，不再叠加25%")
pool = 6 * 25 + 180 * .8 + 280 * 1.2 + 420 * 1.2 + 361 * .8 + 64 * .3
life = people * litres * 365 / 1000
flush = people * 16 * 365 / 1000
fresh = life - flush + med_w + 2400 + 400 + 165 + 1825 + 60 + 10 * pool
reuse = flush + 3600 + 200
influent = (life + med_w) * .9 + 5400 + 550 + 165 + 365 + 60 + 8.5 * pool
net = influent * .98
peak_day = (life / 365 + med_d) * .9 + 5950 / 250 + .5 + 1 + 1 + pool * .025 + 80
same(fresh, (fresh + reuse - influent) + .02 * influent + (net - reuse))
for key, v, basis in [
    ("院坊生活服务水", life - pub_w, "全居民水量扣八项在外人时"),
    ("基准新水需求", fresh, "污水册第一节九项新水"), ("停回用新水", fresh + reuse, "空气间隙补水"),
    ("市政进水", influent, "两类生活水90%回流，加工业与服务、排池"),
    ("净产水", net, "进厂量×98%"), ("已列中水", reuse, "居民冲厕和两类工业"),
    ("目标回用缺口", net * .4 - reuse, "40%按净产水为分母"),
    ("仅已列用户时尾水", net - reuse, "净产水减已列中水"), ("目标下尾水", net * .6, "不再返厂情景")]:
    record("水务", key, v, "m³/a", basis)
record("水务", "池容", pool, "m³", "陆泉、G1热池及缓冲、G2三池")
record("水务", "日均进厂", influent / 365, "m³/d", "全年均摊")
record("水务", "换水日进厂", peak_day, "m³/d", "集中换水另限80")
record("水务", "膜列停一列", 2 * 900 * 10 * 24 / 1000, "m³/d", "10 L/(m²·h)净通量")
record("水务", "拒收槽截留", 80 * 24 * 365 / net, "h", "正常年均净产水")
record("水务", "干污泥", influent * .35 * .9 * .3 / 1000, "t/a", "COD 350 mg/L、90%去除、产率0.30")
record("水务", "实收磷对目标缺口情景", .90 - people * .22 / 1000, "t P/a", "论文[4]的人均净产量")
record("水务", "正常年处理能耗上界", influent * 1.8 / 1000, "MWh/a", "论文[2]高值加0.26 kWh/m³")
ww = 400 * 365 * 1.8 / 1e6
record("水务", "满载处理等效上限", ww * 1000, "MWh/a", "400 m³/d，计入压力测试")

# 各载体单独计算。负余额表示需限额，绝不能自动增加取热量。
balance = 5 - (home_e + med_e + pub + .025 + .00197)
electric = 5 + traffic
night = 2.20
shaft = 16.11 - 4.27 + .4 + .566 + 1320 / 3600 + .064 + ww + transport_work + .03 + home_cold / 4000 + .240
machine = shaft / .8 + night / .9
absorb = (pub_cold + med_cold + 30 + 60) / 1.2 / 1000 - .05
heat = 8.50 + 4.2 + .30 + .37 + 2212 / 3600 + .24 + 1 + .40 + absorb
for key, v, basis in [
    ("剩余电额", balance, "5减建筑及工业、农业仪控"),
    ("总电预算", electric, "5加交通及自动船"), ("白天用电", electric - night, "扣夜间2.20"),
    ("屋面满配交付", (30000 * 280 / 1e6 + .08) * .9, "含医院，配电90%"),
    ("无院坊屋面交付", (16000 * 280 / 1e6 + .08) * .9, "撤V3、T3r，含医院"),
    ("轴端压力", shaft, "能源册第二节逐项叠加"), ("含夜电的机端", machine, "轴传动80%，夜电轴发90%"),
    ("原井保20%时轴端待削", max(0, machine - 170 * .143 * .8) * .8, "保持原井热额194及夜电"),
    ("扩容后机端20%线余额", 200 * .143 * .8 - machine, "200 GWh动力热待井试"),
    ("常年MED热", fresh * 8.5 / 136000, "全年无雨"),
    ("吸收驱动增量", absorb, "冷量除1.2，扣已计日用50 MWh"),
    ("直接热压力", heat, "含MED满额，屋面热无抵扣"),
    ("旧游憩完全独立时热压力", heat + 4.35 / 1.2, "只作敏感性比较")]:
    record("能源", key, v, "GWh/a", basis)
for key, margin in [("旧井机端", 1 - machine / (170 * .143)), ("拟扩机端", 1 - machine / (200 * .143)),
                    ("独立供热", 1 - heat / (24 * .90))]:
    record("容量", key + "余量", margin * 100, "%", "以供给能力为分母")
with (here / "分项核算.csv").open("w", encoding="utf-8-sig", newline="") as out:
    writer = csv.writer(out)
    writer.writerow(["系统", "项目", "数值", "单位", "计算或来源"])
    writer.writerows(rows)
print(f"已复核工作簿和水量平衡，写入 {len(rows)} 个分项。")
