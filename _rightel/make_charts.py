#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""نمودارهای گزارش رایتل — تولید PNG با فونت Vazirmatn و چیدمان راست‌به‌چپ.

اجرا:  .venv/bin/python _rightel/make_charts.py
خروجی: _rightel/assets/*.png  (در build_report.py داخل DOCX جاسازی می‌شود)

قرارداد:
  * هر نمودار فقط دادهٔ تأییدشدهٔ پرونده را نشان می‌دهد و شناسهٔ منبع (Rxxx)
    در زیرنویس درج می‌شود.
  * اعداد با ارقام فارسی نمایش داده می‌شوند.
  * چیدمان روی بومِ ثابت است (بدون bbox_inches="tight") تا زیرنویس و
    راهنما هرگز روی محتوا نیفتند.
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.ticker import FuncFormatter
import arabic_reshaper
from bidi.algorithm import get_display

HERE = Path(__file__).resolve().parent
FONTS = HERE / "fonts"
ASSETS = HERE / "assets"
ASSETS.mkdir(parents=True, exist_ok=True)

NAVY = "#17365D"
TEAL = "#167D8D"
GOLD = "#C9A227"
INK = "#263746"
MUTED = "#5C6B78"

for ttf in ("Vazirmatn-Regular.ttf", "Vazirmatn-Bold.ttf", "Vazirmatn-Medium.ttf"):
    path = FONTS / ttf
    if path.is_file():
        fm.fontManager.addfont(str(path))

plt.rcParams["font.family"] = "Vazirmatn"
plt.rcParams["axes.unicode_minus"] = False

_FA_DIGITS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")


def fa(text):
    """بازچینش دوجهته برای متن فارسی."""
    return get_display(arabic_reshaper.reshape(text))


def num(value, decimals=0):
    if decimals:
        s = f"{value:,.{decimals}f}"
    else:
        s = f"{value:,.0f}"
    return s.translate(_FA_DIGITS)


def fa_num(value, decimals=0):
    return fa(num(value, decimals))


def style_axes(ax, xlabel=None):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#C9D3DB")
    ax.spines["bottom"].set_color("#C9D3DB")
    ax.tick_params(colors=MUTED, labelsize=9, length=0)
    ax.set_facecolor("white")
    if xlabel:
        ax.set_xlabel(fa(xlabel), color=MUTED, fontsize=9.2)


def new_figure(width=6.9, height=3.6, bottom=0.24, top=0.80, **kwargs):
    fig = plt.figure(figsize=(width, height), facecolor="white")
    fig.subplots_adjust(bottom=bottom, top=top, left=0.115, right=0.975, **kwargs)
    return fig


def titles(fig, title, subtitle, title_y=0.90, sub_y=0.035):
    fig.text(0.5, title_y, fa(title), ha="center", va="center", fontsize=12.2,
             color=NAVY, fontweight="bold")
    fig.text(0.5, sub_y, fa(subtitle), ha="center", va="bottom", fontsize=8.5,
             color=MUTED)


def save(fig, name):
    path = ASSETS / name
    fig.savefig(path, dpi=200, facecolor="white")
    plt.close(fig)
    print(f"  {name}  {path.stat().st_size:,} bytes")


# ---------------------------------------------------------------- chart 1 ----
def complaint_response():
    fig = new_figure(6.9, 3.6)
    ax = fig.add_subplot(111)
    labels = ["مخابرات ایران", "همراه اول", "رایتل", "ایرانسل"]
    vals = [8.10, 6.51, 6.33, 5.81]
    colors = [MUTED, NAVY, GOLD, TEAL]
    bars = ax.barh([fa(x) for x in labels], vals, color=colors, height=0.6)
    for bar, v in zip(bars, vals):
        ax.text(v + 0.14, bar.get_y() + bar.get_height() / 2, fa_num(v, 2),
                va="center", fontsize=10, color=INK, fontweight="bold")
    ax.set_xlim(0, 9.8)
    ax.invert_yaxis()
    style_axes(ax, "روز")
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v)))
    titles(fig, "میانگین زمان رسیدگی به شکایات موبایل — سال ۱۴۰۱",
           "رایتل دومین‌کندترین پاسخ‌دهنده بود؛ عدد ۶٫۳۳ شاخصِ حوزهٔ موبایل نیست. منبع: [R069]")
    save(fig, "chart_complaint_response.png")


# ---------------------------------------------------------------- chart 2 ----
def complaint_trend():
    fig = new_figure(6.9, 3.7)
    ax = fig.add_subplot(111)
    quarters = ["سه‌ماههٔ نخست ۱۴۰۰", "سه‌ماههٔ نخست ۱۴۰۱"]
    series = [("همراه اول", [6881, 7443], NAVY), ("ایرانسل", [4022, 2971], TEAL),
              ("رایتل", [687, 852], GOLD)]
    width = 0.26
    positions = [0, 1]
    for idx, (name, vals, color) in enumerate(series):
        xs = [p + (idx - 1) * width for p in positions]
        bars = ax.bar(xs, vals, width=width, label=fa(name), color=color)
        for bar, v in zip(bars, vals):
            ax.text(bar.get_x() + bar.get_width() / 2, v + 110, fa_num(v),
                    ha="center", fontsize=8.6, color=INK)
    ax.set_xticks(positions)
    ax.set_xticklabels([fa(q) for q in quarters], fontsize=9.6, color=INK)
    ax.set_ylim(0, 9200)
    ax.set_xlim(-0.6, 1.6)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v)))
    style_axes(ax, "تعداد شکایتِ تلفن همراه")
    leg = ax.legend(frameon=False, fontsize=9.2, ncol=3, loc="upper center",
                    bbox_to_anchor=(0.5, 1.14))
    for text in leg.get_texts():
        text.set_color(INK)
    titles(fig, "شکایات تلفن همراه: سه‌ماههٔ نخست ۱۴۰۰ در برابر ۱۴۰۱",
           "رشد سه‌ماهه: همراه اول +۸٪، ایرانسل −۲۶٪، رایتل +۲۴٪. منبع: [R080]",
           title_y=0.88)
    save(fig, "chart_complaint_trend.png")


# ---------------------------------------------------------------- chart 3 ----
def market_share():
    fig = plt.figure(figsize=(7.0, 3.7), facecolor="white")
    fig.subplots_adjust(bottom=0.22, top=0.78, left=0.03, right=0.97, wspace=0.42)
    ax1 = fig.add_subplot(121)
    ax2 = fig.add_subplot(122)
    names = ["همراه اول", "ایرانسل", "رایتل"]
    vals = [54, 42, 4]
    colors = [NAVY, TEAL, GOLD]
    wedges, _ = ax1.pie(vals, colors=colors, startangle=90,
                         wedgeprops={"width": 0.42, "edgecolor": "white"})
    ax1.text(0, 0.10, fa_num(4) + "٪", ha="center", va="center",
             fontsize=18, color=GOLD, fontweight="bold")
    ax1.text(0, -0.24, fa("سهم رایتل"), ha="center", va="center",
             fontsize=9.4, color=MUTED)
    ax1.set_title(fa("سهم بازار فعال موبایل — بهار ۱۴۰۵"), fontsize=10.2,
                  color=NAVY, fontweight="bold")
    leg = ax1.legend(wedges, [fa(n) for n in names], frameon=False, fontsize=9,
                     loc="lower center", bbox_to_anchor=(0.5, -0.18), ncol=3)
    for text in leg.get_texts():
        text.set_color(INK)

    ax2.barh([fa("پایان ۱۴۰۴"), fa("بهار ۱۴۰۵")], [3.51, 3.53],
             color=[MUTED, GOLD], height=0.45)
    for i, v in enumerate([3.51, 3.53]):
        ax2.text(v + 0.03, i, fa_num(v, 2) + "٪", va="center", fontsize=9.6,
                 color=INK, fontweight="bold")
    ax2.set_xlim(0, 4.6)
    ax2.invert_yaxis()
    ax2.xaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v, 1)))
    style_axes(ax2, "سهمِ فعال موبایل")
    ax2.set_title(fa("سهم رایتل: تغییر جزئی"), fontsize=10.2, color=NAVY,
                  fontweight="bold")
    titles(fig, "جایگاه بازار رایتل",
           "ارقام از فصلنامهٔ ۵۷ رگولاتوری؛ اصل فصلنامه هنوز دریافت نشده. منبع: [R002, R042, R043]",
           title_y=0.90, sub_y=0.025)
    save(fig, "chart_market_share.png")


# ---------------------------------------------------------------- chart 4 ----
def frequency_auction():
    fig = plt.figure(figsize=(7.0, 3.7), facecolor="white")
    fig.subplots_adjust(bottom=0.24, top=0.78, left=0.085, right=0.985, wspace=0.30)
    ax1 = fig.add_subplot(121)
    ax2 = fig.add_subplot(122)
    names = ["قیمت پایه", "ایرانسل", "همراه اول", "رایتل"]
    vals = [4900, 9000, 12000, 14000]
    colors = [MUTED, "#9FB3C2", NAVY, GOLD]
    bars = ax1.bar([fa(n) for n in names], vals, color=colors, width=0.6)
    for bar, v in zip(bars, vals):
        ax1.text(bar.get_x() + bar.get_width() / 2, v + 340, fa_num(v),
                 ha="center", fontsize=9, color=INK)
    ax1.set_ylim(0, 16800)
    ax1.yaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v)))
    style_axes(ax1, "میلیارد تومان")
    ax1.set_title(fa("بلوک A1 — ۳۶۰۰ تا ۳۷۰۰ مگاهرتز"), fontsize=10.2,
                  color=NAVY, fontweight="bold")

    ax2.axis("off")
    ax2.text(0.5, 0.94, fa("نسبت پیشنهاد به قیمت پایه"), ha="center",
             va="center", fontsize=10.2, color=NAVY, fontweight="bold")
    rows = [("بلوک A1 — رایتل", "۲٫۸۶ برابر", GOLD),
            ("بلوک A2 — همراه اول", "۱٫۷۲ برابر", NAVY),
            ("قیمت پایهٔ بلوک A2", "۴٬۶۵۸ میلیارد تومان", MUTED)]
    for i, (label, value, color) in enumerate(rows):
        y = 0.70 - i * 0.28
        ax2.text(0.98, y, fa(label), ha="right", va="center", fontsize=9.2, color=MUTED)
        ax2.text(0.02, y - 0.13, fa(value), ha="left", va="center", fontsize=12.5,
                 color=color, fontweight="bold")
    titles(fig, "اقتصاد مزایدهٔ فرکانس ۱۴۰۴",
           "قیمت پایه و پیشنهادها از گزارش مستقیم‌خواندهٔ پیوست؛ سند رسمی مزایده در دسترس نیست. منبع: [R012, R104]",
           title_y=0.90, sub_y=0.025)
    save(fig, "chart_frequency_auction.png")


# ---------------------------------------------------------------- chart 5 ----
def capex_ratio():
    fig = new_figure(6.9, 3.6)
    ax = fig.add_subplot(111)
    labels = ["پرداخت طیف\n۱۴٬۰۰۰", "بدهی ریالی\nپایان ۱۴۰۳",
              "سرمایه‌گذاری سایت‌سازی\n۴۱ سایت"]
    vals = [14000, 1130, 297]
    colors = [GOLD, NAVY, TEAL]
    bars = ax.bar([fa(x) for x in labels], vals, color=colors, width=0.52)
    for bar, v in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width() / 2, v + 360, fa_num(v),
                ha="center", fontsize=9.8, color=INK, fontweight="bold")
    ax.set_ylim(0, 16800)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v)))
    style_axes(ax, "میلیارد تومان")
    titles(fig, "جهت سرمایه: طیف در برابر سایت",
           "نسبت ۱۴ همت به ۲۹۷ میلیارد تومان حدود ۴۷ به ۱ است. منبع: [R073, R083]")
    save(fig, "chart_capex_ratio.png")


# ---------------------------------------------------------------- chart 6 ----
def register_structure():
    fig = new_figure(6.9, 3.3)
    ax = fig.add_subplot(111)
    names = ["ردیف دفتر منابع", "خوشهٔ استقلال", "مستقیم‌خوانده‌شده"]
    vals = [119, 84, 81]
    colors = [NAVY, TEAL, GOLD]
    bars = ax.barh([fa(n) for n in names], vals, color=colors, height=0.5)
    for bar, v in zip(bars, vals):
        ax.text(v + 1.8, bar.get_y() + bar.get_height() / 2, fa_num(v),
                va="center", fontsize=10.4, color=INK, fontweight="bold")
    ax.set_xlim(0, 145)
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, p: fa_num(v)))
    style_axes(ax, "تعداد")
    titles(fig, "ساختار دفتر منابع و خوشهٔ استقلال",
           "۱۱۹ ردیف، ۱۱۹ نشانی یکتا و ۸۴ خوشهٔ استقلال؛ ردیف‌ها معادل منابع مستقل نیستند.")
    save(fig, "chart_register_structure.png")


def main():
    print("building charts...")
    complaint_response()
    complaint_trend()
    market_share()
    frequency_auction()
    capex_ratio()
    register_structure()
    print("done.")


if __name__ == "__main__":
    main()
