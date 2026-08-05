# -*- coding: utf-8 -*-
"""
Экспорт диаграмм в PNG для отображения в README на GitHub.

Диаграммы дублируют те, что построены на листе pivots Excel-книги:
GitHub не рендерит содержимое .xlsx, поэтому результат нужно показать картинками.

Запуск: python src/export_charts.py
"""
import os
import sys
import collections
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ai_classification import TOPICS  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV = os.path.join(ROOT, 'output', 'clean_reviews.csv')
IMG = os.path.join(ROOT, 'docs', 'img')
os.makedirs(IMG, exist_ok=True)

plt.rcParams.update({
    'font.family': 'DejaVu Sans',
    'font.size': 11,
    'axes.titlesize': 13,
    'axes.titleweight': 'bold',
    'axes.edgecolor': '#BFBFBF',
    'axes.labelcolor': '#333333',
    'text.color': '#333333',
    'xtick.color': '#555555',
    'ytick.color': '#555555',
    'figure.facecolor': 'white',
})

C_POS, C_NEU, C_NEG = '#5B9BD5', '#FFC000', '#C55A5A'
SENT_RU = {'positive': 'Позитивные', 'neutral': 'Нейтральные', 'negative': 'Негативные'}

df = pd.read_csv(CSV)

# ── 1. Круговая: распределение по тональности ─────────────────────────────
counts = [int((df['sentiment'] == s).sum()) for s in ['positive', 'neutral', 'negative']]
fig, ax = plt.subplots(figsize=(7, 5.2))
wedges, _, autotexts = ax.pie(
    counts,
    colors=[C_POS, C_NEU, C_NEG],
    autopct=lambda p: f'{p:.1f}%',
    startangle=90,
    counterclock=False,
    wedgeprops={'edgecolor': 'white', 'linewidth': 2},
    pctdistance=0.72,
)
for t in autotexts:
    t.set_color('white')
    t.set_fontweight('bold')
ax.set_title(f'Распределение отзывов по тональности (n = {len(df)})', pad=16)
ax.legend(wedges,
          [f'{SENT_RU[s]} — {c} шт.' for s, c in zip(['positive', 'neutral', 'negative'], counts)],
          loc='center left', bbox_to_anchor=(1.0, 0.5), frameon=False)
fig.tight_layout()
fig.savefig(os.path.join(IMG, 'sentiment_pie.png'), dpi=150, bbox_inches='tight')
plt.close(fig)

# ── 2. Столбчатая: тональность по продуктам ───────────────────────────────
ct = pd.crosstab(df['product'], df['sentiment'])
ct = ct.reindex(columns=['positive', 'neutral', 'negative'], fill_value=0)
ct = ct.loc[ct['negative'].div(ct.sum(axis=1)).sort_values().index]

x = range(len(ct))
w = 0.26
fig, ax = plt.subplots(figsize=(9, 5))
for i, (s, color) in enumerate(zip(['positive', 'neutral', 'negative'], [C_POS, C_NEU, C_NEG])):
    vals = ct[s].values
    bars = ax.bar([p + (i - 1) * w for p in x], vals, width=w, label=SENT_RU[s], color=color)
    ax.bar_label(bars, fontsize=9, padding=2, color='#555555')
ax.set_xticks(list(x))
ax.set_xticklabels([p.replace('"', '«', 1).replace('"', '»') for p in ct.index])
ax.set_title('Тональность отзывов по продуктам')
ax.set_xlabel('Продукт', labelpad=10)
ax.set_ylabel('Количество отзывов, шт.')
ax.legend(frameon=False, ncol=3, loc='upper center', bbox_to_anchor=(0.5, -0.14))
ax.spines[['top', 'right']].set_visible(False)
ax.grid(axis='y', color='#EEEEEE')
ax.set_axisbelow(True)
fig.tight_layout()
fig.savefig(os.path.join(IMG, 'sentiment_by_product.png'), dpi=150, bbox_inches='tight')
plt.close(fig)

# ── 3. Линейчатая: темы в негативных отзывах ──────────────────────────────
neg = df[df['sentiment'] == 'negative']
cnt = collections.Counter()
for t in neg['topics']:
    for x_ in str(t).split(';'):
        x_ = x_.strip()
        if x_ in TOPICS:
            cnt[x_] += 1
items = sorted(cnt.items(), key=lambda kv: kv[1])

fig, ax = plt.subplots(figsize=(9, 6.5))
bars = ax.barh([k for k, _ in items], [v for _, v in items], color=C_NEG)
ax.bar_label(bars, fontsize=9, padding=3, color='#555555')
ax.set_title(f'Темы негативных отзывов (n = {len(neg)})')
ax.set_xlabel('Количество упоминаний, шт.')
ax.set_ylabel('Тема')
ax.spines[['top', 'right']].set_visible(False)
ax.grid(axis='x', color='#EEEEEE')
ax.set_axisbelow(True)
ax.set_xlim(0, max(cnt.values()) * 1.12)
from matplotlib.ticker import MaxNLocator
ax.xaxis.set_major_locator(MaxNLocator(integer=True))
fig.text(0.01, -0.01,
         'Один отзыв может относиться к нескольким темам, поэтому сумма больше числа отзывов.',
         fontsize=9, style='italic', color='#777777')
fig.tight_layout()
fig.savefig(os.path.join(IMG, 'negative_topics.png'), dpi=150, bbox_inches='tight')
plt.close(fig)

print('Сохранено в docs/img/: sentiment_pie.png, sentiment_by_product.png, negative_topics.png')
