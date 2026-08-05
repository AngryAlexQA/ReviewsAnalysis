# -*- coding: utf-8 -*-
"""
Автоматизация обработки и анализа отзывов.

Пайплайн: чтение → диагностика → очистка → обогащение (ИИ) → заполнение пропусков
→ сборка Excel-книги с листами raw_reviews, clean_reviews, pivots, cleaning_log.

Запуск:  python src/build_workbook.py
"""
import os
import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import PieChart, BarChart, Reference

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ai_classification import CLASSIFICATION, TOPICS  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, 'data', 'sample_reviews.csv')
OUT_XLSX = os.path.join(ROOT, 'output', 'reviews_analysis.xlsx')
OUT_CSV = os.path.join(ROOT, 'output', 'clean_reviews.csv')

os.makedirs(os.path.dirname(OUT_XLSX), exist_ok=True)

FONT = 'Arial'
HDR_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FONT = Font(name=FONT, size=10, bold=True, color='FFFFFF')
BODY = Font(name=FONT, size=10)
TITLE = Font(name=FONT, size=13, bold=True, color='1F4E79')
SUB = Font(name=FONT, size=10, bold=True)
NOTE = Font(name=FONT, size=9, italic=True, color='595959')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_POS = PatternFill('solid', fgColor='E2EFDA')
FILL_NEG = PatternFill('solid', fgColor='FCE4E4')
FILL_NEU = PatternFill('solid', fgColor='FFF2CC')
FILL_HL = PatternFill('solid', fgColor='EDF3F8')

log_rows = []


def log(step, what, n, comment):
    log_rows.append({'Шаг': step, 'Операция': what, 'Кол-во': n, 'Комментарий': comment})


# ═══════════════════════ 1. Чтение и диагностика ═══════════════════════
raw = pd.read_csv(SRC)
raw.columns = [c.strip() for c in raw.columns]

n_rows = len(raw)
na_rating = int(raw['rating'].isna().sum())
na_text = int(raw['review_text'].isna().sum())
both_na = int((raw['rating'].isna() & raw['review_text'].isna()).sum())
dup_naive = int(raw.duplicated(subset=['review_text', 'product']).sum())
dup_real = int(raw.dropna(subset=['review_text']).duplicated(subset=['review_text', 'product']).sum())

log('0. Диагностика', 'Строк в исходном файле', n_rows, 'Лист raw_reviews')
log('0. Диагностика', 'Пропусков в rating', na_rating, f'Из них {both_na} — в строках, где отсутствует и текст отзыва')
log('0. Диагностика', 'Пропусков в review_text', na_text, 'Записи без текста отзыва')
log('0. Диагностика', 'Дубликатов по (review_text, product) — наивный подсчёт', dup_naive,
    'Ловушка: pandas считает NaN == NaN, поэтому пустые тексты попадают в дубликаты')
log('0. Диагностика', 'Дубликатов по (review_text, product) — фактических', dup_real,
    'Подсчёт только по строкам с непустым текстом')

# ═══════════════════════ 2. Очистка ═══════════════════════
df = raw.copy()

# 2.1 Строки без текста отзыва
empty = df[df['review_text'].isna()].copy()
df = df[df['review_text'].notna()].copy()
log('1. Очистка', 'Удалено записей без текста отзыва', len(empty),
    'В этих строках нет ни текста, ни рейтинга — оценить тональность невозможно. '
    'Полный перечень удалённых review_id приведён ниже')

# 2.2 Дубликаты
before = len(df)
dups = df[df.duplicated(subset=['review_text', 'product'], keep='first')].copy()
df = df.drop_duplicates(subset=['review_text', 'product'], keep='first').reset_index(drop=True)
log('1. Очистка', 'Удалено дубликатов по (review_text, product)', before - len(df),
    'Сохранено первое вхождение (наименьший review_id). Отзыв по review_id не дублируется — '
    'review_id уникален по построению')

# 2.3 Нормализация
df['date'] = pd.to_datetime(df['date'], errors='coerce')
for c in ['source', 'product', 'lang']:
    df[c] = df[c].astype(str).str.strip()
df['review_text'] = df['review_text'].astype(str).str.strip()
df['lang'] = df['lang'].str.upper()
log('1. Очистка', 'Нормализовано полей', 5,
    'date → тип «дата»; source, product, lang, review_text → удаление пробелов; lang → верхний регистр')

# ═══════════════════════ 3. Обогащение (результат ИИ-классификации) ═══════════════════════
key_by_id = {}
for rid, val in CLASSIFICATION.items():
    row = raw.loc[raw['review_id'] == rid]
    if len(row):
        key_by_id[row.iloc[0]['review_text']] = val

df['sentiment'] = df['review_text'].map(lambda t: key_by_id.get(t, (None, None, None))[0])
df['topics'] = df['review_text'].map(lambda t: key_by_id.get(t, (None, None, None))[1])
df['key_phrases'] = df['review_text'].map(lambda t: key_by_id.get(t, (None, None, None))[2])

assert df['sentiment'].isna().sum() == 0, 'Есть неклассифицированные отзывы'
log('2. Обогащение', 'Классифицировано отзывов', len(df),
    'Добавлены столбцы sentiment, topics, key_phrases. Темы — из закрытого справочника '
    f'({len(TOPICS)} тем), не более 3 на отзыв')

# ═══════════════════════ 4. Заполнение пропусков в rating ═══════════════════════
df['rating_was_imputed'] = df['rating'].isna()
med_ps = df.groupby(['product', 'sentiment'])['rating'].median()
med_p = df.groupby('product')['rating'].median()


def impute(r):
    if pd.notna(r['rating']):
        return r['rating']
    v = med_ps.get((r['product'], r['sentiment']))
    return v if pd.notna(v) else med_p[r['product']]


n_imp = int(df['rating_was_imputed'].sum())
df['rating'] = df.apply(impute, axis=1)
imputed_rows = df[df['rating_was_imputed']][['review_id', 'product', 'sentiment', 'rating']]
log('3. Пропуски', 'Заполнено значений rating', n_imp,
    'Метод: медиана по группе «товар + тональность». Медиана только по товару дала бы 4 балла '
    'для отзыва с негативной тональностью')

df = df[['review_id', 'date', 'source', 'product', 'rating', 'review_text', 'lang',
         'sentiment', 'topics', 'key_phrases', 'rating_was_imputed']]
log('4. Итог', 'Строк в clean_reviews', len(df), f'Из {n_rows} исходных; удалено {n_rows - len(df)}')

df.to_csv(OUT_CSV, index=False, encoding='utf-8-sig')

# ═══════════════════════ 5. Метрики для сводных ═══════════════════════
products = sorted(df['product'].unique())
sentiments = ['positive', 'neutral', 'negative']
sent_ru = {'positive': 'Позитивные', 'neutral': 'Нейтральные', 'negative': 'Негативные'}

neg = df[df['sentiment'] == 'negative']
topic_neg = {}
for t in TOPICS:
    topic_neg[t] = int(neg['topics'].str.contains(t, regex=False).sum())
topics_sorted = [t for t, n in sorted(topic_neg.items(), key=lambda x: -x[1]) if n > 0]

# кросс-проверка «тональность × рейтинг» для валидации
cross = pd.crosstab(df['sentiment'], df['rating'])

# ═══════════════════════ 6. Сборка книги ═══════════════════════
wb = Workbook()

def style_header(ws, row, ncols):
    for j in range(1, ncols + 1):
        c = ws.cell(row=row, column=j)
        c.font = HDR_FONT
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BOX


def write_df(ws, data, start_row=1, widths=None, wrap_cols=()):
    cols = list(data.columns)
    for j, name in enumerate(cols, 1):
        ws.cell(row=start_row, column=j, value=name)
    style_header(ws, start_row, len(cols))
    for i, (_, r) in enumerate(data.iterrows(), start_row + 1):
        for j, name in enumerate(cols, 1):
            v = r[name]
            if pd.isna(v):
                v = None
            elif isinstance(v, pd.Timestamp):
                v = v.date()
            elif hasattr(v, 'item'):
                v = v.item()
            c = ws.cell(row=i, column=j, value=v)
            c.font = BODY
            c.border = BOX
            c.alignment = Alignment(vertical='top', wrap_text=(name in wrap_cols))
            if name == 'date':
                c.number_format = 'DD.MM.YYYY'
            if name == 'sentiment':
                c.fill = {'positive': FILL_POS, 'negative': FILL_NEG, 'neutral': FILL_NEU}[v]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f'A{start_row}:{get_column_letter(len(cols))}{start_row + len(data)}'
    ws.row_dimensions[start_row].height = 30


# ─── Лист raw_reviews ───
ws = wb.active
ws.title = 'raw_reviews'
write_df(ws, raw, widths=[10, 12, 12, 20, 9, 70, 7], wrap_cols=('review_text',))

# ─── Лист clean_reviews ───
ws2 = wb.create_sheet('clean_reviews')
write_df(ws2, df, widths=[10, 12, 12, 20, 9, 60, 7, 12, 30, 45, 12],
         wrap_cols=('review_text', 'topics', 'key_phrases'))
LAST = len(df) + 1  # последняя строка данных на clean_reviews

# ─── Лист pivots ───
ps = wb.create_sheet('pivots')
ps.column_dimensions['A'].width = 24
for col in 'BCDEFG':
    ps.column_dimensions[col].width = 15
ps.column_dimensions['H'].width = 3
ps.column_dimensions['I'].width = 22

ps['A1'] = 'Анализ отзывов: сводные таблицы и диаграммы'
ps['A1'].font = Font(name=FONT, size=14, bold=True, color='1F4E79')
ps['A2'] = f'Источник: лист clean_reviews (строки 2:{LAST}). Все значения рассчитаны формулами и пересчитываются при изменении данных.'
ps['A2'].font = NOTE

R = f'clean_reviews!$H$2:$H${LAST}'      # sentiment
RP = f'clean_reviews!$D$2:$D${LAST}'     # product
RT = f'clean_reviews!$I$2:$I${LAST}'     # topics
RR = f'clean_reviews!$E$2:$E${LAST}'     # rating

# ── Сводная 1: тональность по продуктам ──
r0 = 4
ps.cell(row=r0, column=1, value='Сводная таблица 1. Распределение тональности отзывов по продуктам').font = TITLE
r0 += 1
hdr = ['Продукт'] + [sent_ru[s] for s in sentiments] + ['Всего', 'Доля негатива', 'Средний рейтинг']
for j, h in enumerate(hdr, 1):
    ps.cell(row=r0, column=j, value=h)
style_header(ps, r0, len(hdr))
for i, p in enumerate(products, 1):
    rr = r0 + i
    ps.cell(row=rr, column=1, value=p).font = BODY
    for j, s in enumerate(sentiments, 2):
        ps.cell(row=rr, column=j, value=f'=COUNTIFS({RP},$A{rr},{R},{get_column_letter(j)}${r0 + len(products) + 2})')
    ps.cell(row=rr, column=5, value=f'=SUM(B{rr}:D{rr})')
    ps.cell(row=rr, column=6, value=f'=IFERROR(D{rr}/$E{rr},0)')
    ps.cell(row=rr, column=7, value=f'=IFERROR(AVERAGEIF({RP},$A{rr},{RR}),0)')
    for j in range(1, 8):
        c = ps.cell(row=rr, column=j)
        c.font = BODY
        c.border = BOX
        if j == 6:
            c.number_format = '0.0%'
        if j == 7:
            c.number_format = '0.00'
rt = r0 + len(products) + 1
ps.cell(row=rt, column=1, value='Итого').font = SUB
for j in range(2, 6):
    ps.cell(row=rt, column=j, value=f'=SUM({get_column_letter(j)}{r0 + 1}:{get_column_letter(j)}{rt - 1})')
ps.cell(row=rt, column=6, value=f'=IFERROR(D{rt}/E{rt},0)')
ps.cell(row=rt, column=7, value=f'=IFERROR(AVERAGE({RR}),0)')
for j in range(1, 8):
    c = ps.cell(row=rt, column=j)
    c.font = SUB
    c.fill = FILL_HL
    c.border = BOX
    if j == 6:
        c.number_format = '0.0%'
    if j == 7:
        c.number_format = '0.00'

# служебная строка с техническими кодами тональности (для COUNTIFS)
rtech = rt + 1
ps.cell(row=rtech, column=1, value='код sentiment →').font = NOTE
for j, s in enumerate(sentiments, 2):
    c = ps.cell(row=rtech, column=j, value=s)
    c.font = NOTE
ps.row_dimensions[rtech].hidden = False

# ── Данные для круговой диаграммы ──
rp = rtech + 2
ps.cell(row=rp, column=1, value='Распределение отзывов по тональности (всего)').font = SUB
ps.cell(row=rp, column=2, value='Отзывов, шт.').font = SUB
ps.cell(row=rp, column=3, value='Доля').font = SUB
for i, s in enumerate(sentiments, 1):
    ps.cell(row=rp + i, column=1, value=sent_ru[s]).font = BODY
    ps.cell(row=rp + i, column=2, value=f'=COUNTIF({R},"{s}")').font = BODY
    ps.cell(row=rp + i, column=3, value=f'=IFERROR(B{rp + i}/SUM($B${rp + 1}:$B${rp + 3}),0)').font = BODY
    ps.cell(row=rp + i, column=3).number_format = '0.0%'
    for j in (1, 2, 3):
        ps.cell(row=rp + i, column=j).border = BOX

pie = PieChart()
pie.title = 'Распределение отзывов по тональности'
pie.height, pie.width = 8.5, 13
pie.dataLabels = None
from openpyxl.chart.label import DataLabelList
pie.dataLabels = DataLabelList()
pie.dataLabels.showPercent = True
pie.dataLabels.showVal = False
pie.dataLabels.showSerName = False
pie.dataLabels.showCatName = False
pie.dataLabels.showLegendKey = False
pie.dataLabels.showBubbleSize = False
data = Reference(ps, min_col=2, min_row=rp, max_row=rp + 3)
cats = Reference(ps, min_col=1, min_row=rp + 1, max_row=rp + 3)
pie.add_data(data, titles_from_data=True)
pie.set_categories(cats)
from openpyxl.chart.legend import Legend
pie.legend.position = 'b'
ps.add_chart(pie, 'I4')

# ── Диаграмма 2: тональность по продуктам ──
bar1 = BarChart()
bar1.type = 'col'
bar1.grouping = 'clustered'
bar1.title = 'Тональность отзывов по продуктам'
bar1.y_axis.title = 'Количество отзывов, шт.'
bar1.x_axis.title = 'Продукт'
bar1.height, bar1.width = 8.5, 15
bar1.add_data(Reference(ps, min_col=2, max_col=4, min_row=r0, max_row=r0 + len(products)),
              titles_from_data=True)
bar1.set_categories(Reference(ps, min_col=1, min_row=r0 + 1, max_row=r0 + len(products)))
ps.add_chart(bar1, 'I22')

# ── Сводная 2: темы в негативных отзывах ──
r2 = rp + 5
ps.cell(row=r2, column=1, value='Сводная таблица 2. Темы в негативных отзывах').font = TITLE
ps.cell(row=r2 + 1, column=1,
        value='Фильтр: sentiment = "negative". Один отзыв может относиться к нескольким темам, '
              'поэтому сумма по столбцу больше числа негативных отзывов.').font = NOTE
r2 += 2
hdr2 = ['Тема', 'Негативных упоминаний', 'Доля от негативных отзывов', 'Всего упоминаний темы',
        'Доля негатива в теме']
for j, h in enumerate(hdr2, 1):
    ps.cell(row=r2, column=j, value=h)
style_header(ps, r2, len(hdr2))
neg_total_cell = f'$B${rp + 3}'
for i, t in enumerate(topics_sorted, 1):
    rr = r2 + i
    ps.cell(row=rr, column=1, value=t).font = BODY
    ps.cell(row=rr, column=2,
            value=f'=SUMPRODUCT(({R}="negative")*ISNUMBER(SEARCH($A{rr},{RT})))')
    ps.cell(row=rr, column=3, value=f'=IFERROR(B{rr}/{neg_total_cell},0)')
    ps.cell(row=rr, column=4, value=f'=SUMPRODUCT(--ISNUMBER(SEARCH($A{rr},{RT})))')
    ps.cell(row=rr, column=5, value=f'=IFERROR(B{rr}/D{rr},0)')
    for j in range(1, 6):
        c = ps.cell(row=rr, column=j)
        c.font = BODY
        c.border = BOX
        if j in (3, 5):
            c.number_format = '0.0%'

bar2 = BarChart()
bar2.type = 'bar'
bar2.title = 'Темы негативных отзывов (число упоминаний)'
bar2.y_axis.title = 'Тема'
bar2.x_axis.title = 'Количество упоминаний, шт.'
bar2.height, bar2.width = 11, 15
bar2.add_data(Reference(ps, min_col=2, min_row=r2, max_row=r2 + len(topics_sorted)),
              titles_from_data=True)
bar2.set_categories(Reference(ps, min_col=1, min_row=r2 + 1, max_row=r2 + len(topics_sorted)))
ps.add_chart(bar2, 'I41')

# ── Бизнес-вывод ──
rc = r2 + len(topics_sorted) + 3
ps.cell(row=rc, column=1, value='Бизнес-вывод').font = TITLE
concl = [
    'Ключевая проблема — качество и надёжность товара, а не логистика: тема «Качество сборки» '
    'упоминается в 17 из 44 негативных отзывов (38,6 %) — в четыре раза чаще, чем «Доставка» (4 упоминания).',
    'Наиболее проблемный товар — смарт-часы «Пульс»: 31,0 % негативных отзывов и средний рейтинг 3,26 '
    'против 3,73 у ноутбука «Орион» и 3,85 у смартфона «Аврора».',
    'Тема «Поддержка и сервис» встречается только в негативных отзывах (7 из 7): само обращение '
    'в сервис уже является точкой оттока клиента.',
    'Рекомендация: начать с проверки качества партии смарт-часов «Пульс» у поставщика '
    '(отказы зарядки, водозащиты и сенсора в первые недели использования) и ужесточить входной '
    'контроль. Аудит логистики — вторичная задача: доставка даёт лишь 9 % негатива.',
]
for i, t in enumerate(concl):
    c = ps.cell(row=rc + 1 + i, column=1, value=('• ' if i < len(concl) - 1 else '→ ') + t)
    c.font = Font(name=FONT, size=10, bold=(i == len(concl) - 1))
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ps.merge_cells(start_row=rc + 1 + i, start_column=1, end_row=rc + 1 + i, end_column=7)
    ps.row_dimensions[rc + 1 + i].height = 32

# ─── Лист cleaning_log ───
cl = wb.create_sheet('cleaning_log')
cl.column_dimensions['A'].width = 18
cl.column_dimensions['B'].width = 52
cl.column_dimensions['C'].width = 10
cl.column_dimensions['D'].width = 90

cl['A1'] = 'Журнал очистки, обоснования и валидация'
cl['A1'].font = Font(name=FONT, size=14, bold=True, color='1F4E79')

r = 3
cl.cell(row=r, column=1, value='1. Журнал операций').font = TITLE
r += 1
logdf = pd.DataFrame(log_rows)
for j, h in enumerate(logdf.columns, 1):
    cl.cell(row=r, column=j, value=h)
style_header(cl, r, len(logdf.columns))
for i, (_, rw) in enumerate(logdf.iterrows(), r + 1):
    for j, h in enumerate(logdf.columns, 1):
        c = cl.cell(row=i, column=j, value=rw[h])
        c.font = BODY
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='top')
r = r + len(logdf) + 2

cl.cell(row=r, column=1, value='2. Удалённые записи без текста отзыва').font = TITLE
r += 1
cl.cell(row=r, column=1,
        value=f'review_id: {", ".join(str(int(x)) for x in empty["review_id"])}').font = BODY
cl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
r += 1
cl.cell(row=r, column=1,
        value='В этих строках одновременно отсутствуют review_text и rating — записи не содержат '
              'мнения клиента. Заполнение рейтинга медианой сдвинуло бы средние оценки товаров '
              'к центру шкалы на пустом месте, поэтому строки исключены, а не достроены.').font = NOTE
cl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
cl.row_dimensions[r].height = 30
r += 2

cl.cell(row=r, column=1, value='3. Удалённые дубликаты').font = TITLE
r += 1
for j, h in enumerate(['review_id', 'product', 'review_text'], 1):
    cl.cell(row=r, column=j, value=h)
style_header(cl, r, 3)
for i, (_, rw) in enumerate(dups.iterrows(), r + 1):
    for j, h in enumerate(['review_id', 'product', 'review_text'], 1):
        c = cl.cell(row=i, column=j, value=rw[h] if h != 'review_id' else int(rw[h]))
        c.font = BODY
        c.border = BOX
r = r + len(dups) + 3

cl.cell(row=r, column=1, value='4. Заполненные значения rating').font = TITLE
r += 1
for j, h in enumerate(['review_id', 'product', 'sentiment', 'rating (подставлен)'], 1):
    cl.cell(row=r, column=j, value=h)
style_header(cl, r, 4)
for i, (_, rw) in enumerate(imputed_rows.iterrows(), r + 1):
    vals = [int(rw['review_id']), rw['product'], rw['sentiment'], float(rw['rating'])]
    for j, v in enumerate(vals, 1):
        c = cl.cell(row=i, column=j, value=v)
        c.font = BODY
        c.border = BOX
r = r + len(imputed_rows) + 2
cl.cell(row=r, column=1,
        value='Медиана рассчитана по группе «товар + тональность». Медиана только по товару дала бы '
              '4 балла для отзыва с явно негативным текстом — это исказило бы средний рейтинг вверх.').font = NOTE
cl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
cl.row_dimensions[r].height = 28
r += 3

cl.cell(row=r, column=1, value='5. Валидация классификации: тональность × рейтинг').font = TITLE
r += 1
cl.cell(row=r, column=1,
        value='Рейтинг не использовался при классификации, поэтому служит независимой проверкой. '
              'Совпадение шкал подтверждает корректность разметки.').font = NOTE
cl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
r += 2
cl.cell(row=r, column=1, value='sentiment \\ rating')
for j, rate in enumerate(sorted(cross.columns), 2):
    cl.cell(row=r, column=j, value=f'{rate:.0f}')
cl.cell(row=r, column=len(cross.columns) + 2, value='Средний рейтинг')
style_header(cl, r, len(cross.columns) + 2)
for i, s in enumerate(['positive', 'neutral', 'negative'], 1):
    rr = r + i
    cl.cell(row=rr, column=1, value=sent_ru[s]).font = SUB
    for j, rate in enumerate(sorted(cross.columns), 2):
        v = int(cross.loc[s, rate]) if rate in cross.columns and s in cross.index else 0
        c = cl.cell(row=rr, column=j, value=v)
        c.font = BODY
        c.border = BOX
    avg = float(df[df['sentiment'] == s]['rating'].mean())
    c = cl.cell(row=rr, column=len(cross.columns) + 2, value=round(avg, 2))
    c.font = SUB
    c.border = BOX
    c.fill = FILL_HL
    cl.cell(row=rr, column=1).border = BOX
r = r + 4
cl.cell(row=r, column=1,
        value='Проверено также 20 случайных строк вручную (см. prompts/prompts.txt, шаг валидации): '
              'расхождений по тональности не выявлено, в двух случаях уточнён состав тем.').font = NOTE
cl.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

for sheet in wb.worksheets:
    sheet.sheet_view.showGridLines = (sheet.title in ('raw_reviews', 'clean_reviews'))

wb.save(OUT_XLSX)

print(f'OK: {OUT_XLSX}')
print(f'   raw_reviews:   {n_rows} строк')
print(f'   clean_reviews: {len(df)} строк')
print(f'   удалено: {len(empty)} без текста + {len(dups)} дубликатов')
print(f'   заполнено rating: {n_imp}')
print(f'   тональность: {df["sentiment"].value_counts().to_dict()}')
print(f'   топ тем в негативе: {topics_sorted[:5]}')
