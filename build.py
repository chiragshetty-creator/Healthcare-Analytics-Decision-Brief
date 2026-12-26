import pandas as pd
from docx import Document
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

v = pd.read_csv('data/saanjh_visits_clean.csv')
s = pd.read_csv('data/pharmacy_sales_monthly.csv')
sites = pd.read_csv('data/site_map.csv').set_index('clinic_id')

# latest HbA1c for each diabetes (E11) patient
d = v[(v.icd10_code == 'E11') & v.hba1c_pct.notna()].sort_values('visit_date').groupby('patient_key').tail(1)
t = d.assign(high=d.hba1c_pct >= 8).groupby('clinic_id').high.agg(['count', 'sum', 'mean'])
t['stockout'] = s[s.category == 'Antidiabetic'].groupby('branch_id').stockout_days.sum()
names = list(sites.area[t.index])
share = list((t['mean'] * 100).round(1))
stock = [int(x) for x in t.stockout]

# dashboard
def bars(title, values, unit):
    top = max(values)
    rows = ''.join(f'<p>{n}: <b>{x}{unit}</b><span style="display:block;height:14px;width:{x/top*100:.0f}%;background:{"#c2410c" if n=="Rajarampuri" else "#6d28d9"}"></span></p>' for n, x in zip(names, values))
    return f'<h2>{title}</h2>{rows}'
table = ''.join(f'<tr><td>{n}</td><td>{int(r["count"])}</td><td>{int(r["sum"])}</td><td>{int(r.stockout)}</td></tr>' for n, (_, r) in zip(names, t.iterrows()))
open('index.html', 'w').write('<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Diabetes programme dashboard</title><body style="font-family:Arial;background:#fff;color:#222;max-width:700px;margin:auto;padding:16px"><h1>Where should a diabetes programme start?</h1>'
    + bars('Tested diabetes patients with HbA1c of 8% or more', share, '%') + bars('Antidiabetic stockout days, Sep 2025 - Oct 2026', stock, '')
    + '<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>Area</th><th>Patients tested</th><th>HbA1c 8%+</th><th>Stockout days</th></tr>' + table + '</table><p>Fictional data. Differences between clinics are small-sample and do not show cause.</p>')

# brief
doc = Document('/tmp/tpl.docx')
def box(i, text): doc.tables[i].cell(0, 0).text = text
box(0, 'Where should Saanjh start one targeted diabetes-control programme? Recommendation: Rajarampuri, Kolhapur.')
box(1, 'Start 1 Feb 2027, review 31 Jul 2027. (1) Antidiabetic stockout days: from 16 in May-Oct 2026 to 4 or fewer over Feb-Jul 2027. (2) Share of tested diabetes patients with latest HbA1c of 8% or more: from 53.6% to 45% or less. (3) Diabetes patients with an HbA1c result: keep at 92% or more.')
rows = [('Rajarampuri has the most patients with HbA1c 8%+', '37 of 69 tested (53.6%)', 'Visits', 'Medium'),
        ('It has the most antidiabetic stockout days', '46 days; next is 39', 'Sales', 'High'),
        ('Kymzora is its largest stockout item', '24 of 46 days', 'Sales', 'High'),
        ('Nashik Road has a higher share (alternative)', '36 of 58 (62.1%); 26 days', 'Visits, sales', 'Low to medium'),
        ('Kolhapur reports for Kymzora and Dapralin need follow-up', '58 reports, 10 serious', 'Safety', 'Low')]
for row, vals in zip(doc.tables[2].rows[1:], rows):
    for c, x in zip(row.cells, vals): c.text = x
box(3, 'What: monthly stock check and reorder levels for antidiabetic medicines; follow-up and counselling for patients with HbA1c 8%+; record side effects at follow-up. Where: Rajarampuri clinic and pharmacy. Owners: clinic lead (patients) and pharmacy manager (stock). When: plan by 15 Jan 2027, start 1 Feb, review 31 Jul. Also monitor Nashik Road, where stockouts rose to 21 days in May-Oct 2026.')
box(4, 'Groups are small, and clinic differences in HbA1c share may be chance. Stockouts and high HbA1c in one place do not show cause, and we do not know where patients buy medicines. About 12% of diabetes visits have no HbA1c. Sales and visit periods differ. Safety reports are not incidence; district does not identify the clinic. Data is de-identified, not anonymous: only group totals are shown.')
for p in list(doc.paragraphs):
    if p.text.startswith(('One operational', 'How leadership', 'At least two', 'What to do', 'Small groups')) or (p.style.name.startswith('Normal') and p.text in ('The question', 'Success measures', 'Recommendation', 'Privacy, bias and quality limits')):
        p._element.getparent().remove(p._element)
doc.add_paragraph('AI use: this project was prepared with help from Claude AI.')
doc.save('decision_brief.docx')

# slides
prs = Presentation()
def slide(title, lines=None, values=None):
    sl = prs.slides.add_slide(prs.slide_layouts[1])
    sl.shapes.title.text = title
    body = sl.placeholders[1]
    if values:
        body._element.getparent().remove(body._element)
        data = CategoryChartData(); data.categories = names; data.add_series(title, values)
        ch = sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(.5), Inches(1.7), Inches(9), Inches(5.3), data).chart
        ch.has_legend = False; ch.font.size = Pt(18); ch.plots[0].has_data_labels = True
    else:
        body.text = '\n'.join(lines)
slide('Where should diabetes control start?', ['One budget line, one programme', 'Proposal: Rajarampuri, Kolhapur'])
slide('HbA1c 8% or more (% of tested)', values=share)
slide('Antidiabetic stockout days (14 months)', values=stock)
slide('The plan', ['Stock checks and patient follow-up', 'Owners: clinic lead and pharmacy manager', '1 Feb to 31 Jul 2027'])
slide('Success and limits', ['Stockout days: 16 to 4 or fewer', 'HbA1c 8%+: 53.6% to 45% or less', 'HbA1c testing: 92% or more', 'Small groups; no proof of cause'])
slide('Our ask', ['Approve the programme at Rajarampuri', 'AI use: prepared with help from Claude AI'])
prs.save('slides.pptx')
