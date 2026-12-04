import re
from pathlib import Path
import json, math
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
P=Path('.');O=P/'outputs'
def read(n):return pd.read_csv(O/(n+'.csv'))
k=json.loads((O/'key_results.json').read_text());th=json.loads((O/'thresholds.json').read_text());dg=json.loads((O/'diagnostics.json').read_text())
co=read('regression_all');rob=read('robustness_all');de=read('group_descriptives');bt=read('bootstrap')
def cf(model,g,table=co):return table[(table.model==model)&table.term.str.endswith('[T.'+g+']')].iloc[0]
def effect(r):return f"{r.pct:.2f}% [{r.pct_low:.2f}, {r.pct_high:.2f}]"
def pval(v):return '<0.001' if v<.001 else f'{v:.3f}'
doc=Document();sec=doc.sections[0];sec.page_width=Inches(8.5);sec.page_height=Inches(11)
sec.top_margin=Inches(.72);sec.bottom_margin=Inches(.7);sec.left_margin=Inches(.82);sec.right_margin=Inches(.82)
for name in ['Normal','Body Text']:
 st=doc.styles[name];st.font.name='Times New Roman';st.font.size=Pt(11);st.paragraph_format.space_after=Pt(7);st.paragraph_format.line_spacing=1.10
for name,size in [('Title',21),('Heading 1',15),('Heading 2',12),('Heading 3',11)]:
 st=doc.styles[name];st.font.name='Times New Roman';st.font.size=Pt(size);st.font.color.rgb=RGBColor(0,0,0);st.paragraph_format.space_before=Pt(10);st.paragraph_format.space_after=Pt(7)
header=sec.header.paragraphs[0];header.text='IST4510  |  TEAM ANALYSIS 3  |  AIRBNB BANGKOK';header.style='Caption';header.runs[0].font.size=Pt(8);header.runs[0].font.color.rgb=RGBColor(0,0,0)
f=sec.footer.paragraphs[0];f.alignment=WD_ALIGN_PARAGRAPH.RIGHT
f.add_run('Ninh Ngọc Anh and Nguyễn Thị Thu Phương  |  ')
fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');f._p.append(fld)
for r in f.runs:r.font.size=Pt(8)
def para(t,bold=False):
 p=doc.add_paragraph(t)
 if bold:
  for r in p.runs:r.bold=True
 return p
def h(t,level=1):doc.add_heading(t,level)
def page(t):
 if t.startswith(('1 Business','References','Appendix')):doc.add_page_break()
 m=re.match(r'^(\d+(?:\.\d+)*) ',t)
 h(t,min(3,m[1].count('.')+1) if m else 1)
def caption(t):
 p=doc.add_paragraph(t);p.paragraph_format.space_after=Pt(5);p.paragraph_format.keep_with_next=True
 for r in p.runs:r.font.size=Pt(9);r.italic=True
 return p
def note(t):
 p=doc.add_paragraph(t);p.paragraph_format.space_after=Pt(7)
 for r in p.runs:r.font.size=Pt(9)
def table(headers,rows,widths=None):
 t=doc.add_table(rows=1,cols=len(headers));t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
 if widths is None:widths=[6.86/len(headers)]*len(headers)
 for col,w in zip(t.columns,widths):col.width=Inches(w)
 for c,w in zip(t.rows[0].cells,widths):c.width=Inches(w)
 for i,x in enumerate(headers):t.rows[0].cells[i].text=str(x)
 for row in rows:
  cells=t.add_row().cells
  for i,x in enumerate(row):cells[i].text=str(x);cells[i].width=Inches(widths[i])
 for j,row in enumerate(t.rows):
  trPr=row._tr.get_or_add_trPr();cant=OxmlElement('w:cantSplit');trPr.append(cant)
  if j==0:rep=OxmlElement('w:tblHeader');trPr.append(rep)
  for c in row.cells:
   c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
   pr=c._tc.get_or_add_tcPr();sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'DCE6EE' if j==0 else ('F5F7F8' if j%2==0 else 'FFFFFF'));pr.append(sh)
   mar=OxmlElement('w:tcMar')
   for side in ['top','bottom','left','right']:
    z=OxmlElement('w:'+side);z.set(qn('w:w'),'80');z.set(qn('w:type'),'dxa');mar.append(z)
   pr.append(mar)
   borders=OxmlElement('w:tcBorders')
   for side in ['top','left','bottom','right']:
    z=OxmlElement('w:'+side);z.set(qn('w:val'),'single');z.set(qn('w:sz'),'4');z.set(qn('w:color'),'D9D9D9');borders.append(z)
   pr.append(borders)
   for p in c.paragraphs:
    p.paragraph_format.space_after=Pt(0);p.paragraph_format.line_spacing=1.02;p.paragraph_format.keep_with_next=j<len(t.rows)-1
    for r in p.runs:r.font.name='Times New Roman';r.font.size=Pt(9.5);r.bold=j==0
 doc.add_paragraph().paragraph_format.space_after=Pt(0)
 return t
def fig(filename,cap,width=6.6):
 doc.add_picture(str(O/filename),width=Inches(width));p=doc.paragraphs[-1];p.alignment=WD_ALIGN_PARAGRAPH.CENTER;p.paragraph_format.keep_with_next=True
 caption(cap).paragraph_format.keep_with_next=False

# 1
p=doc.add_paragraph('Airbnb market concentration and small host strategy in Bangkok',style='Title')
para('TO: Professor Mitch Cochran — Advanced Data Analytics (IST4510)')
para('FROM: Ninh Ngọc Anh (11230734) and Nguyễn Thị Thu Phương (11230770)')
para('DATE: 7 November 2026')
para('SUBJECT: Sharing Economy or Rental Empire? Airbnb Market Concentration and Strategies for Small Hosts in Bangkok')
h('Executive Summary')
para(f'This memo examines whether a small Airbnb host in Bangkok faces a market dominated by larger operators and how that host should respond. The analysis uses {k["N"]:,} observed listings managed by {k["hosts"]:,} hosts in the Inside Airbnb collection initiated on 22 September 2026. It combines supply concentration, price and rating comparisons, host-cluster bootstrap intervals, and regressions of advertised nightly prices.')
para(f'Supply is uneven: the top 1% of hosts manage {k["top1_pct"]:.2f}% of listings and the top 10% manage {k["top10_pct"]:.2f}%; the Gini coefficient is {k["gini"]:.3f}. Hosts with six or more listings manage {k["large_share_pct"]:.2f}% of observed supply. This identifies concentration of listing management, not ownership or monopoly power.')
price_ci=bt[(bt.outcome=='price_clean') & (bt.comparison=='6+ minus 1')].iloc[0]
para(f'Unadjusted median prices are almost equal for single-listing and large hosts: THB 1,609.35 and THB 1,613.50. Their median difference has a host-bootstrap 95% interval of {price_ci.ci_low:.2f} to {price_ci.ci_high:.2f} THB. The large-host median rating is 4.83 versus 4.90 for single-listing hosts; the rating difference is small on the five-point scale.')
para(f'After adjusting for district, room type and listing characteristics, the large-host price association is {effect(cf("M3","6+"))}. This contrast with single-listing hosts survives several checks; the direct 6+ versus 2–5 contrast is not statistically distinguishable from zero (p = 0.348). A continuous log-host-size specification is not statistically distinguishable from zero. The findings do not support a universal rule that each increase in host size lowers price.')
para('For a host with a documented, affordable-to-fix service problem, we recommend a bounded experience-improvement pilot. If the evidence instead points to price resistance, a controlled price test may be preferable. Neither option has an established return in this snapshot. The six-month experience pilot requires booking and cost records, a THB 12,000 spending cap and a break-even rule; this is a conditional managerial recommendation, not a causal finding.')
para('Vadhana, Huai Khwang and Khlong Toei contain 40.47% of observed listings. Large hosts manage 80.8% of Huai Khwang listings. District supply and entire-home price differences support local competitor matching and further research under Option C, but do not establish demand, occupancy or profitability.')
note('Deliverables: executed analysis notebook, CSV tables, eight figures, model summaries, reproducibility notes and this business memo. All monetary figures are Thai baht unless stated otherwise.')
#2
page('1 Business problem and research objectives')
para('A host with one listing cannot assume that a strategy used by a multi-listing operator will be profitable at a smaller scale. Larger operators may spread administrative costs, vary prices across properties or serve different guest segments. A small host must decide which competitors are relevant and whether changing price, experience or market segment is a sensible use of limited resources. The current dataset measures observable offers; it does not reveal those operators’ cost structures.')
para('The decision client is a hypothetical existing small host in Bangkok, rather than an investor choosing a new property. This matters because service changes and limited pricing trials are relatively reversible, while relocation or a new lease creates larger commitments. The analysis therefore starts with what the current market data can establish and makes further evidence requirements explicit.')
h('Research questions',2)
para('RQ1 asks what share of observed supply is managed by the top 1% and 10% of hosts and how unequally listings are distributed. RQ2 asks whether advertised prices and guest ratings differ across hosts with 1, 2–5 and 6+ listings. RQ3 asks whether price differences remain after accounting for district, room type and other observed characteristics, and what these results imply for a small host’s choices.')
para('The descriptive KPIs are top-host supply shares, the host-level Gini coefficient, group median price and rating differences, and adjusted percentage price contrasts. Pilot KPIs are separate: realized contribution per available night, booked nights, realized daily rate and service complaints. The latter are not available in this snapshot and must be collected by the host.')
h('2 Background and related literature')
para('Gyódi (2019) studies Airbnb offers in Paris, Barcelona, Berlin and Warsaw and reports a substantial commercial component rather than a platform composed solely of occasional home sharing. That finding motivates a test in Bangkok, but it cannot establish the Bangkok result. Our operational measure is narrower: the number of listings managed by each observed host ID. A host with many listings may manage properties for others; a single-listing host is not necessarily an occasional home sharer.')
para('Host-level dependence is a methodological concern. Cameron and Miller (2015) explain why treating correlated observations as independent can overstate precision. This motivates host-clustered regression standard errors and host-level resampling here. It does not solve selection bias, omitted variables or dependence across hosts operating in the same local market.')
para('The proposal anticipated uneven supply and expected some raw price gaps to shrink after controls. These are testable expectations, not assumptions built into the conclusions. A competing outcome is that location and property mix conceal a group difference, in which case adjustment can make the contrast larger.')
#3
page('3 Data')
h('3.1 Source and sample construction',2)
para('The supplied detailed listings file is the authoritative analytical input. It has one row per listing and contains the collection ID 20260922161718. Individual records were scraped from 23 to 26 September 2026. The neighbourhood CSV and GeoJSON each contain 50 areas; their names match all observed neighbourhood_cleansed values. The boundary file matches all 50 district names and supports the district maps in Figure 2. This name consistency does not establish complete market coverage.')
caption('Table 1. Audit against the proposal. Source: supplied Inside Airbnb files; notebook Data audit.')
table(['Measure','Observed','Proposal'],[[r.metric,f'{int(r.observed):,}',f'{int(r.proposal):,}'] for r in read('audit').itertuples()],[3.3,1.7,1.86])
para('All listing IDs are unique and neither listing ID nor host ID is missing. Recounting listings by host reproduces calculated_host_listings_count for every record. The host groups are therefore constructed once from the complete snapshot, before outcome exclusions. Prices or ratings missing from a host’s listings do not make that host artificially smaller.')
caption('Table 2. Analysis-specific samples. Source: sample_flow.csv.')
table(['Sample','Listings','Hosts'],[[r.sample,f'{int(r.listings):,}',f'{r.hosts:,}'] for r in read('sample_flow').itertuples()],[3.3,1.7,1.86])
para('RQ1 retains all observed listings. Price analysis requires a finite positive price. The main rating sample requires a score between 1 and 5; one zero score is handled separately. M1, M2 and M3 use the same complete-case sample on the most detailed model’s covariates. Sample-specific host counts differ because some hosts have no usable outcome or covariates.')
para('Raw files are preserved. The notebook records SHA-256 file hashes, software versions, a fixed seed and the cleaning rules. This supports rerunning the analysis on the same snapshot without silently substituting a later download.')
#4
page('3.2 Data quality and price interpretation')
caption('Table 3. Unavailable analysis outcomes by host group. Rating includes one excluded zero. Source: missing_by_group.csv.')
table(['Host group','Listings','Price unavailable','Rating unavailable'],[[r.host_group,f'{int(r.listings):,}',f'{int(r.missing_price):,} ({r.missing_price_pct:.1f}%)',f'{int(r.missing_rating):,} ({r.missing_rating_pct:.1f}%)'] for r in read('missing_by_group').itertuples()],[1.15,1.1,2.3,2.31])
para('Missingness is uneven. About 14.1% of single-host listings lack usable prices, compared with 5.4% in the large-host group. Valid ratings are unavailable for about 41.1% of single-host listings. The outcome comparisons consequently describe listings with available information; they may not describe newly listed, rarely reviewed or otherwise unobserved offers in the same way. We do not impute prices or ratings.')
h('Currency and quoted stay lengths',3)
para('The Inside Airbnb data dictionary defines price in local currency and identifies the dollar sign as a technical export artifact. Bangkok prices are therefore interpreted in THB. Internally, 29,224 raw quote records contain the baht sign. For all 28,663 rows with usable prices, price matches the raw quote’s nightly value within THB 0.02. This supports the numeric parsing rather than a conversion from USD.')
para('The quotes do not all represent equivalent stays. The raw records identify 6,158 monthly-priced quotes and 14,806 quotes with a nonzero discount. These counts cover the full snapshot and can overlap. A nightly equivalent for a longer discounted stay is not directly interchangeable with a short-stay rate. We control for minimum nights in M3 and add quoted duration and a monthly-price flag in a sensitivity model.')
h('Outliers and covariates',3)
para(f'The price distribution has a median of THB {k["price_median"]:,.2f} and a maximum of THB 1,140,000. The maximum is retained in the baseline because an extreme offer is not automatically an error. A sensitivity sample keeps prices between THB {th["price_p01"]:,.2f} and THB {th["price_p99"]:,.2f}, the full positive-price sample’s 1st and 99th percentiles. This excludes {th["price_rows_outside"]:,} price records before complete-case matching.')
para('The numeric bathrooms field is entirely empty, so bathroom counts are parsed from bathrooms_text, with half-baths handled explicitly and shared status retained. There are 116 missing parsed values. Bedrooms are missing in 19 rows and minimum_nights in two. Beds are not included because they overlap capacity and bedrooms and add missingness. The entirely empty neighbourhood field is not used; neighbourhood_cleansed supplies the district control.')
#5
page('4 Analytical methodology')
h('Concentration',2)
para('Hosts are ranked by their number of observed listings. For a top fraction p, the number selected is ceil(p × H), where H is the number of hosts. Ties are ordered by host ID for reproducibility; because tied hosts have equal counts, the supply total does not depend on which tied host is selected. The Gini coefficient is calculated on the ascending host counts x_i as 2Σ(i × x_i)/(HΣx_i) − (H+1)/H. The Lorenz curve plots cumulative host shares against cumulative listing shares.')
h('Group comparisons and uncertainty',2)
para('Price and rating summaries are listing-weighted: hosts with more eligible listings contribute more observations. We report mean, median and interquartile range. Kruskal–Wallis tests compare three distributions; epsilon-squared describes rank-based separation. Pairwise Mann–Whitney tests use Holm correction within each outcome, with rank-biserial effect sizes. These conventional p-values are exploratory because they ignore within-host dependence.')
para('For the principal median contrasts, a stratified cluster bootstrap resamples eligible hosts independently within each group 1,000 times using seed 20261106. Every eligible listing belonging to a sampled host is included, and repeat draws retain their multiplicity. Host sizes and groups remain fixed at their full-snapshot values. We calculate the difference between each multi-listing group’s listing-weighted median and the single-listing median, then use bootstrap percentiles for 95% intervals. These intervals quantify the specified resampling uncertainty, not coverage error in the source dataset.')
h('Adjusted price models',2)
para('The dependent variable is ln(price). M1 includes host-group indicators with single-listing hosts as the reference. M2 adds district and room-type indicators. M3 adds accommodates, bedrooms, parsed bathroom count, shared-bath status and ln(1 + minimum nights). We use OLS with host-clustered covariance, a finite-sample correction and t-based intervals. All three models use the same 28,533 listings and 7,198 hosts.')
para('A group coefficient β is reported as 100[exp(β) − 1] percent, with similarly transformed confidence limits. This is a contrast in conditional geometric-mean prices implied by the log model, not a causal effect or a percentage change in arithmetic mean revenue. R² is in-sample explanatory fit; no out-of-sample forecast claim is made.')
h('Robustness and diagnostics',2)
para('We test price trimming, an entire-home subset, continuous log host size, exclusion of the most influential 1% of records as a diagnostic, and quote-duration controls. The rating-zero sensitivity is separate. We inspect residuals, Q–Q plots, design rank, VIF and Cook distance. No observation is removed solely to achieve statistical significance.')
#6
page('5 Results')
h('5.1 RQ1 concentration of observed supply',2)
para(f'The observed supply is concentrated across host IDs. The top 80 hosts, the rounded-up top 1%, manage 6,584 listings ({k["top1_pct"]:.2f}%). The top 799 hosts manage 17,530 listings ({k["top10_pct"]:.2f}%). The Gini coefficient is {k["gini"]:.3f}. These are exact summaries of this snapshot, rather than estimates of all possible listings in Bangkok.')
caption('Table 4. Host groups and observed supply. Source: host_groups.csv; concentration.csv.')
table(['Listings per host','Hosts','Host share','Listings','Listing share'],[[r.host_group,f'{r.hosts:,}',f'{r.host_share_pct:.2f}%',f'{int(r.listings):,}',f'{r.listing_share_pct:.2f}%'] for r in read('host_groups').itertuples()],[1.45,1,1.25,1.35,1.81])
fig('fig02_concentration.png','Figure 1. Lorenz curve and supply shares. N = 7,989 hosts and 30,922 listings. Source: notebook RQ1.')
para('Single-listing hosts are the most numerous group, but their combined listing share is much smaller than their host share. Large operators are therefore relevant competitors for a small host even though most individual host accounts are small. The distinction between counting hosts and counting listings is central to the business question.')
para('The top-1% boundary is 47 listings per host, with two hosts tied at that count; the top-10% boundary is seven, with 152 tied hosts. Selecting the specified number of equally sized tied hosts leaves the supply share unchanged. The results cannot establish that any host owns the properties, coordinates with other hosts, or has power to set market prices.')
page('5.2 Geographic concentration and local competition')
geo=pd.read_csv(O/'geography_verified.csv',index_col=0)
para('Citywide concentration does not tell an existing host which offers compete directly with its property. We therefore aggregate all 30,922 listings across the 50 districts, retaining host groups from the full Bangkok snapshot. District large-host share is the number of local listings managed by a 6+ host divided by all observed listings in that district; a host can operate in several districts.')
fig('geo_map.png','Figure 2. District listing counts and shares managed by 6+ hosts. All 30,922 listings, including those without prices or ratings; all 50 district names match the supplied GeoJSON. Source: supplied Inside Airbnb Bangkok snapshot and neighbourhood boundaries; district summaries calculated from the supplied data.',width=6.65)
para('Vadhana has 4,486 listings, Huai Khwang 4,138 and Khlong Toei 3,891. Together they account for 12,515 listings, or 40.47% of observed Bangkok supply. Their 6+ host shares are 64.2%, 80.8% and 70.3%, respectively. For a host already operating in these districts, larger operators should be included in the comparable-listing set, while matching room type, capacity and stay conditions before interpreting price differences.')
para('These are counts and shares of listed supply, not measures of booking demand, occupancy or property ownership. The map uses administrative districts, which contain diverse streets and buildings; district boundaries do not define a complete competitive market. Low counts can indicate limited supply, weak demand or incomplete coverage. Option C therefore begins with research into comparable offers and actual booking evidence, not a recommendation to relocate to a lightly shaded district.')
page('5.2.1 District price context for a small host')
caption('Table 5. Eight largest districts by total listings. The first share covers all room types; the second covers all entire homes, including missing prices. Medians use positive-price entire homes only. Host size is fixed on the full snapshot. Source: geography_verified.csv.')
table(['District','All listings','6+ share (all types)','6+ share (entire homes)','Priced entire homes','Median THB/night'],[[nm,f'{r.listings:,.0f}',f'{r.large_share*100:.1f}%',f'{r.entire_large_share*100:.1f}%',f'{r.entire_price_n:,.0f}',f'{r.entire_price_median:,.0f}'] for nm,r in geo.head(8).iterrows()],[1.31,.75,1.05,1.15,1.15,1.45])
fig('geo_prices.png','Figure 3. Entire-home median advertised prices in the eight districts with the most total listings. Positive-price sample; no trimming. These are unadjusted medians, not district effects from M3. Source: supplied snapshot; district summaries calculated from the supplied data.',width=6.5)
para(f'Among the three largest supply districts, entire-home medians are THB 2,342 in Vadhana, THB 1,734 in Huai Khwang and THB 2,040 in Khlong Toei. Within all entire-home listings, their 6+ shares are {geo.loc["Vadhana","entire_large_share"]*100:.1f}%, {geo.loc["Huai Khwang","entire_large_share"]*100:.1f}% and {geo.loc["Khlong Toei","entire_large_share"]*100:.1f}%, respectively. Huai Khwang therefore combines a higher share within this room category with a lower observed median. Price availability still differs from the supply denominator, and capacity, amenities, exact location and quoted stay remain uncontrolled. This comparison does not establish a causal effect of large-host presence.')
para(f'Phra Nakhon illustrates why room type matters: the 6+ share is {geo.loc["Phra Nakhon","large_share"]*100:.1f}% across all listings but {geo.loc["Phra Nakhon","entire_large_share"]*100:.1f}% across its {geo.loc["Phra Nakhon","entire_n"]:.0f} entire homes. Its THB 2,809 median uses only 136 priced entire homes. Hosts should match district, room type, capacity and stay conditions before interpreting price differences. Option C also requires expected bookings, operating costs and lease or switching costs; higher prices or fewer listings alone do not identify a profitable move.')

#7
page('5.3 Market context and RQ2 descriptive results')
para('Entire homes/apartments account for 20,811 listings, or 67.30% of the snapshot, followed by private rooms at 29.98%. Their median observed prices are THB 1,755.95 and THB 1,348.00. This product mix makes an unconditional average a poor substitute for comparing similar offers.')
fig('fig01_market.png','Figure 4. Price and rating distributions. Price uses a log10 axis; all 28,663 positive prices are retained. Rating N = 20,949. Source: notebook Market overview.')
caption('Table 6. Listing-weighted outcomes by host group. Price is THB per night. Source: group_descriptives.csv.')
rows=[]
for r in de.itertuples():
 isprice=r.outcome=='price_clean';fmt=lambda v:f'{v:,.2f}' if isprice else f'{v:.3f}'
 rows.append(['Price' if isprice else 'Rating',r.group,f'{r.N:,}',fmt(r.mean),fmt(r.median),f'{fmt(r.q25)}–{fmt(r.q75)}'])
table(['Outcome','Group','N','Mean','Median','IQR bounds'],rows,[.85,.65,.8,1.2,1.2,2.16])
para('Mean prices are higher than medians and are particularly affected by high-price offers in the smaller-host groups. Median prices, however, are close across groups. Ratings are concentrated near five, so a small absolute change can still be statistically detectable. Comparing both effect size and uncertainty is more useful than ranking groups solely by a p-value.')
#8
page('5.4 RQ2 uncertainty and practical magnitude')
fig('fig03_groups.png','Figure 5. Medians and interquartile ranges by host group. Bars are IQRs, not confidence intervals. Sample sizes appear in Table 6.')
caption('Table 7. Host-cluster bootstrap median differences. Positive values mean the named multi-listing group is higher. Source: bootstrap.csv.')
table(['Outcome','Comparison','Difference','95% interval'],[['Price THB' if r.outcome=='price_clean' else 'Rating points',r.comparison,f'{r.difference:.2f}',f'[{r.ci_low:.2f}, {r.ci_high:.2f}]'] for r in bt.itertuples()],[1.2,1.7,1.2,2.76])
para('The large-host median price is only THB 4.15 above the single-listing median, a difference of 0.26%. Its bootstrap interval includes both moderate negative and positive differences. The 2–5 group is THB 45.67 lower, but its interval also includes zero. The data therefore do not show a clear unadjusted median-price disadvantage for single-listing hosts under this resampling procedure.')
para('The large-host median rating is 0.07 points lower, with a bootstrap interval of −0.09 to −0.05. The 2–5 group differs by −0.01 points, with an interval ending at zero. These are small scale differences and describe reviewed listings, not experimentally measured service quality. Uneven rating availability prevents assuming that all listings would show the same pattern.')
para('The exploratory Kruskal–Wallis price result is H = 6.02, p = 0.049 and epsilon-squared = 0.00014. None of the three price pairwise comparisons is below 0.05 after Holm correction. For ratings, H = 191.23 and epsilon-squared = 0.00903; all corrected pairwise p-values are below 0.05. The small effect sizes and host dependence mean these tests should not dominate the business conclusion. Full tests are in Appendix A and the CSV outputs.')
#9
page('5.5 RQ3 adjusted price associations')
caption('Table 8. Price contrasts relative to single-listing hosts. Percent differences with host-clustered 95% intervals. Source: regression_all.csv.')
table(['Model','2–5 listings','6+ listings','R²'],[[m,effect(cf(m,'2-5')),effect(cf(m,'6+')),f'{co[co.model==m].iloc[0].r2:.3f}'] for m in ['M1','M2','M3']],[.65,2.55,2.75,.91])
for cell in doc.tables[-1].rows[-1].cells:
 for p in cell.paragraphs:p.paragraph_format.keep_with_next=True
doc.paragraphs[-1].paragraph_format.keep_with_next=True
note('All models: N = 28,533 listings, 7,198 hosts. M1: host groups. M2: + district and room type. M3: + capacity, bedrooms, bathrooms, shared bath and minimum stay. Intervals describe conditional geometric-mean price contrasts.')
fig('fig05_regression.png','Figure 6. Group coefficients across nested models. Source: notebook RQ3. The comparison sample remains fixed.')
para('The model sequence does not show a simple disappearance of group differences. For the 6+ group, the unadjusted log-price contrast is −7.60%; adding district and room type makes it −13.13%, and adding listing characteristics moves it to −8.82%. The 2–5 group’s final contrast is −6.38%. Both M3 intervals exclude zero. These are conditional associations under the specified model.')
para('The raw median comparison and the log-price regression answer different questions. Equal medians across the whole city can coexist with different conditional geometric-mean prices when room mix, location and distribution tails differ. The regression result should not be described as contradicting Table 7, nor used as a recommended discount for a particular property.')
para('M3 explains 46.94% of in-sample variation in log price. Considerable variation remains unexplained. Unmeasured amenities, building quality, exact location, guest targeting and pricing choices may account for part of the association. Host-clustered standard errors address within-host dependence, not omitted-variable bias.')
#10
page('6 Discussion and robustness')
h('6.1 Sensitivity of the findings',2)
caption('Table 9. Sensitivity of the 6+ versus single-listing contrast. Source: robustness_all.csv; baseline from regression_all.csv.')
rr=[['Baseline M3',f'{len([])+k["reg_N"]:,}',effect(cf('M3','6+'))]]
for name in ['Trim 1-99','Entire homes','Drop top 1pct Cook','Quote duration controls']:
 r=cf(name,'6+',rob);rr.append([name,f'{r.N:,.0f}',effect(r)])
table(['Specification','N','Price contrast and 95% interval'],rr,[2.1,1,3.76])
para('The group-based negative contrast persists when price tails are trimmed, when only entire homes are analysed, and when the most influential 1% of observations are removed. The entire-home model omits room type and the shared-bath indicator because they are constant within that subset. Full-snapshot host group assignments are retained throughout.')
para('Quoted duration is available for every baseline regression record. Adding log quoted duration and a monthly-price flag changes the large-group contrast to −9.13%, with an interval of −13.54% to −4.50%. This suggests that these particular quote features do not explain away the group contrast. They do not standardize the dates, availability, discounts or guest conditions of all offers.')
r=rob[(rob.model=='Log host size')&(rob.term=='log_host_size')].iloc[0]
para(f'The continuous specification is an important qualification. Its log-host-size coefficient is {r.beta:.4f}, with a 95% interval [{r.ci_low:.4f}, {r.ci_high:.4f}] and p = {r.p:.3f}. In a log-log model this is an elasticity, not a group percentage difference. The interval spans zero. Group differences are therefore not evidence of a stable monotonic relationship across the full host-size range.')
ct=read('m3_host_contrast').iloc[0]
para(f'A supplementary linear contrast within M3 compares 6+ directly with 2–5 listings: {ct.pct:.2f}% (95% interval {ct.pct_low:.2f}% to {ct.pct_high:.2f}%; p = {ct.p:.3f}; Appendix A4). The interval includes zero, so the model does not establish an additional price difference between these two groups. This is compatible with a difference between single- and multiple-listing hosts, but neither proves a step function nor establishes equivalence between the multi-listing groups. The continuous specification imposes one slope in log host size, which addresses a different functional-form question.')
para('Including the single zero-rating record changes the 2–5 group’s mean from 4.7456 to 4.7447 and leaves its median at 4.89. It does not change the other groups. The zero-handling choice is therefore immaterial to the main median-rating conclusion. Price and rating robustness are kept separate because they involve different outcomes and exclusions.')
#11
page('6.2 Model diagnostics and scope of inference')
fig('fig04_diagnostics.png','Figure 7. M3 residual and Q–Q diagnostics. Source: notebook RQ3. Log transformation reduces but does not remove distributional irregularities.')
para(f'The baseline design has full rank: {dg["design_rank"]} independent columns out of {dg["design_columns"]}. VIFs for the five numeric controls in the full design range from 1.30 to 1.94, which does not suggest severe collinearity among these controls. This is not a test that the chosen controls are sufficient or causally appropriate.')
para(f'Cook distance flags influence rather than data error. Its maximum is {dg["max_cooks"]:.3f}, and {dg["cook_above_4N"]:,} records exceed the heuristic 4/N threshold. Because this threshold becomes small in a large sample, automatic deletion would be inappropriate. The notebook exports the most influential records and reports a separate exclusion sensitivity; the baseline retains them.')
para('The Q–Q plot shows departures in the tails. The residual plot should not be read as proof of a fully specified linear relationship. The model uses a parsimonious combination of categorical location/product controls and linear numeric terms, and nonlinearities or missing attributes can remain. Clustered covariance is preferable to independence-based covariance here, but it does not make the residual distribution normal or remove model bias.')
h('Why the estimates are not causal',3)
para('Host size is chosen rather than randomly assigned. More capable operators may acquire additional listings; expensive or unusual properties may be managed by smaller hosts; and some operators may split properties across host IDs. The snapshot cannot separate these mechanisms. Accordingly, “associated with a lower advertised price” is appropriate, while “scale reduces price” is not.')
para('The bootstrap treats observed host clusters as exchangeable within groups. Regression inference assumes independent clusters after conditioning, an approximation that may be weakened by shared neighbourhood shocks or related operators. Neither method corrects incomplete market coverage. The study is a description and model-based analysis of one observed city snapshot, with explicit uncertainty under stated assumptions.')
#12
page('7 Courses of action')
h('7.1 Alternatives and managerial recommendation',2)
caption('Table 10. Strategic alternatives for an existing small host. Evidence comes from RQ1–RQ3 and the district analysis; benefits and costs below are managerial assessments, not estimated intervention effects.')
table(['Criterion','A Price competition','B Quality and experience','C Location or segment'],[
 ['What this study shows','M3: 6+ hosts have 8.82% lower conditional prices than single hosts; this does not estimate demand elasticity.','Single-host median rating is 0.07 points higher than 6+ hosts; this does not establish returns to service investment.','The three largest supply districts contain 40.47% of listings; district shares and prices vary, but demand is unobserved.'],
 ['Potential benefit','A targeted price test may fill otherwise unsold nights if additional bookings offset lower margins.','Fixing a recurring service problem may reduce complaints and improve retention or willingness to pay.','A better-matched location or segment may reduce direct competition or improve customer fit.'],
 ['Main risk','Discounts may reduce margin without enough additional bookings; timing may confound the result.','Spending and labour may not be recovered; higher ratings need not produce additional contribution.','Sparse supply may signal weak demand; relocation adds fixed commitments and switching costs.'],
 ['Evidence requirements','Spare capacity and evidence of price resistance; own elasticity is unknown.','A recurring, correctable service issue; rating gaps do not establish intervention returns.','Local comparable offers, actual booking evidence and operating economics.'],
 ['Financial exposure','Limit discount depth, eligible dates and duration; monitor foregone margin and test costs.','THB 3,000 initial spending cap, THB 12,000 total; track labour and operating losses separately.','Research costs first; relocation adds lease commitments, switching costs and downtime.'],
 ['Reversibility','Future prices can be restored; already discounted bookings cannot be reversed.','A small service change can stop; sunk spending and past labour cannot be recovered automatically.','Segment tests may be reversible; a new lease or relocation is harder to reverse.'],
 ['Feasibility','Host controls prices and has comparable booking records; avoid blanket cuts.','Host controls the identified service issue and can implement an affordable correction.','Requires flexibility, reliable local economics and a feasible operating arrangement.'],
 ['Measurement','Track contribution per available night, booked nights and realized rate against a matched baseline.','Use the same contribution KPI and comparison standard; also track the targeted complaint.','Estimate contribution after all local and switching costs before commitment.'],
 ['Conditional choice','May be preferable when evidence points to price resistance and no material service issue exists.','Preferred first pilot when a documented service problem meets the eligibility and budget conditions.','Research first; district supply and median prices do not identify an optimal location.']],[1.0,1.95,1.96,1.95])
para('Both A and B can be small, reversible experiments, and both can lose money. Option B is preferred only when the host has identified a recurring guest-experience problem that can be corrected affordably under its control. Its staged spending cap and service-specific outcome make that problem testable; they do not establish superior ROI or cap all possible operating losses. If price resistance is the better-supported problem and no correctable service issue exists, a bounded Option A test may be preferable. Apply the same standards for financial exposure, feasibility, reversibility and contribution measurement to both.')
para('Before either test, specify the permitted spending or discount exposure, review dates and a credible baseline. Keep service and price changes separate where feasible. The district findings improve competitor matching for A and C but do not justify relocation without booking and cost evidence. The limits below are managerial assumptions, not thresholds estimated from this snapshot.')
page('7.2 Pilot schedule and decision rules')
para('The following protocol is a proposed plan for one existing host. Every duration, budget cap and threshold is a managerial assumption that the host should approve before observing pilot outcomes. No pilot has been run. The six-month horizon starts when the service change begins; the four-week baseline precedes it.')
caption('Table 11. Pilot protocol. Planning assumptions, not observed or statistically optimized thresholds.')
table(['Stage','Timing','Action and spending limit'],[
 ['Eligibility and baseline','Four weeks before launch','Confirm a recurring service issue. Collect booking, cost and complaint records. Avoid confounding price changes. If records are inadequate, do not launch.'],
 ['Small trial','Weeks 1–8','Test one service change. Cap cumulative improvement spending at THB 3,000. Review results every two weeks.'],
 ['Conditional continuation','Months 3–6','Release up to THB 9,000 more only after the week-8 gate. Total improvement budget cannot exceed THB 12,000, including the trial.'],
 ['Final review','End of month 6','Compare cumulative incremental contribution with actual investment. Scale only if the investment is recovered and service guardrails hold.']],[1.35,1.3,4.21])
para('Primary KPI: operating contribution per available night = (realized accommodation revenue minus platform fees, refunds, variable servicing costs and incremental labour costs) / nights offered for sale. Track booked nights, realized nightly rate, workload and issue-specific complaints as secondary measures. Track improvement spending separately and subtract it once when assessing net incremental contribution.')
para('Stop or pause new spending immediately if the current budget cap is reached or a serious service incident occurs. Pause if two consecutive 14-day reviews show contribution per available night more than 10% below the matched baseline. Review all periods with nights offered for sale, including low-booking periods; do not require eight occupied nights, which could suppress the safeguard precisely when bookings fall. Mark periods without available nights as unassessable and withhold further spending. Repeated complaints about the targeted issue in two completed stays also trigger review. These conservative risk limits are managerial assumptions, not significance tests.')
para('At week 8, continuation requires at least ten completed stays, at least a 5% improvement in contribution per available night against the pre-specified matched baseline, no worsening of the targeted complaint pattern, and a nonnegative six-month net-contribution scenario using observed results and explicit assumptions for remaining months. The 5% threshold is a screening condition, not break-even: under Section 7.3’s full-spend assumptions and unchanged nights offered, recovering THB 12,000 requires about 8.55% more operating contribution. If evidence is insufficient, do not release the second-stage budget; extend measurement without extra improvement spending or stop.')
para('Match weekday mix and document holidays, seasonality, availability and price changes. Without a credible comparison, mark the result inconclusive rather than attribute it to the intervention. The full-spend scenario in Section 7.3 illustrates the maximum THB 12,000 budget; actual evaluation must use actual spend and the fuller cost definition above. The simplified scenario is not a forecast.')
#13
page('7.3 Hypothetical break-even decision scenario')
para('The following scenario is illustrative and does not use observed booking demand. Assume a baseline nightly price of THB 1,600, variable cost of THB 300 per occupied night, 18 occupied nights per month, a six-month evaluation period and a THB 12,000 improvement cost. All inputs are assumptions; 1,600 is a rounded illustration, not an estimated optimal price.')
para('Incremental contribution over six months equals 6 × [(1,600 + ΔP − 300) × (18 + Δn) − (1,600 − 300) × 18] − 12,000, where ΔP is the change in realized nightly price and Δn is the change in occupied nights per month. The calculation holds other costs constant and does not include financing, tax or changes in the owner’s labour cost.')
caption('Table 12. Hypothetical six-month incremental contribution in THB. Source: scenario.csv. Columns vary occupied nights per month.')
s=read('scenario').pivot(index='price_uplift_THB',columns='occupied_nights_change',values='net_incremental_THB_6months')
table(['Nightly uplift','−2 nights','No change','+2 nights'],[[f'THB {int(i)}']+[f'{v:,.0f}' for v in row] for i,row in s.iterrows()],[1.65,1.7,1.7,1.81])
fig('fig06_scenario.png','Figure 8. Scenario sensitivity. All price and occupancy changes are assumptions, not model predictions.',width=6.1)
para('At unchanged occupancy, the break-even uplift is THB 111.11 per occupied night: 12,000 divided by 6 × 18. A THB 100 uplift would still leave a THB 1,200 shortfall. A THB 200 uplift yields THB 9,600 only if occupancy holds; losing two occupied nights per month instead produces a THB 8,400 loss. This makes the need to observe both price and demand explicit.')
#14
page('8 Limitations and conclusion')
h('8.1 Limitations',2)
para('Coverage and time. This is one observed Bangkok snapshot, collected across several days. Listings can enter, disappear or change prices, and the file may not cover every market offer. There is no time series with which to establish trends in concentration. Host IDs are operational identifiers, not verified owners or corporate groups.')
para('Outcome selection. Prices and ratings are missing unevenly across groups. A rating requires a review history, so the rating sample can disproportionately represent established or more active listings. The analysis reports missingness rather than assuming that excluded listings resemble included ones. No imputation resolves this selection problem.')
para('Price measurement. Values are advertised nightly equivalents from quotes with varying dates, lengths and discounts. Quoted-duration controls address only part of this heterogeneity. The snapshot does not show transactions, host costs, net profits or causal price elasticity. Availability and source-provided estimated occupancy or revenue are not used as actual bookings or realized earnings.')
para('Model and inference. The controls omit some amenities, building characteristics and exact-location effects. Linear functional forms and group cutoffs are simplifications. Host clustering does not account for every possible relationship between operators. Bootstrap intervals describe a chosen resampling mechanism, not the uncertainty from incomplete platform coverage. The continuous size result explicitly limits claims of a universal scale effect.')
h('8.2 Deviations from the proposal and reasons',2)
para('The research questions and three host groups are unchanged. We added a raw-quote audit, parsed bathrooms, an invalid-zero rating rule, and a common complete-case sample for nested regressions. Quote-duration controls and influential-observation sensitivity were added because the observed prices and residuals warranted them. Numeric bathrooms, response-rate variables and other wholly missing fields were not used. The entire-home sensitivity drops constant room-type and shared-bath terms. These are documented implementation choices rather than post-hoc changes to the intended business question.')
para('District comparisons elaborate the neighbourhood EDA and Option C already planned in the proposal. The direct M3 contrast clarifies the host-group comparison; the six-month pilot specifies implementation assumptions for the planned courses of action. These additions do not change RQ1–RQ3.')
h('8.3 Conclusion',2)
para(f'The answer to RQ1 is that a relatively small share of observed host IDs manages a large share of listing supply: top 10% hold {k["top10_pct"]:.2f}%. For RQ2, raw median prices are close and their cluster-bootstrap intervals include zero, while the large-host median rating is modestly lower. For RQ3, categorical host-group contrasts remain negative after adjustment and several sensitivity checks, but a continuous log-size relationship is not established.')
para('Geographic concentration strengthens the case for local competitor matching: the three largest supply districts contain 40.47% of listings, while their entire-home prices and large-host shares differ. This supports targeted research under Option C, not a claim that a less crowded or higher-priced district produces better returns.')
para('For a host with a documented, affordable-to-fix service problem, the preferred response is a bounded experience pilot. When evidence instead points to price resistance, a controlled price test may be more suitable. Actual booking and cost records determine whether either change earns its cost. Concentration warrants understanding competitors; it does not establish that a small host cannot compete.')
#15
page('References')
refs=[
'Gyódi, K. (2019). Airbnb in European cities: Business as usual or true sharing economy? Journal of Cleaner Production, 221, 536–551. https://doi.org/10.1016/j.jclepro.2019.02.221',
'Cameron, A. C., & Miller, D. L. (2015). A practitioner’s guide to cluster-robust inference. Journal of Human Resources, 50(2), 317–372. https://doi.org/10.3368/jhr.50.2.317',
'Inside Airbnb. (2026). Bangkok detailed listings, collection initiated 22 September 2026; neighbourhood CSV and GeoJSON. https://insideairbnb.com/get-the-data/ (source page checked 6 November 2026; supplied files used for computation).',
'Inside Airbnb. (n.d.). Data dictionary for the detailed listings file, version 4.3. https://docs.google.com/spreadsheets/d/1iWCNJcSutYqpULSQHlNyGInUvHg2BoUGoNRIGa6Szc4/edit (accessed 6 November 2026).',
'Inside Airbnb. (n.d.). Data assumptions. https://insideairbnb.com/data-assumptions/ (accessed 6 November 2026).']
for r in refs:para(r)
#16
page('Appendix A Supplementary statistical results')
caption('A1. Exploratory Kruskal–Wallis tests. These tests do not account for within-host dependence.')
table(['Outcome','H','Naive p','Epsilon-squared'],[['Price' if r.outcome=='price_clean' else 'Rating',f'{r.H:.3f}',pval(r.p_naive),f'{r.epsilon_squared:.6f}'] for r in read('kruskal').itertuples()],[1.6,1.3,1.5,2.46])
caption('A2. Pairwise Mann–Whitney tests with Holm adjustment within outcome. Rank-biserial is positive when the first group tends to be higher.')
table(['Outcome','First vs second','Holm p','Rank-biserial'],[['Price' if r.outcome=='price_clean' else 'Rating',f'{r.first} vs {r.second}',pval(r.p_holm),f'{r.rank_biserial:.4f}'] for r in read('pairwise').itertuples()],[1.1,1.8,1.5,2.46])
caption('A3. M3 numeric-control VIFs, calculated against the full design.')
table(['Control','VIF'],[[r.variable,f'{r.VIF_in_full_design:.3f}'] for r in read('vif').itertuples()],[4.8,2.06])
para('Effect-size formulas: epsilon-squared = max[0, (H − k + 1)/(N − k)], with k = 3. Pairwise rank-biserial = 2U/(n1*n2) − 1. These rank-based summaries describe distributional separation; they are not price percentages and do not account for clustered uncertainty. The primary median uncertainty assessment is the host-cluster bootstrap in Table 7.')
caption('A4. Supplementary M3 linear contrast: 6+ versus 2–5 listings. Same 28,533 listings and host-clustered covariance as M3. Source: m3_host_contrast.csv.')
table(['Contrast','Price difference','95% interval','p-value'],[['6+ vs 2–5',f'{ct.pct:.2f}%',f'[{ct.pct_low:.2f}%, {ct.pct_high:.2f}%]',f'{ct.p:.3f}']],[1.4,1.5,2.5,1.46])
#17
page('Appendix B Output traceability and rerun instructions')
caption('B1. Report items and reproducible outputs in the notebook outputs directory.')
trace=read('report_traceability');table(['Report item','Output file or evidence'],[[r.report_item,r.output_file] for r in trace.itertuples()],[1.25,5.61])
para('Place the notebook alongside data/ and outputs/. The data folder must contain exactly one listings*.csv.gz file plus neighbourhoods.csv and neighbourhoods.geojson. Install the packages listed in requirements.txt, select a Python kernel, then restart and run all cells. The notebook regenerates all statistical and district outputs. Its final code cell exports Table 5 data and Figures 2–3; Appendix C defines the calculations.')
para('The full regression exports include every coefficient, clustered standard error, confidence interval, p-value, sample size, host count and fit statistic. Separate summary text files preserve model details. Raw inputs are included in the project ZIP so the analysis can be rerun without a network download. The package includes build_final.py to generate this memo from the outputs. Appendix C defines the district calculations.')
h('Source verification and reproducibility',2)
para('Gyódi’s article metadata and abstract were checked against the publisher search record and university repository record. The background discussion relies on the abstract-level finding, not an inaccessible full-text result. Cameron and Miller’s bibliographic information and methodological summary were checked against the journal record. The Inside Airbnb dictionary and assumptions page were read directly. ').paragraph_format.keep_together=True
para('Data definitions were cross-checked against the actual 2026 file because the dictionary is an older version and does not fully document the added quote fields. The quoted-price audit therefore uses the raw quote objects directly. The downloadable package includes source file hashes, the executed notebook, exported results and a table-to-output traceability file.')
para('Execution note: The notebook contains 11 code cells and generates Figures 1–8. All cells were executed in order in a fresh IPython process on 7 November 2026 with no execution errors. The notebook and outputs/ directory contain the results. Browser Jupyter UI execution was not tested.')
page('Appendix C District definitions and calculation')
para('District listing counts include every observed row. Large-host share is the proportion managed by a host with at least six listings across the full Bangkok snapshot. Table 5 reports this share separately for all room types and for all entire homes/apartments, including those without prices. The price median and its sample size use only entire homes with positive numeric prices. Thus the two entire-home columns share a room category but not an identical missing-price denominator. Missing prices are not imputed.')
para('The notebook groups listings by neighbourhood_cleansed, joins supply and price summaries, and orders districts by total listings. Table 5 and Figure 3 display the eight largest supply districts. Figure 2 joins all 50 district names to the supplied GeoJSON, using the same listing counts and all-room large-host shares. District medians are unadjusted and differ from conditional price contrasts in M3. They do not measure demand, occupancy or profit.')
para('The final code cell exports geography_verified.csv, geo_map.png and geo_prices.png and embeds the table and both figures in the notebook. It checks district totals, all-room large-host shares and all-room price medians against districts.csv. The boundaries confirm name consistency, not complete market coverage. Price comparisons remain sensitive to capacity, amenities, exact location and quoted stay within each district.')

for root in [doc._element,doc.styles.element]:
 for el in list(root.iter(qn('w:pBdr'))):el.getparent().remove(el)
for root in [doc._element,doc.styles.element]+[s.header._element for s in doc.sections]+[s.footer._element for s in doc.sections]:
 for rf in root.iter(qn('w:rFonts')):
  rf.attrib.clear()
  for a in ['ascii','hAnsi','eastAsia','cs']:rf.set(qn('w:'+a),'Times New Roman')
 for col in root.iter(qn('w:color')):
  col.attrib.clear();col.set(qn('w:val'),'000000')
 for run in root.iter(qn('w:r')):
  rp=run.find(qn('w:rPr'))
  if rp is None:rp=OxmlElement('w:rPr');run.insert(0,rp)
  rf=rp.find(qn('w:rFonts'))
  if rf is None:rf=OxmlElement('w:rFonts');rp.insert(0,rf)
  rf.attrib.clear()
  for a in ['ascii','hAnsi','eastAsia','cs']:rf.set(qn('w:'+a),'Times New Roman')
  col=rp.find(qn('w:color'))
  if col is None:col=OxmlElement('w:color');rp.append(col)
  col.attrib.clear();col.set(qn('w:val'),'000000')
doc.save(P/'Airbnb_Bangkok_Team3_Final_Revised.docx')
print('Report saved; paragraphs',len(doc.paragraphs),'tables',len(doc.tables))
