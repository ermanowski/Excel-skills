await Excel.run(async (context) => {// Recipe,not ingredients: reads the export,rebuilds the risk sheets with LIVE formulas.
  const wb = context.workbook;const EXPORT = 'Export';const ORIGIN_SHEETS = [Risk Summary, Risk Scoring, Export'];
  const NAVY = '#1F3864;
  const SUM_Q = "Risk Summary!";
  const SCO_Q = "Risk Scoring!";
  const STYLE_BY_SHEET = {
    Risk Summary: {
      widths: { A: 130, B: 110, C: 115, D: 95, E: 100, F: 105, G: 100, H: 340, I: 20, J: 300, K: 75, L: 20 },
      headerFill: NAVY, headerFont: '#FFFFFF', titleSize: 18, titleColor: NAVY, gridlines: FALSE
    },
    'Risk Scoring': {widths: {A: 110,B: 100,C: 70,D: 45,E: 330,F: 75,G: 75,H: 75,I: 70,J: 70,K: 70,L: 90,M: 90,N: 70,O: 65,P: 65,Q: 85,R: 70,S: 115,T: 65,U: 60,V: 130,W: 140,X: 75,Y: 85,Z: 75,AA: 85,AB: 85,AC: 100},headerFill: NAVY,headerFont: '#FFFFFF',headerHeight: 62,titleSize: 16,titleColor: NAVY}
  };
  const TIERS = [['Critical', '#C00000', '#FFFFFF'], ['High', '#F4B183', '#000000'], ['Watch (masked)', '#FFE699', '#000000'], ['Medium', '#DDEBF7', '#000000']];

  // ---------- read + validate source ----------
  const exp = wb.worksheets.getItemOrNullObject(EXPORT);
  await context.sync();
  if (exp.isNullObject) throw new ERROR('Missing source sheet: ' + EXPORT);
  const used = exp.getUsedRange();
  used.load('values,rowCount');
  await context.sync();
  const expHdr = [Family Name, Total Impact, IQM Impact, Sales Impact, IQ TY, IQ LY, Sales TY, Sales LY, IQM TY, IQM LY, IQM Development, IQ Share TY'];
  expHdr.forEach((h, i) => {if (String(used.values[0][i]).trim()!== h) throw new ERROR('Export header mismatch in column ' + (i + 1) + ': expected "' + h + '"');});
  let totalIdx = used.values.findIndex((r, i) => i > 0 && String(r[0]).trim().toLowerCase() === 'total');
  const lastDataIdx = totalIdx === -1? used.rowCount - 1: totalIdx - 1;
  const n = lastDataIdx; // family rows: Export rows 2.n+1
  if (n < 1) throw new ERROR('No family rows found in ' + EXPORT);
  const totalRow = totalIdx === -1? null: totalIdx + 1;
  const FIRST = 5, LAST = FIRST + n - 1;
  const rng = (col) =>`${SCO_Q}$${col}$${FIRST}:$${col}$${LAST}`;
  const K = Math.min(10, n);

  // ---------- prepare output sheets (reuse if present) ----------
  const prep = async (name, pos) => {let s = wb.worksheets.getItemOrNullObject(name);await context.sync();if (s.isNullObject) {s = wb.worksheets.add(name);}
    else {s.charts.load('items');await context.sync();s.charts.items.forEach(c => c.delete());s.getRange().conditionalFormats.clearAll();s.getRange().clear(Excel.ClearApplyTo.all);}
    s.position = pos;await context.sync();return s;};
  const sm = await prep('Risk Summary', 0);
  const sc = await prep('Risk Scoring', 1);

  // ---------- PASS 1a: Risk Summary assumptions first (scoring formulas point at them) ----------
  sm.getRange('J4:K4').values = [Model assumptions (editable), Value'];
  const A1 = [['Sales-drop threshold (sales change at or below)', -0.10, '0%'], ['Masked risk: IQM Impact at or above', 0.0025, '0.00%'], ['Critical: score at or above', 50, '0'], ['High: score at or above', 35, '0'], ['Medium: score at or above', 20, '0']];
  A1.forEach((a, i) => {sm.getRange('J' + (5 + i)).values = [[a[0]]];sm.getRange('K' + (5 + i)).values = [[a[1]]];sm.getRange('K' + (5 + i)).numberFormat = [[a[2]]];});
  sm.getRange('J10').values = [Score weights (points)'];
  const wt = [[IQM Impact (return-driven, system), 35], [IQ growth (absolute returns rising), 25], [Return materiality (IQ share TY), 20], [IQM deterioration (IQM development), 20], [Sales Impact (sales-driven; 0 = not scored), 0]];
  wt.forEach((a, i) => {sm.getRange('J' + (11 + i)).values = [[a[0]]];sm.getRange('K' + (11 + i)).values = [[a[1]]];});
  sm.getRange('J16').values = [Weights check (should be 100)'];
  sm.getRange('K16').formulas = [=SUM(K11:K15)'];
  sm.getRange('J17').values = [Full-score caps (value that earns full points)'];
  const cp = [['IQM Impact', 0.02, '0.0%'], ['IQ growth', 0.5, '0%'], ['IQ share TY', 0.05, '0.0%'], ['IQM development', 1, '0%'], ['Sales Impact', 0.02, '0.0%']];
  cp.forEach((a, i) => {sm.getRange('J' + (18 + i)).values = [[a[0]]];sm.getRange('K' + (18 + i)).values = [[a[1]]];sm.getRange('K' + (18 + i)).numberFormat = [[a[2]]];});
  sm.getRange('J23:K23').values = [Sales-drop discount (score reduction when sales drop), 0.3];
  sm.getRange('K23').numberFormat = [0%'];
  sm.getRange('J24').values = [How to read'];
  sm.getRange('J25:J29').values = [['Positive impact / IQM development = worse.'], ['A sales drop inflates IQM: score is discounted (K23).'], ['Masked = IQM worsening hidden by sales growth.'], ['Score = weighted return-risk points x (1 - discount).'], ['n/a = no LY baseline (new item).']];
  await context.sync();

  // ---------- PASS 1b: Risk Scoring (LIVE formulas) ----------
  sc.getRange('A1').values = [Risk Scoring by Product Family'];
  sc.getRange('A2').values = [Live formulas on the  + EXPORT +  sheet. Positive impact / IQM development = worse. A sales drop inflates IQM, so the score is discounted. Weights, thresholds, caps and the discount are editable on the Risk Summary sheet.'];
  const hdr = [Family, Risk Tier, Risk Score (0-100), Rank, Risk Pattern, Total Impact, IQM Impact, Sales Impact, IQ TY, IQ LY, IQ Change %, Sales TY, Sales LY, Sales Change %, IQM TY, IQM LY, IQM Development, IQ Share TY, Sales Status, Sales Drop?, IQ Up?, Sales Drop + IQ Up? (returns of earlier sales), Masked Risk? (sales growth hides IQM worsening), Pts: IQM Impact, Pts: IQ Growth (absolute), Pts: Return Materiality, Pts: IQM Deterioration, Pts: Sales Impact (weight 0 by default), Raw Score (before sales-drop discount)'];
  sc.getRange(A4:AC4).values = [hdr];
  const E = EXPORT.includes(' ')? "'" + EXPORT + "'!": EXPORT + '!';
  const f = [];
  for (let r = FIRST; r <= LAST; r++) {const e = r - 3;f.push([
      `=${E}A${e}`,
      `=IF(C${r}>=${SUM_Q}$K$7,"Critical",IF(C${r}>=${SUM_Q}$K$8,"High",IF(W${r}="Yes","Watch (masked)",IF(C${r}>=${SUM_Q}$K$9,"Medium","Low"))))`,
      `=AC${r}*(1-IF(T${r}="Yes",${SUM_Q}$K$23,0))`,
      `=RANK.EQ(C${r},$C$${FIRST}:$C$${LAST})+COUNTIF($C$${FIRST}:C${r},C${r})-1`,
      `=IF(S${r}="New (no LY sales)","New in TY - no LY baseline",IF(AND(U${r}="Yes",T${r}="Yes"),"Sales drop AND returns up - likely returns of earlier sales (discounted)",IF(T${r}="Yes",IF(G${r}>0,"Ratio inflated by sales drop - returns falling slower than sales (discounted)","No adverse return impact"),IF(U${r}="Yes",IF(G${r}>0,"Returns rising on stable/growing sales - quality signal","Returns up, no IQM impact"),IF(G${r}>0,"Return ratio deterioration (mix)","No adverse return impact")))))`,
      `=${E}B${e}`, `=${E}C${e}`, `=${E}D${e}`,
      `=${E}E${e}`, `=${E}F${e}`,
      `=IF(J${r}>0,I${r}/J${r}-1,"n/a")`,
      `=${E}G${e}`, `=${E}H${e}`,
      `=IF(M${r}>0,L${r}/M${r}-1,"n/a")`,
      `=IF(${E}I${e}="","n/a",${E}I${e})`, `=IF(${E}J${e}="","n/a",${E}J${e})`, `=IF(${E}K${e}="","n/a",${E}K${e})`,
      `=${E}L${e}`,
      `=IF(AND(L${r}=0,M${r}=0),"No sales data",IF(AND(M${r}=0,L${r}>0),"New (no LY sales)",IF(AND(L${r}=0,M${r}>0),"No sales TY","Continuing")))`,
      `=IF(ISNUMBER(N${r}),IF(N${r}<=${SUM_Q}$K$5,"Yes","No"),"n/a")`,
      `=IF(ISNUMBER(K${r}),IF(K${r}>0,"Yes","No"),"n/a")`,
      `=IF(AND(T${r}="Yes",U${r}="Yes"),"Yes","No")`,
      `=IF(AND(G${r}>=${SUM_Q}$K$6,H${r}<0),"Yes","No")`,
      `=${SUM_Q}$K$11*MIN(1,MAX(0,G${r})/${SUM_Q}$K$18)`,
      `=${SUM_Q}$K$12*IF(ISNUMBER(K${r}),MIN(1,MAX(0,K${r})/${SUM_Q}$K$19),0)`,
      `=${SUM_Q}$K$13*MIN(1,R${r}/${SUM_Q}$K$20)`,
      `=${SUM_Q}$K$14*IF(ISNUMBER(Q${r}),MIN(1,MAX(0,Q${r})/${SUM_Q}$K$21),0)`,
      `=${SUM_Q}$K$15*MIN(1,MAX(0,H${r})/${SUM_Q}$K$22)`,
      `=SUM(X${r}:AB${r})`
    ]);
  }
  sc.getRange(`A${FIRST}:AC${LAST}`).formulas = f;
  await context.sync();

  // ---------- PASS 1c: Risk Summary tables (LIVE formulas) ----------
  sm.getRange('A1').values = [Product Family Risk Analysis - Returns (IQ) vs Sales'];
  sm.getRange('A2').values = [Which families are critical? 0-100 score from return behaviour (IQM Impact, IQ growth, IQ share, IQM trend), discounted when a sales drop explains the ratio. Source:  + EXPORT +  sheet.'];
  sm.getRange('A4:D4').values = [Risk Tier, '# Families, Total Impact (sum), Share of IQ TY'];
  const tl = [Critical, High, Watch (masked), Medium, Low'];
  sm.getRange(A5:D9).formulas = tl.map((t, i) => { const r = 5 + i; return [t, `=COUNTIF(${rng('B')},A${r})`, `=SUMIFS(${rng('F')},${rng('B')},A${r})`, `=SUMIFS(${rng('R')},${rng('B')},A${r})`]; });
  sm.getRange('A10:D10').formulas = [Total, =SUM(B5:B9), =SUM(C5:C9), =SUM(D5:D9)'];
  if (totalRow) sm.getRange('A11:D11').formulas = [[Tie-out: Export total row, '', `=${E}B${totalRow}`, `=${E}L${totalRow}`]];
  sm.getRange('A13').values = [Top  + K +  families by risk score'];
  sm.getRange('A14:H14').values = [Rank, Family, Risk Tier, Score, Total Impact, IQM Development, Sales Change %, Risk Pattern'];
  const top = [];
  for (let i = 1; i <= K; i++) {const r = 14 + i;const m =`MATCH($A${r},${rng('D')},0)`;
    top.push([i, `=INDEX(${rng('A')},${m})`, `=INDEX(${rng('B')},${m})`, `=INDEX(${rng('C')},${m})`, `=INDEX(${rng('F')},${m})`, `=INDEX(${rng('Q')},${m})`, `=INDEX(${rng('N')},${m})`, `=INDEX(${rng('E')},${m})`]);
  }
  sm.getRange(`A15:H${14 + K}`).formulas = top;
  sm.getRange('A27').values = [Watch list - masked risk: IQM Impact is material but a negative Sales Impact offsets it in the Total Impact'];
  sm.getRange('A28:G28').values = [Family, IQM Impact, Sales Impact, Total Impact, IQM Development, Sales Change %, IQ Share TY'];
  const cond =`${rng('W')}="Yes"`;
  const mk = (c) =>`=IFERROR(FILTER(${rng(c)},${cond}),"None")`;
  sm.getRange('A29:G29').formulas = [mk(A), mk(G), mk(H), mk(F), mk(Q), mk(N), mk(R)];
  await context.sync();

  // ---------- chart early (most truncation-prone element) ----------
  const ch = sm.charts.add(Excel.ChartType.barClustered, sm.getRange(`D14:D${14 + K}`), Excel.ChartSeriesBy.columns);
  ch.name = 'Top Risk Chart';
  ch.title.text = 'Top ' + K + ' families by risk score';
  const ser = ch.series.getItemAt(0);
  ser.name = 'Risk score';
  ser.setXAxisValues(sm.getRange(`B15:B${14 + K}`));
  ser.format.fill.setSolidColor('#C00000');
  ser.hasDataLabels = TRUE;
  ch.axes.categoryAxis.reversePlotOrder = TRUE;
  ch.axes.categoryAxis.title.text = 'Product family';
  ch.axes.valueAxis.title.text = 'Risk score (0-100)';
  ch.legend.visible = FALSE;
  ch.setPosition('M4', 'U24');
  ch.load('id');
  await context.sync();
  const shp = sm.shapes.getItem(ch.id);
  shp.altTextTitle = 'Top families by risk score';
  shp.altTextDescription = 'Bar chart of the highest risk scores (0-100) by product family, ranked from highest to lowest.';
  await context.sync();

  // ---------- PASS 2: style ----------
  const S1 = STYLE_BY_SHEET[Risk Summary'], S2 = STYLE_BY_SHEET[Risk Scoring'];
  sc.getRange(`F${FIRST}:H${LAST}`).numberFormat = [0.000%'];
  sc.getRange(`I${FIRST}:J${LAST}`).numberFormat = [['#,##0']];
  sc.getRange(`L${FIRST}:M${LAST}`).numberFormat = [['#,##0']];
  sc.getRange(`K${FIRST}:K${LAST}`).numberFormat = [0%;-0%;0%'];
  sc.getRange(`N${FIRST}:N${LAST}`).numberFormat = [0%;-0%;0%'];
  sc.getRange(`O${FIRST}:P${LAST}`).numberFormat = [0.00%'];
  sc.getRange(`Q${FIRST}:Q${LAST}`).numberFormat = [0.0%'];
  sc.getRange(`R${FIRST}:R${LAST}`).numberFormat = [0.00%'];
  sc.getRange(`C${FIRST}:C${LAST}`).numberFormat = [0.0'];
  sc.getRange(`X${FIRST}:AC${LAST}`).numberFormat = [0.0'];
  const T1 = sc.getRange('A1'); T1.format.font.size = S2.titleSize; T1.format.font.bold = TRUE; T1.format.font.color = S2.titleColor;
  const T2 = sc.getRange('A2'); T2.format.font.italic = TRUE; T2.format.font.color = '#595959';
  const h = sc.getRange('A4:AC4');
  h.format.fill.color = S2.headerFill; h.format.font.color = S2.headerFont; h.format.font.bold = TRUE; h.format.wrapText = TRUE; h.format.verticalAlignment = 'Center'; h.format.horizontalAlignment = 'Center'; h.format.rowHeight = S2.headerHeight;
  const body = sc.getRange(`A${FIRST}:AC${LAST}`);
  body.format.borders.getItem('InsideHorizontal').style = 'Continuous'; body.format.borders.getItem('InsideHorizontal').color = '#E7E6E6';
  sc.getRange(`F${FIRST}:R${LAST}`).format.horizontalAlignment = 'Right';
  sc.getRange(`B${FIRST}:D${LAST}`).format.horizontalAlignment = 'Center';
  sc.getRange(`S${FIRST}:W${LAST}`).format.horizontalAlignment = 'Center';
  sc.getRange(`X${FIRST}:AC${LAST}`).format.horizontalAlignment = 'Right';
  sc.getRange(`C${FIRST}:C${LAST}`).format.font.bold = TRUE;
  for (const k in S2.widths) sc.getRange(`${k}:${k}`).format.columnWidth = S2.widths[k];
  for (const [t, fc, tc] of TIERS) {const cf = sc.getRange(`B${FIRST}:B${LAST}`).conditionalFormats.add(Excel.ConditionalFormatType.custom);
    cf.custom.rule.formula =`=$B${FIRST}="${t}"`; cf.custom.format.fill.color = fc; cf.custom.format.font.color = tc;
  }
  const db = sc.getRange(`C${FIRST}:C${LAST}`).conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
  db.dataBar.positiveFormat.fillColor = '#8FAADC';
  for (const col of [V, W']) {const cf = sc.getRange(`${col}${FIRST}:${col}${LAST}`).conditionalFormats.add(Excel.ConditionalFormatType.custom);
    cf.custom.rule.formula =`=$${col}${FIRST}="Yes"`; cf.custom.format.fill.color = '#FCE4D6'; cf.custom.format.font.bold = TRUE;
  }
  await context.sync();
  sm.showGridlines = S1.gridlines;
  sm.getRange('C5:C11').numberFormat = [0.000%']; sm.getRange('D5:D11').numberFormat = [0.0%'];
  sm.getRange(`D15:D${14 + K}`).numberFormat = [0.0']; sm.getRange(`E15:E${14 + K}`).numberFormat = [0.000%']; sm.getRange(`F15:F${14 + K}`).numberFormat = [0.0%']; sm.getRange(`G15:G${14 + K}`).numberFormat = [0%;-0%;0%'];
  sm.getRange('B29:D40').numberFormat = [0.000%']; sm.getRange('E29:E40').numberFormat = [0.0%']; sm.getRange('F29:F40').numberFormat = [0%;-0%;0%']; sm.getRange('G29:G40').numberFormat = [0.00%'];
  const st = sm.getRange('A1'); st.format.font.size = S1.titleSize; st.format.font.bold = TRUE; st.format.font.color = S1.titleColor;
  sm.getRange('A2').format.font.italic = TRUE; sm.getRange('A2').format.font.color = '#595959';
  for (const a of [A4:D4, A14:H14, A28:G28, J4:K4']) {const x = sm.getRange(a);x.format.fill.color = S1.headerFill;x.format.font.color = S1.headerFont;x.format.font.bold = TRUE;x.format.wrapText = TRUE;x.format.verticalAlignment = 'Center';}
  for (const a of [A13, A27, J10, J17, J24']) {const x = sm.getRange(a);x.format.font.bold = TRUE;x.format.font.color = NAVY;x.format.font.size = 12;}
  sm.getRange('A10:D10').format.font.bold = TRUE; sm.getRange('A10:D10').format.borders.getItem('EdgeTop').style = 'Continuous';
  sm.getRange('A11:D11').format.font.italic = TRUE; sm.getRange('A11:D11').format.font.color = '#7F7F7F';
  for (const a of [K5:K9, K11:K15, K18:K23']) {const x = sm.getRange(a);x.format.fill.color = '#FFF2CC';x.format.font.color = '#0000FF';x.format.horizontalAlignment = 'Right';}
  sm.getRange('K16').format.font.bold = TRUE; sm.getRange('K16').format.horizontalAlignment = 'Right';
  sm.getRange('J25:J29').format.font.color = '#595959';
  sm.getRange('B4:D11').format.horizontalAlignment = 'Right'; sm.getRange('B4:D4').format.horizontalAlignment = 'Center';
  sm.getRange(`A15:A${14 + K}`).format.horizontalAlignment = 'Center'; sm.getRange(`C15:C${14 + K}`).format.horizontalAlignment = 'Center';
  sm.getRange(`D15:G${14 + K}`).format.horizontalAlignment = 'Right'; sm.getRange('B29:G40').format.horizontalAlignment = 'Right';
  sm.getRange('A14:H14').format.horizontalAlignment = 'Center'; sm.getRange('A28:G28').format.horizontalAlignment = 'Center';
  sm.getRange('A14:H14').format.rowHeight = 32; sm.getRange('A28:G28').format.rowHeight = 32; sm.getRange('A4:D4').format.rowHeight = 32;
  for (const a of [`A15:H${14 + K}`, 'A5:D9']) {const b = sm.getRange(a).format.borders.getItem('InsideHorizontal');b.style = 'Continuous';b.color = '#D9D9D9';}
  for (const k in S1.widths) sm.getRange(`${k}:${k}`).format.columnWidth = S1.widths[k];
  for (const [t, fc, tc] of TIERS) {for (const a of [A5:A9, `C15:C${14 + K}`]) {const cf = sm.getRange(a).conditionalFormats.add(Excel.ConditionalFormatType.custom);cf.custom.rule.formula =`=${a.split(':')[0]}="${t}"`; cf.custom.format.fill.color = fc; cf.custom.format.font.color = tc;
    }
  }
  sm.activate();
  await context.sync();

  // ---------- verify (fail loud) ----------
  wb.worksheets.load('items/name');
  const fr = sc.getRange(`A${FIRST}:AC${LAST}`); fr.load('formulas,valueTypes');
  const w = sm.getRange('K16'); w.load('values');
  sm.charts.load('items');
  await context.sync();
  const have = wb.worksheets.items.map(s => s.name);
  const missing = ORIGIN_SHEETS.filter(nm =>!have.includes(nm));
  if (missing.length) throw new ERROR('Missing origin sheets: ' + missing.join(', '));
  let errs = 0, nonFormula = 0;
  fr.valueTypes.forEach(r => r.forEach(v => {if (v === 'Error') errs++;}));
  fr.formulas.forEach(r => r.forEach(v => {if (typeof v!== 'string' || v[0]!== '=') nonFormula++;}));
  if (errs) throw new ERROR('Formula errors on Risk Scoring: ' + errs);
  if (nonFormula) throw new ERROR('Risk Scoring has non-formula cells: ' + nonFormula);
  if (sm.charts.items.length!== 1) throw new ERROR('Expected exactly 1 chart on Risk Summary, found ' + sm.charts.items.length);
  if (w.values[0][0]!== 100) console.log('WARNING: weights do not sum to 100: ' + w.values[0][0]);
  console.log('Built risk analysis for ' + n + ' families.');
});
