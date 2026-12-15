// Batch 1. Extra task fields, all checked by verify.py:
//   check   formula that recomputes a numeric answer found with a PivotTable
//   rule    { rows } worksheet rows where the rule formula (written for row 2) is TRUE
//   choices + correct   multiple choice; abs: true means $ signs matter
const ORDERS = { caption: 'Orders', head: ['Date','Rep','Region','Category','Amount','Status'], rows: [
  ['2026-01-05','Emma','North','Electronics',1500,'Paid'],['2026-01-12','Liam','South','Clothing',850,'Unpaid'],
  ['2026-01-18','Sofia','North','Electronics',2200,'Paid'],['2026-02-03','Emma','North','Clothing',1200,'Paid'],
  ['2026-02-10','Noah','East','Electronics',980,'Unpaid'],['2026-02-15','Liam','South','Electronics',3100,'Paid'],
  ['2026-03-01','Sofia','North','Electronics',1850,'Paid'],['2026-03-08','Noah','East','Clothing',720,'Paid'],
  ['2026-03-20','Emma','North','Electronics',2600,'Unpaid'],['2026-03-25','Liam','South','Clothing',1400,'Paid']]};

export const SHORTCUTS = {
  slug: 'keyboard-shortcuts', zh: 'P1-01',
  title: 'Excel keyboard shortcuts for Windows and Mac',
  h1: 'The Excel keyboard shortcuts worth learning first',
  desc: 'A short list of Excel shortcuts for moving, selecting, editing and filling cells on Windows and Mac, with a 10-minute drill and a quick quiz.',
  tldr: 'Learn the keys for moving, selecting and filling first. You will use them in almost every workbook.',
  intro: 'Nobody needs a hundred shortcuts. The ones below cover the actions you repeat all day. Pick three, use them for a week, then add three more.',
  choose: { h: 'Shortcuts to learn first', head: ['Action','Windows','Mac'], rows: [
    ['Save','Ctrl + S','⌘ + S'],['Undo','Ctrl + Z','⌘ + Z'],['Redo','Ctrl + Y','⌘ + Y or ⌘ + Shift + Z'],
    ['Find','Ctrl + F','⌘ + F'],['Jump to the edge of the data','Ctrl + arrow key','⌘ + arrow key'],
    ['Select to the edge of the data','Ctrl + Shift + arrow key','⌘ + Shift + arrow key'],
    ['Select the whole column','Ctrl + Space','Control + Space'],['Select the whole row','Shift + Space','Shift + Space'],
    ['Insert cells, rows or columns','Ctrl + Shift + =','Control + Shift + ='],['Delete cells, rows or columns','Ctrl + −','⌘ + − or Control + −'],
    ['Edit the active cell','F2','F2 (Fn + F2 on many laptops)'],['Fill down','Ctrl + D','⌘ + D or Control + D'],
    ['Format cells','Ctrl + 1','⌘ + 1 or Control + 1'],
  ]},
  sections: [{ id: 'drill', h: 'A 10-minute drill', html: `<p>Use a blank practice sheet: put a header in A1 and at least 20 names in A2 downward, with no gaps or other data. Try to keep your hands off the mouse.</p><ol>
<li>Click the first cell, then jump to the bottom of the list and back to the top.</li>
<li>Select the whole first column of data with Shift and the jump shortcut.</li>
<li>Click A2, press Shift + Space to select row 2, then insert a new row above it.</li>
<li>In the new A2, type a unique practice name and press Enter. Select A2 again, press F2, change one letter and press Enter.</li>
<li>In B2, type <code>=A2</code>. Select B2 down to the row beside the last name, then fill down. Each result should match the name on its left.</li>
<li>Use Find to locate the name you edited in A2. Then select only row 2 and use the delete shortcut to remove the test row.</li></ol>` }],
  points: { h: 'When a shortcut doesn’t work', items: [
    ['F2 changes the brightness instead of editing the cell','<p>Many laptops use the top row for brightness and volume. Hold <kbd>Fn</kbd> while you press <kbd>F2</kbd>, or change the function-key setting in your system settings.</p>'],
    ['The arrow keys scroll the sheet','<p>Scroll Lock is probably on. Press <kbd>Scroll Lock</kbd> on a Windows keyboard, or turn it off in the On-Screen Keyboard if your laptop doesn’t have the key. On a Mac, Microsoft lists <kbd>Shift</kbd> + <kbd>F14</kbd> as the toggle. A MacBook keyboard has no F14, so you may need an external keyboard.</p>'],
    ['The shortcut opens something else','<p>On a Mac, the system or another app may already use the same keys. <kbd>Control</kbd> + <kbd>Space</kbd>, for example, can switch the keyboard language. Change the conflicting shortcut in System Settings, under Keyboard.</p>'],
  ]},
  compat: 'These are the shortcuts Microsoft lists for a US keyboard layout. Other layouts and Excel for the web can differ.',
  practiceIntro: 'Choose the shortcut you would use. Each option shows Windows first, then Mac.',
  tasks: [
    { q:'You are in the first cell of a column with 5,000 filled cells and nothing blank below it. You need the last one.', choices:['Ctrl + ↓  /  ⌘ + ↓','Shift + ↓','Ctrl + D  /  ⌘ + D'], correct:0, hint:'You want to jump, not select or fill.', why:'Ctrl or ⌘ with an arrow key jumps to the edge of the current block of data.' },
    { q:'A1:A20 contains names except for a blank in A10. You start in A1 and press Ctrl + ↓ (⌘ + ↓ on a Mac). Where do you land?', choices:['On the last row of the list','On the last filled cell before the gap','On the last row of the worksheet'], correct:1, hint:'The shortcut stops at an edge.', why:'A blank cell counts as the edge of the data. Press the shortcut again to cross the gap.' },
    { q:'You want to select the entire row of the active cell.', choices:['Ctrl + Space  /  Control + Space','Shift + Space','Ctrl + Shift + Space'], correct:1, hint:'Ctrl and Shift do different things with the space bar.', why:'Shift + Space selects the row. Ctrl + Space (Control on a Mac) selects the column.' },
    { q:'You want to fix one letter in a cell without retyping the rest.', choices:['F2','Delete','Ctrl + 1  /  ⌘ + 1'], correct:0, hint:'You need to get inside the cell.', why:'F2 puts the cursor at the end of the cell’s contents.' },
    { q:'You selected a formula and 50 empty cells below it. How do you copy the formula into them?', choices:['Ctrl + F  /  ⌘ + F','Ctrl + D  /  ⌘ + D','Ctrl + Z  /  ⌘ + Z'], correct:1, hint:'D is for down.', why:'Fill Down copies the top cell of the selection into the cells below.' },
    { q:'You selected a whole row and want a new one above it.', choices:['Ctrl + −  /  ⌘ + −','Ctrl + Shift + =  /  Control + Shift + =','Ctrl + Y  /  ⌘ + Y'], correct:1, hint:'Think of the plus sign on the = key.', why:'With a full row selected, Excel inserts a row without asking what to insert.' },
  ],
  goals: ['Jump to the edge of a list and back','Select a whole row and a whole column','Insert and delete a row from the keyboard','Edit a cell with F2'],
};

export const COUNTIF = {
  slug: 'countif-sumif-averageif', zh: 'P2-01',
  title: 'COUNTIF, SUMIFS and AVERAGEIFS in Excel',
  h1: 'Count, add and average by condition: COUNTIF, SUMIF and AVERAGEIF',
  desc: 'Choose between COUNTIF, SUMIF and AVERAGEIF and their IFS versions, get the argument order right, and practice on 10 sample orders.',
  tldr: 'Decide whether you need a count, a total or an average. Then count your conditions: one means the IF version, two or more means the IFS version (IFS also works with one).',
  intro: 'These six functions follow one pattern. Answer two questions and you will know which one to use.',
  choose: { h: 'Pick the function in two steps', head: ['The question','One condition','Two or more conditions'], rows: [
    ['How many orders are from the North?','COUNTIF','COUNTIFS'],['What is the total for Electronics?','SUMIF','SUMIFS'],['What is the average order in the North?','AVERAGEIF','AVERAGEIFS']]},
  code: { h: 'The syntax', text: `# C = region, D = category, E = amount, F = status

# One condition: the range you test comes first
=COUNTIF(C:C,"North")
=SUMIF(D:D,"Electronics",E:E)
=AVERAGEIF(C:C,"North",E:E)

# Several conditions: SUMIFS and AVERAGEIFS start with the range you calculate.
# COUNTIFS starts with a range to test.
=COUNTIFS(C:C,"North",E:E,">=1500")
=SUMIFS(E:E,D:D,"Electronics",F:F,"Paid")
=AVERAGEIFS(E:E,C:C,"North",D:D,"Electronics")` },
  sections: [
    { id: 'conditions', h: 'Conditions beyond “equals”', code: `=COUNTIF(B:B,"S*")             # starts with S
=COUNTIF(D:D,"*phone*")        # contains phone
=COUNTIF(F2:F11,"<>Paid")      # anything except Paid
=COUNTIF(E:E,">="&H2)          # the cut-off is in cell H2
=SUMIFS(E:E,A:A,">="&DATE(2026,2,1),A:A,"<"&DATE(2026,3,1))   # February only`, html: '<p>An asterisk stands for any number of characters and a question mark stands for one. Put comparison signs in quotation marks. If the cut-off lives in a cell, join the two with <code>&amp;</code>.</p>' },
    { id: 'or', h: 'What about “or”?', code: `# North or South
=SUMIF(C:C,"North",E:E)+SUMIF(C:C,"South",E:E)`, html: '<p>In the IFS versions, every condition must be true. For “or”, add separate counts or totals together. This only works if no row can match both conditions; otherwise you count that row twice. Don’t add two averages: add the totals, then divide by the added counts.</p>' },
  ],
  points: { h: 'Three things that go wrong', items: [
    ['Mixing up the argument order','<p><code>SUMIF</code> puts the range to add at the end. <code>SUMIFS</code> puts it at the start. The same goes for <code>AVERAGEIF</code> and <code>AVERAGEIFS</code>. If you always use the IFS versions, even for one condition, you only have one order to remember.</p>'],
    ['Ranges of different sizes','<p>In the IFS versions, every range needs the same number of rows and columns. <code>E2:E100</code> with <code>C2:C99</code> returns <code>#VALUE!</code>.</p>'],
    ['Text that only looks the same','<p>“Paid” with a space at the end doesn’t match “Paid”, although “PAID” does, because these functions ignore upper and lower case. If a total looks too low, filter the column and look for near-duplicates in the list of values.</p>'],
  ]},
  compat: 'All six functions work in every current version of Excel and in Google Sheets.',
  data: ORDERS,
  tasks: [
    { q:'How many orders came from the North region?', hint:'One condition, and you are counting.', a:['=COUNTIF(C2:C11,"North")','=COUNTIFS(C2:C11,"North")','=COUNTIF(C:C,"North")'], result:5, why:'COUNTIF(range, condition) counts the cells that match.' },
    { q:'What is the total amount for Electronics?', hint:'SUMIF(range to test, condition, range to add)', a:['=SUMIF(D2:D11,"Electronics",E2:E11)','=SUMIFS(E2:E11,D2:D11,"Electronics")','=SUMIF(D:D,"Electronics",E:E)','=SUMIFS(E:E,D:D,"Electronics")'], result:12230, why:'Excel tests column D and adds the matching amounts from column E.' },
    { q:'What is the total for Electronics orders that are Paid?', hint:'Two conditions, so the range to add comes first.', a:['=SUMIFS(E2:E11,D2:D11,"Electronics",F2:F11,"Paid")','=SUMIFS(E2:E11,F2:F11,"Paid",D2:D11,"Electronics")','=SUMIFS(E:E,D:D,"Electronics",F:F,"Paid")'], result:8650, why:'A row has to pass both tests before its amount is added.' },
    { q:'What is the average amount for Electronics orders in the North?', hint:'Same order of arguments as SUMIFS.', a:['=AVERAGEIFS(E2:E11,C2:C11,"North",D2:D11,"Electronics")','=AVERAGEIFS(E2:E11,D2:D11,"Electronics",C2:C11,"North")','=AVERAGEIFS(E:E,C:C,"North",D:D,"Electronics")'], result:2037.5, why:'Four orders match: 1,500, 2,200, 1,850 and 2,600.' },
    { q:'How many orders are 2000 or more?', hint:'The comparison goes inside the quotation marks.', a:['=COUNTIF(E2:E11,">=2000")','=COUNTIFS(E2:E11,">=2000")','=COUNTIF(E:E,">=2000")'], result:3, why:'Conditions can use >, <, >=, <= and <>.' },
    { q:'What is the total amount still Unpaid?', hint:'Test column F, add column E.', a:['=SUMIF(F2:F11,"Unpaid",E2:E11)','=SUMIFS(E2:E11,F2:F11,"Unpaid")','=SUMIF(F:F,"Unpaid",E:E)'], result:4430, why:'The test column can be to the right of the column you add.' },
    { q:'How many North orders are 1500 or more?', hint:'Write each condition as a pair: range, then test.', a:['=COUNTIFS(C2:C11,"North",E2:E11,">=1500")','=COUNTIFS(E2:E11,">=1500",C2:C11,"North")','=COUNTIFS(C:C,"North",E:E,">=1500")'], result:4, why:'The North order for 1,200 fails the second test.' },
    { q:'What is the total for North and South together?', hint:'One row can’t be in both regions, so add two results.', a:['=SUMIF(C2:C11,"North",E2:E11)+SUMIF(C2:C11,"South",E2:E11)','=SUMIF(C2:C11,"South",E2:E11)+SUMIF(C2:C11,"North",E2:E11)','=SUMIFS(E2:E11,C2:C11,"North")+SUMIFS(E2:E11,C2:C11,"South")','=SUMIFS(E2:E11,C2:C11,"South")+SUMIFS(E2:E11,C2:C11,"North")','=SUMIF(C:C,"North",E:E)+SUMIF(C:C,"South",E:E)'], result:14700, why:'9,350 from the North plus 5,350 from the South.' },
  ],
  goals: ['Choose a function from the wording of a question','Write SUMIF and SUMIFS with the arguments in the right order','Use a comparison such as ">=1500" as a condition','Explain how to handle “or”'],
};

export const PIVOT = {
  slug: 'pivot-table', zh: 'P2-03',
  title: 'How to make a PivotTable in Excel',
  h1: 'PivotTables in Excel: turn a long list into a summary',
  desc: 'Create your first Excel PivotTable, learn what Rows, Columns, Values and Filters do, group dates by month and check your results against 8 questions.',
  tldr: 'A PivotTable groups a long list and calculates a total, count or average for each group. You drag fields into place and write no formulas.',
  intro: 'Suppose you have one row per sale and someone asks for sales by region and month. You could write a page of SUMIFS formulas. A PivotTable gets you there in under a minute, and you can change the question afterward.',
  sections: [
    { id: 'example', h: 'From a list to a summary', html: `<p>Here are five sales as they were recorded.</p><div class="table-scroll"><table><thead><tr><th>Department</th><th>Month</th><th>Sales</th></tr></thead><tbody><tr><td>Electronics</td><td>Jan</td><td>1,200</td></tr><tr><td>Electronics</td><td>Feb</td><td>950</td></tr><tr><td>Appliances</td><td>Jan</td><td>800</td></tr><tr><td>Appliances</td><td>Feb</td><td>1,100</td></tr><tr><td>Electronics</td><td>Jan</td><td>600</td></tr></tbody></table></div><p>With Department in Rows, Month in Columns and Sales in Values, the PivotTable shows this.</p><div class="table-scroll"><table><thead><tr><th>Department</th><th>Jan</th><th>Feb</th></tr></thead><tbody><tr><td>Appliances</td><td>800</td><td>1,100</td></tr><tr><td>Electronics</td><td>1,800</td><td>950</td></tr></tbody></table></div>` },
    { id: 'steps', h: 'Create one in four steps', html: `<ol><li>Check the source list. It needs one header per column, with no blank rows, blank headers or merged cells.</li><li>Click any cell in the list and choose <strong>Insert &gt; Table</strong>. A table grows when you add rows, so the PivotTable can pick them up later.</li><li>Choose <strong>Insert &gt; PivotTable</strong> and select <strong>OK</strong> to put it on a new sheet.</li><li>In the field list, drag a category to Rows and a number to Values.</li></ol>` },
  ],
  choose: { h: 'What the four areas do', head: ['Area','What it does','Good candidates'], rows: [
    ['Rows','Creates one line per group','Region, product, department'],['Columns','Spreads a second grouping across the top','Month, year, status'],
    ['Values','Holds the number to calculate','Amount, quantity'],['Filters','Limits the whole PivotTable','Year, country']]},
  extra: { id: 'next', h: 'Three features to try next', html: `<h3>Group dates by month</h3><p>Put a date field in Rows, right-click one of the dates and choose <strong>Group</strong>. Select Months, and Years too if your data covers more than one year. Some versions of Excel group dates for you when you add the field.</p><h3>Show percentages</h3><p>Right-click a value, choose <strong>Show Values As</strong> and then <strong>% of Column Total</strong>. Excel keeps the summary function, then divides each result by its column total. A percentage number format alone doesn’t do this.</p><h3>Add a slicer</h3><p>Click inside the PivotTable and choose <strong>Insert &gt; Slicer</strong>. A slicer is a set of filter buttons, which is easier for other people to use than a drop-down filter.</p>` },
  points: { h: 'Why the numbers can look wrong', items: [
    ['The source changed but the PivotTable didn’t','<p>In most versions of Excel, a PivotTable doesn’t update by itself the way a formula does. Right-click it and choose <strong>Refresh</strong>.</p>'],
    ['You see a count instead of a total','<p>The column probably contains text or blanks, so Excel chose Count. Clean the column, then right-click a value and choose <strong>Summarize Values By &gt; Sum</strong>.</p>'],
    ['New rows are missing','<p>If the source is a fixed range, rows added below it are left out. Turn the list into a table. Then open <strong>Change Data Source</strong> and check that the source is the table name, not the old fixed range.</p>'],
  ]},
  compat: 'PivotTables and slicers work in all current versions of Excel for Windows and Mac. Excel for the web supports them too, with fewer options. Google Sheets has pivot tables too, but the menus are different.',
  practiceIntro: 'Copy the table into cell A1 of a blank sheet and create a PivotTable from it. Change the layout for each question and type the number you see.',
  data: ORDERS,
  tasks: [
    { q:'What is the total amount for the North region?', hint:'Region in Rows, Amount in Values.', a:['9350'], result:9350, check:'=SUMIF(C2:C11,"North",E2:E11)', why:'Each region gets a row, and Excel adds the amounts inside it.' },
    { q:'What is the grand total?', hint:'Look at the bottom row.', a:['16400'], result:16400, check:'=SUM(E2:E11)', why:'It should match the sum of the source column. This checks the total, not every order, so also compare the row count: errors can cancel each other out.' },
    { q:'How much did the South sell in Electronics?', hint:'Add Category to Columns.', a:['3100'], result:3100, check:'=SUMIFS(E2:E11,C2:C11,"South",D2:D11,"Electronics")', why:'You read it where the South row meets the Electronics column.' },
    { q:'How much is Unpaid in the East?', hint:'Replace Category with Status.', a:['980'], result:980, check:'=SUMIFS(E2:E11,C2:C11,"East",F2:F11,"Unpaid")', why:'Swapping one field answers a new question without rebuilding anything.' },
    { q:'How many orders are Paid?', hint:'Status in Rows, then summarize the values by Count.', a:['7'], result:7, check:'=COUNTIF(F2:F11,"Paid")', why:'Count counts the nonblank entries in the field you chose. Status works here because each order has one status.' },
    { q:'What is the average amount of a Clothing order? Show a decimal place and enter the unrounded amount.', hint:'Category in Rows, then summarize by Average.', a:['1042.5','1042.50'], result:1042.5, check:'=AVERAGEIF(D2:D11,"Clothing",E2:E11)', why:'Four Clothing orders add up to 4,170. If you see 1,043, Excel is rounding the display.' },
    { q:'What is the total for February?', hint:'Put Date in Rows and set Amount back to Sum. Select a date, then group by month. If grouping fails, check for text dates and blanks in the source.', a:['5280'], result:5280, check:'=SUMIFS(E2:E11,A2:A11,">="&DATE(2026,2,1),A2:A11,"<"&DATE(2026,3,1))', why:'Three orders fall in February: 1,200, 980 and 3,100.' },
    { q:'What percentage of the total comes from the North? Round to a whole number.', hint:'Replace Date with Region in Rows and remove any other fields. Show Sum of Amount as % of Column Total, and enter the number without the % sign.', a:['57'], result:57, check:'=ROUND(SUMIF(C2:C11,"North",E2:E11)/SUM(E2:E11)*100,0)', why:'9,350 ÷ 16,400 is about 57%.' },
  ],
  goals: ['Create a PivotTable from a clean list','Explain what each of the four areas does','Group dates by month','Refresh a PivotTable after the source changes'],
};

export const CONDFMT = {
  slug: 'conditional-formatting', zh: 'P2-04',
  title: 'Excel conditional formatting with formulas',
  h1: 'Conditional formatting: highlight the rows that need attention',
  desc: 'Use Excel conditional formatting to highlight whole rows, duplicates, missing values and due dates. Learn where the $ goes, with 8 practice rules.',
  tldr: 'Select the whole area you want to color, write the formula for its first row, and put a $ before the column letter. Lock fixed ranges fully, as in $D$2:$D$9.',
  intro: 'Color helps when it answers a question, such as which orders are late or which values are missing. Decide what the color means first, then choose the rule. Don’t rely on color alone, because some readers can’t tell red from green and many reports are printed in black and white.',
  choose: { h: 'Choose a rule for the job', head: ['You want to','Use','Example'], rows: [
    ['Compare sizes','Data bars','Sales, stock levels'],['See highs and lows at a glance','Color scale','Risk scores, margins by month'],
    ['Show a status','Icon set','Up or down, on track or late'],['Color a row based on one of its cells','A formula','Overdue orders, missing data']]},
  sections: [{ id: 'row', h: 'Highlight a whole row', html: `<ol><li>Click A2 and drag to E9, so that A2 is the active cell and the header is left out.</li><li>Choose <strong>Home &gt; Conditional Formatting &gt; New Rule</strong>, then <strong>Use a formula to determine which cells to format</strong>. On a Mac, choose the Classic style first.</li><li>Type the formula for the first row of the selection: <code>=$E2="Overdue"</code></li><li>Choose a fill color and select <strong>OK</strong>.</li></ol><p>Excel adjusts the formula for every cell in the selection. <code>$E</code> keeps each cell looking at column E, and the plain <code>2</code> lets the row change.</p>` }],
  code: { h: 'Rules you can reuse', text: `# Data in A2:E9, formula written for row 2
=$E2="Overdue"                        # status is Overdue
=$D2>AVERAGE($D$2:$D$9)               # above average
=COUNTIF($A$2:$A$9,$A2)>1             # repeated order number
=AND($C2<>"",$C2-TODAY()<7)           # due today, in the next 6 days, or earlier
=AND(ISNUMBER($C2),WEEKDAY($C2,2)>=6) # a real date on a weekend
=MOD(ROW(),2)=0                       # every other row` },
  points: { h: 'Why a rule colors the wrong cells', items: [
    ['The $ is in the wrong place','<p><code>$E2</code> checks column E of each row. <code>$E$2</code> checks one cell for the entire selection, so either everything is colored or nothing is. <code>E2</code> moves sideways, so column B checks column F.</p>'],
    ['The formula starts on a different row than the selection','<p>Excel reads the formula from the active cell, the one that stays white in the selection. Start dragging at the top-left cell and write the formula for that row. A formula written for row 1 colors the row below the one you meant.</p>'],
    ['Two rules apply to the same cell','<p>Open <strong>Conditional Formatting &gt; Manage Rules</strong>. Rules higher in the list win when they conflict. Move the rule you want to win above the other one. Select <strong>Stop If True</strong> on the higher rule only if you want to skip every rule below it. It isn’t available for data bars, color scales or icon sets.</p>'],
  ]},
  compat: 'Data bars, color scales, icon sets and formula rules all work in Excel for Windows and Mac. Google Sheets supports formula rules and color scales, but not data bars or icon sets as conditional formats.',
  practiceIntro: 'Copy the table into cell A1 of a blank sheet. Each rule applies to A2:E9, so write the formula for row 2. Dollar signs count here.',
  data: { caption: 'Orders to review', head: ['Order','Customer','Due','Amount','Status'], rows: [
    [1001,'Acme','2026-02-10',1200,'Paid'],[1002,'Birch','2026-02-14',850,'Overdue'],[1003,'Cedar','2026-02-20',3100,'Overdue'],[1004,'Dune','2026-03-05',640,'Open'],
    [1005,'Elm','2026-03-12',2400,'Open'],[1006,'Fern','2026-03-15',1900,''],[1002,'Birch','2026-03-18',980,'Open'],[1008,'Grove','2026-03-25',2750,'Paid']]},
  tasks: [
    { q:'Color the whole row when the status is Overdue.', hint:'Lock the column, not the row.', abs:true, a:['=$E2="Overdue"'], rule:[3,4], why:'Every cell in a row checks column E of that row.' },
    { q:'Color the whole row when the amount is more than 2000.', hint:'Same idea, with column D.', abs:true, a:['=$D2>2000'], rule:[4,6,9], why:'A rule formula only has to return TRUE or FALSE. You don’t need IF.' },
    { q:'Color the row when the status is Overdue and the amount is more than 1000.', hint:'Put both tests inside AND.', abs:true, a:['=AND($E2="Overdue",$D2>1000)','=AND($D2>1000,$E2="Overdue")'], rule:[4], why:'The order for 850 is overdue, but it is too small to match.' },
    { q:'Color the row when the status is missing.', hint:'Compare with empty quotation marks, or use ISBLANK.', abs:true, a:['=$E2=""','=ISBLANK($E2)','=LEN($E2)=0'], rule:[7], why:'Both work here. If column E contained a formula that returns "", only the first one would match.' },
    { q:'Shade every row that has an even row number.', hint:'Use MOD with ROW().', abs:true, a:['=MOD(ROW(),2)=0','=ISEVEN(ROW())'], rule:[2,4,6,8], why:'ROW() returns the row number, and MOD returns the remainder after dividing by 2.' },
    { q:'Color the rows whose order number appears more than once.', hint:'Count the current order number in A2:A9, with the range fully locked.', abs:true, a:['=COUNTIF($A$2:$A$9,$A2)>1','=COUNTIF($A$2:$A$9,$A2)>=2'], rule:[3,8], why:'The range stays fixed while $A2 moves down. Order 1002 appears twice.' },
    { q:'Color the rows with an amount above the average of D2:D9.', hint:'The range inside AVERAGE needs dollar signs on both parts.', abs:true, a:['=$D2>AVERAGE($D$2:$D$9)'], rule:[4,6,7,9], why:'The average is 1,727.50. Without the dollar signs, the range would slide down with each row.' },
    { q:'Color the rows that are Open and due before March 10, 2026. Use DATE for the date.', hint:'DATE(year, month, day)', abs:true, a:['=AND($E2="Open",$C2<DATE(2026,3,10))','=AND($C2<DATE(2026,3,10),$E2="Open")'], rule:[5], why:'DATE avoids confusion between day-first and month-first formats.' },
  ],
  goals: ['Choose between a data bar, a color scale and a formula rule','Highlight a whole row with a formula','Explain the difference between $E2 and $E$2','Check the order of rules in Manage Rules'],
};

export const VALIDATION = {
  slug: 'data-validation', zh: 'P3-01',
  title: 'Excel data validation and drop-down lists',
  h1: 'Data validation: drop-down lists and rules that prevent bad data',
  desc: 'Create Excel drop-down lists, limit dates and numbers, write custom validation formulas and find invalid entries, with 8 practice problems.',
  tldr: 'Data validation checks what people type before it goes into the cell. Use a list for fixed options and a formula when one cell depends on another.',
  intro: 'It is easier to stop “Slaes” at the keyboard than to find it at the end of the month. Start with the mistake you want to prevent.',
  choose: { h: 'Match the mistake to a rule', head: ['The mistake','Validation type','Example'], rows: [
    ['Typos and different names for the same thing','List','Department is Sales, Finance or IT'],['Numbers outside a sensible range','Whole number or Decimal','Age 18 to 65 (whole number), or a discount of 0 to 0.3 (decimal)'],
    ['Dates outside a period','Date','Only dates in this quarter'],['Codes that are too long or too short','Text length','Exactly 4 characters'],['Anything that depends on another cell','Custom','End date can’t be before the start date']]},
  sections: [
    { id: 'list', h: 'Create a drop-down list', html: `<ol><li>Type the options in a column on a separate sheet and turn them into a table, so the list can grow later.</li><li>Select the cells that need the drop-down.</li><li>Choose <strong>Data &gt; Data Validation</strong>, then <strong>List</strong> under Allow.</li><li>Click in Source and select only the cells with options, not the table header. After you add an option to the table, check that the drop-down shows it.</li></ol><p>For two or three options that never change, you can type them in Source instead, separated by commas: <code>Yes,No</code></p>` },
    { id: 'messages', h: 'Tell people what went wrong', html: `<p>The Data Validation window has two more tabs. <strong>Input Message</strong> shows a note when someone selects the cell. <strong>Error Alert</strong> controls what happens after an invalid entry.</p><ul><li><strong>Stop</strong> rejects the value.</li><li><strong>Warning</strong> asks whether to keep it.</li><li><strong>Information</strong> shows a message and lets it through.</li></ul><p>Write a message that says what to do, such as “Enter a discount between 0% and 30%.”</p>` },
  ],
  code: { h: 'Custom formulas', text: `# Select the range with its first cell active. Choose Data > Data Validation,
# set Allow to Custom and type one rule in Formula. A new rule replaces the old one.
=D2>=C2                          # end date is not before the start date
=COUNTIF($A$2:$A$100,A2)=1       # no repeated IDs
=LEN(A2)=4                       # exactly 4 characters
=WEEKDAY(C2,2)<=5                # Monday to Friday
=ISNUMBER(E2)                    # numbers only` },
  extra: { id: 'dependent', h: 'A drop-down that depends on another', html: `<p>Say column A holds a department and column B should offer only that department’s teams.</p><ol><li>List the teams for each department in its own range.</li><li>Name each range after its department, for example <code>Sales</code>.</li><li>Select the team cells starting at B2, with B2 active. Choose List and enter <code>=INDIRECT($A2)</code> in Source.</li></ol><p>The range name has to match the text in A2 exactly. Names can’t contain spaces, so a department called “Human Resources” needs a different label. If someone changes the department later, the old team stays until it is replaced.</p>` },
  points: { h: 'What data validation can’t do', items: [
    ['It doesn’t check pasted or filled values','<p>The rule runs when someone types in the cell. Pasting or filling can put an invalid value there, and pasting can replace the rule as well.</p>'],
    ['It doesn’t fix existing data','<p>Values that were already there stay as they are. Choose <strong>Data &gt; Data Validation &gt; Circle Invalid Data</strong> in the desktop app to mark the ones that break the rule.</p>'],
    ['It isn’t security','<p>Anyone who can edit the sheet can remove the rule. If other people will use the file, unlock the input cells and protect the sheet after you set up validation.</p>'],
  ]},
  compat: 'Data validation works in Excel for Windows, Mac and the web. Circle Invalid Data is a desktop feature. Google Sheets has drop-downs and custom formulas under Data > Data validation.',
  practiceIntro: 'Copy the table into cell A1 of a blank sheet. Check that <code>=COUNT(C2:D6)</code> returns 10; if not, convert text dates to real dates. Some rows contain mistakes on purpose. Treat each formula question separately, because a new rule on the same cells replaces the old one. Write each rule for row 2.',
  data: { caption: 'Requests with a few mistakes', head: ['ID','Department','Start','End','Discount'], rows: [
    ['E001','Sales','2026-01-05','2026-01-09',0.1],['E002','Finance','2026-01-12','2026-01-10',0.05],['E003','Slaes','2026-01-15','2026-01-20',0.45],['E002','IT','2026-02-02','2026-02-02',0.2],['E05','Sales','2026-02-14','2026-02-18',0.15]]},
  tasks: [
    { q:'Assume C2:D6 contain real dates. For D2:D6, check only that the end date is the same as or later than the start date.', hint:'Compare D2 with C2.', a:['=D2>=C2','=C2<=D2'], rule:[2,4,5,6], why:'Row 3 ends two days before it starts, so it would be rejected.' },
    { q:'For A2:A6, reject an ID that is already in A2:A6.', hint:'Count the ID in the whole range, with the range locked.', abs:true, a:['=COUNTIF($A$2:$A$6,A2)=1','=COUNTIF($A$2:$A$6,$A2)=1','=COUNTIF(A$2:A$6,A2)=1','=COUNTIF($A$2:$A$6,A2)<2'], rule:[2,4,6], why:'E002 appears twice. The dollar signs keep the range in place for every cell.' },
    { q:'For A2:A6, allow only IDs with exactly 4 characters.', hint:'LEN returns the number of characters.', a:['=LEN(A2)=4'], rule:[2,3,4,5], why:'E05 has three characters. The built-in Text length type can do this as well.' },
    { q:'For A2:A6, allow only IDs that start with “E” (upper or lower case) and have exactly 4 characters.', hint:'Combine LEFT and LEN inside AND.', a:['=AND(LEFT(A2,1)="E",LEN(A2)=4)','=AND(LEN(A2)=4,LEFT(A2,1)="E")','=AND(LEFT(A2)="E",LEN(A2)=4)','=AND(LEN(A2)=4,LEFT(A2)="E")'], rule:[2,3,4,5], why:'Custom rules let you combine checks that the built-in types handle one at a time.' },
    { q:'For C2:C6, allow only start dates from Monday to Friday.', hint:'WEEKDAY(date, 2) returns 1 for Monday and 7 for Sunday.', a:['=WEEKDAY(C2,2)<=5','=WEEKDAY(C2,2)<6'], rule:[2,3,4,5], why:'February 14, 2026 is a Saturday, so row 6 would be rejected.' },
    { q:'For E2:E6, allow only discounts from 0 to 30%.', hint:'You could use the Decimal type. Here, write it with AND.', a:['=AND(E2>=0,E2<=30%)','=AND(E2>=0,E2<=0.3)','=AND(E2<=30%,E2>=0)','=AND(E2<=0.3,E2>=0)','=AND(ISNUMBER(E2),E2>=0,E2<=30%)'], rule:[2,3,5,6], why:'Excel stores 30% as 0.3, so both ways of writing it work.' },
    { q:'A column has a drop-down list. Someone pastes “Slaes” into it from another workbook. What happens?', choices:['Excel rejects it and shows the error alert','The value goes in without a warning','Excel corrects it to “Sales”'], correct:1, hint:'When does the rule run?', why:'Validation checks typed entries. After a paste, check that the rule is still on the cells, restore it if needed, then use Circle Invalid Data.' },
    { q:'Which error alert style prevents an invalid entry?', choices:['Stop','Warning','Information'], correct:0, hint:'The other two let people continue.', why:'Warning and Information show a message, but people can still keep the value.' },
  ],
  goals: ['Create a drop-down list from a range','Write a custom rule that compares two cells','Choose between Stop, Warning and Information','Find existing values that break a rule'],
};
