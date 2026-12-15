// Batch 2. Extra fields: names = first column of the expected array result; shown = text to show for the result;
// data.table / data.names let verify.py expand structured references and named ranges.
export const TEXTDATE = {
  slug: 'clean-text-and-dates', zh: 'P3-02',
  title: 'Clean text and dates in Excel',
  h1: 'Clean up text and dates from another system',
  desc: 'Remove extra spaces, split codes and email addresses, and turn text into real Excel dates with TRIM, MID, FIND, DATE and TEXT. Includes 10 practice problems.',
  tldr: 'Clean the text first, split it second, and turn dates into real dates last. Use TEXT only for display.',
  intro: 'Exported data often looks fine and still breaks your formulas. The cause is usually an extra space, an invisible character or a date that is stored as text.',
  choose: { h: 'Work in this order', head: ['Step','What it fixes','Functions'], rows: [
    ['1. Clean','Extra spaces and invisible characters','TRIM, CLEAN, SUBSTITUTE'],['2. Split','Several pieces of information in one cell','LEFT, MID, RIGHT, FIND'],
    ['3. Convert','Dates stored as text','DATE, DATEVALUE'],['4. Display','How a value looks in the report','TEXT, or a number format']]},
  code: { h: 'Formulas to keep nearby', text: `# Clean: turn non-breaking spaces into normal ones, then tidy up
=TRIM(CLEAN(SUBSTITUTE(A2,UNICHAR(160)," ")))

# Split an email address
=LEFT(A2,FIND("@",A2)-1)
=MID(A2,FIND("@",A2)+1,LEN(A2))

# Turn A2026031101 into a real date
=DATE(MID(A2,2,4),MID(A2,6,2),MID(A2,8,2))

# Work with dates
=B2-A2                         # days between two dates
=DATEDIF(A2,B2,"M")            # complete months
=WORKDAY(A2,10)                # 10 working days later
=EOMONTH(A2,0)                 # last day of the month` },
  sections: [{ id: 'real', h: 'Is it a real date?', html: '<p>Excel stores a real date as a number, so <code>=ISNUMBER(A2)</code> returns TRUE for a date and FALSE for text that only looks like one. Alignment is only a clue: in a cell with no alignment set, numbers (and dates) sit on the right and text sits on the left. A number could also be an amount, so check that it falls in the date range you expect.</p><p><code>DATEVALUE</code> converts text to a date, but it reads the text with your computer’s regional settings. “03/04/2026” is March 4 on one computer and April 3 on another. If you know where the year, month and day are, <code>DATE</code> is safer. It doesn’t check that the date exists, though: February 30 rolls over into March, so compare the result with the original text.</p>' }],
  points: { h: 'Three things that catch people out', items: [
    ['TRIM leaves a space behind','<p>Text copied from a web page often contains a non-breaking space, which is character 160. <code>TRIM</code> only handles the normal space, so replace character 160 first. Replace it with a space, not with nothing, or “Emma Reed” becomes “EmmaReed”.</p>'],
    ['TEXT returns text','<p><code>=TEXT(A2,"yyyy-mm")</code> looks like a date, but you can’t add days to it or put it on a date axis. Keep the real date in its own column, or change the number format and leave the value alone.</p>'],
    ['DATEDIF doesn’t appear in the suggestions','<p>Excel keeps <code>DATEDIF</code> for compatibility with old workbooks, so you have to type the name in full. <code>"Y"</code>, <code>"M"</code> and <code>"D"</code> are the units to use. Microsoft warns that <code>"MD"</code> can return a wrong number.</p>'],
  ]},
  compat: 'Every function used on this page works in Excel 2016 and later and in Google Sheets. In Excel 2024 and Microsoft 365, TEXTSPLIT can replace some of the LEFT and MID formulas.',
  practiceIntro: 'Paste the table into A1 of a blank sheet. Check that =COUNT(D2:F2) returns 3. If the dates are text, retype E2 and F2 as real dates (1/15/2026 and 3/31/2026 with U.S. settings). Then try each formula, or type your answer below.',
  data: { caption: 'Exported orders', head: ['Name','Order ID','Email','Amount','Start','End'], rows: [
    ['  Emma   Reed ','A2026031101','emma@example.com',1234.5,'2026-01-15','2026-03-31'],['Liam Stone','A2026040207','liam.stone@example.org',980,'2025-11-03','2026-02-14'],[' Maya  Ortiz','A2026052213','maya@example.net',15250,'2026-02-09','2026-05-30']]},
  tasks: [
    { q:'Remove the extra spaces from the name in A2.', hint:'One function does it. These are normal spaces.', a:['=TRIM(A2)','=TRIM(CLEAN(A2))','=TRIM(CLEAN(SUBSTITUTE(A2,UNICHAR(160)," ")))','=CLEAN(TRIM(A2))'], result:'Emma Reed', why:'TRIM removes spaces at both ends and leaves one between words.' },
    { q:'The order ID in B2 holds a year in characters 2 to 5. Extract it.', hint:'MID(text, start, number of characters)', a:['=MID(B2,2,4)'], result:'2026', why:'MID counts from 1, and the result is text.' },
    { q:'Turn the order ID in B2 into a real date. The ID is a letter, then year, month, day and a two-digit counter.', hint:'Use MID three times inside DATE.', a:['=DATE(MID(B2,2,4),MID(B2,6,2),MID(B2,8,2))','=DATE(VALUE(MID(B2,2,4)),VALUE(MID(B2,6,2)),VALUE(MID(B2,8,2)))'], result:46092, shown:'March 11, 2026', why:'DATE accepts the pieces and returns a real date. If you see 46092, apply a date format.' },
    { q:'Extract the part of the email in C2 before the @.', hint:'Find the position of @, then go one step back.', a:['=LEFT(C2,FIND("@",C2)-1)','=LEFT(C2,SEARCH("@",C2)-1)'], result:'emma', why:'FIND returns 5, so LEFT takes the first 4 characters.' },
    { q:'Extract the domain from the email in C2.', hint:'Start one character after the @.', a:['=MID(C2,FIND("@",C2)+1,100)','=MID(C2,FIND("@",C2)+1,LEN(C2))','=RIGHT(C2,LEN(C2)-FIND("@",C2))','=RIGHT(C2,LEN(C2)-SEARCH("@",C2))'], result:'example.com', why:'MID stops at the end of the text. The formulas use a length of 100 or LEN(C2), so a longer domain isn’t cut off.' },
    { q:'Show the amount in D2 as text with a thousands separator and two decimals.', hint:'The format code is "#,##0.00".', a:['=TEXT(D2,"#,##0.00")'], result:'1,234.50', why:'Use this inside a sentence or label. For calculations, keep D2.' },
    { q:'How many days are there from E2 to F2?', hint:'Dates are numbers, so you can subtract them.', a:['=F2-E2','=DATEDIF(E2,F2,"D")','=DAYS(F2,E2)'], result:75, why:'Subtract the earlier date from the later one.' },
    { q:'How many complete months are there from E2 to F2?', hint:'DATEDIF with the unit for months.', a:['=DATEDIF(E2,F2,"M")'], result:2, why:'January 15 to March 15 is two complete months. The remaining 16 days don’t count.' },
    { q:'Which date is 10 working days after E2?', hint:'WORKDAY skips weekends.', a:['=WORKDAY(E2,10)'], result:46051, shown:'January 29, 2026', why:'Add a list of holidays as the third argument if you want to skip those too.' },
    { q:'What is the last day of the month in E2?', hint:'EOMONTH(date, months to move)', a:['=EOMONTH(E2,0)','=DATE(YEAR(E2),MONTH(E2)+1,0)'], result:46053, shown:'January 31, 2026', why:'Zero means the same month. Use 1 for the next month and -1 for the previous one.' },
  ],
  goals: ['Clean a name that contains extra spaces','Split an email address at the @','Turn a code into a real date','Explain why TEXT is for display only'],
};

const CHART = `<figure class="en-figure"><svg viewBox="0 0 560 190" role="img" aria-labelledby="chart-t chart-d"><title id="chart-t">More than half of sales came from the North</title><desc id="chart-d">Bar chart. North 9,350, South 5,350, East 1,700.</desc><text x="0" y="22" class="t">More than half of sales came from the North</text>
<g><text x="0" y="70">North</text><rect x="70" y="50" width="400" height="30" class="hi"/><text x="480" y="71">9,350</text></g><g><text x="0" y="115">South</text><rect x="70" y="95" width="229" height="30"/><text x="309" y="116">5,350</text></g><g><text x="0" y="160">East</text><rect x="70" y="140" width="73" height="30"/><text x="153" y="161">1,700</text></g></svg><figcaption>The title states the point, one bar is highlighted, and labels on the bars replace the axis.</figcaption></figure>`;

export const CHARTS = {
  slug: 'choose-a-chart', zh: 'P3-03',
  title: 'How to choose the right chart in Excel',
  h1: 'Excel charts: choose the right type and make the point clear',
  desc: 'Decide between bar, line, pie, scatter and combo charts in Excel, remove clutter, and write a title that states the point. Includes an 8-question quiz.',
  tldr: 'Start with the question. Bars compare, lines show change over time, scatter charts show relationships, and the title should state the answer.',
  intro: 'A chart has one job: to help someone see something faster than they would in a table. If you can’t say what that is in one sentence, keep the table.',
  choose: { h: 'Match the question to the chart', head: ['The question','Chart','Example'], rows: [
    ['Which one is bigger?','Column or bar','Sales by region'],['How did it change over time?','Line','Monthly revenue'],['What share does each part have?','Pie, with five slices or fewer','Budget by category'],
    ['Are two numbers related?','Scatter','Ad spend and sales'],['How do two measures with different units compare?','Combo, with a secondary axis','Revenue and growth rate'],['What is the trend in each row of a table?','Sparkline','Last 6 months per product']]},
  sections: [
    { id: 'default', h: 'Improve the default chart', html: `${CHART}<ol><li>Select the data with its headers and choose a chart from the <strong>Insert</strong> tab.</li><li>Replace the title with the conclusion. “More than half of sales came from the North” says more than “Sales by region”.</li><li>Sort bar charts from largest to smallest, unless the categories have a natural order.</li><li>Delete what nobody needs, such as a legend for one series, heavy gridlines and 3-D effects.</li><li>Use one strong color for the point you are making and a quiet color for the rest.</li><li>Label only the values people will talk about.</li></ol>` },
    { id: 'sparklines', h: 'Add a trend to a table with sparklines', html: '<p>A sparkline is a tiny chart inside a cell. Select the empty cells next to your data, choose <strong>Insert &gt; Sparklines</strong>, pick Line or Column, and select the data range. Each row gets its own small trend.</p>' },
    { id: 'update', h: 'Keep the chart up to date', html: '<p>Turn the source data into a table before you create the chart. When you add a row for the new month, the chart includes it.</p>' },
  ],
  points: { h: 'Charts that mislead', items: [
    ['A bar chart that doesn’t start at zero','<p>People compare the length of the bars. If the axis starts at 90, a value of 100 looks twice as big as 95. Start bar charts at zero. Line charts can use a narrower range if you make it clear.</p>'],
    ['A pie chart with ten slices','<p>It is hard to compare angles. Group the small slices as “Other”, or use a sorted bar chart.</p>'],
    ['A line between categories','<p>A line suggests that one point leads to the next. That works for months, but not for regions or products.</p>'],
  ]},
  compat: 'All of these chart types are available in Excel for Windows and Mac and in Google Sheets. In Google Sheets, small in-cell charts use the SPARKLINE function.',
  practiceIntro: 'Choose the best option for each situation.',
  tasks: [
    { q:'You want to show monthly revenue for the past two years.', choices:['Pie chart','Line chart','Scatter chart'], correct:1, hint:'The months follow each other.', why:'A line shows direction and turning points over time.' },
    { q:'You want to compare sales for 12 products with long names.', choices:['Horizontal bar chart','Column chart','Pie chart'], correct:0, hint:'Think about where the names go.', why:'Horizontal bars leave room for long labels, and sorting them makes the ranking obvious.' },
    { q:'You want to know whether higher ad spend goes with higher sales.', choices:['Line chart','Combo chart','Scatter chart'], correct:2, hint:'You have two numbers for each observation.', why:'A scatter chart shows a pattern if there is one. It doesn’t prove that one number causes the other.' },
    { q:'You want revenue in dollars and growth in percent in the same chart.', choices:['Combo chart with a secondary axis','Stacked column chart','Two pie charts'], correct:0, hint:'The units are different.', why:'Revenue is in the thousands and growth is a small percentage, so on one axis the growth line would look almost flat.' },
    { q:'Complaints were 86 in March and 43 in April, after an update in March. Which title is best for the chart?', choices:['Complaints','Monthly complaints, January to June','Complaints fell by half after the March update'], correct:2, hint:'Which one tells you something?', why:'A title with the conclusion tells people what to look for.' },
    { q:'A bar chart’s value axis starts at 80 instead of 0. What is the problem?', choices:['The differences look larger than they are','The bars are sorted incorrectly','Excel can’t print it'], correct:0, hint:'People compare lengths.', why:'Cutting off the axis changes the ratio between the bars.' },
    { q:'A pie chart has nine slices. What is the best replacement?', choices:['A 3-D pie chart','A sorted bar chart','A line chart'], correct:1, hint:'You still need to compare sizes.', why:'Lengths are easier to compare than angles.' },
    { q:'You add a row of sales data each month and want the chart to include it automatically. What should you do first?', choices:['Turn the data into a table','Copy the chart each month','Add 100 blank rows to the chart range'], correct:0, hint:'What grows when you add a row?', why:'A chart based on a table column grows with the table.' },
  ],
  goals: ['Choose a chart from a question','Write a title that states the conclusion','Remove three things from a default chart','Add a sparkline to a table'],
};

export const TABLES = {
  slug: 'tables-and-named-ranges', zh: 'P3-04',
  title: 'Excel tables, structured references and named ranges',
  h1: 'Tables and named ranges: formulas you can still read next year',
  desc: 'Turn a range into an Excel table, write structured references such as Sales[Amount], and name fixed values such as TaxRate. Includes 8 practice problems.',
  tldr: 'Use a table for lists that grow and a named range for single values such as a tax rate. Your formulas will update themselves and be easier to read.',
  intro: 'Compare =SUMIFS(C2:C500,B2:B500,"Electronics") with =SUMIFS(Sales[Amount],Sales[Department],"Electronics"). Both give the same answer. The second one still makes sense after six months, and it doesn’t stop at row 500.',
  choose: { h: 'Table or named range?', head: ['What you have','Use','Why'], rows: [
    ['Orders, customers or any list that grows','Table','New rows are included automatically'],['A tax rate, exchange rate or target','Named range','You change it in one place'],
    ['The options for a drop-down list','Table','The list can grow'],['A formula full of sheet names and cell addresses','Both','Names explain what each part is']]},
  sections: [
    { id: 'table', h: 'Create and name a table', html: '<ol><li>Click any cell in the list and choose <strong>Insert &gt; Table</strong>. On Windows you can press Ctrl + T.</li><li>Confirm that the table has headers and select <strong>OK</strong>.</li><li>Open the table tab that appears in the ribbon and replace the name Table1 with something useful, such as <code>Sales</code>.</li></ol><p>From now on, new rows below the table become part of it, and a formula you enter in one row fills the whole column.</p>' },
    { id: 'name', h: 'Name a cell or range', html: '<ol><li>Select the cell that holds the value.</li><li>Click the Name Box to the left of the formula bar.</li><li>Type a name such as <code>TaxRate</code> and press Enter.</li></ol><p>A name must start with a letter, an underscore or a backslash, and it can’t contain spaces or look like a cell address, such as TAX1. To change or delete names later, open the <strong>Formulas</strong> tab and choose <strong>Name Manager</strong> (on a Mac, look in the Defined Names group of the Formulas tab; older versions use Define Name).</p>' },
  ],
  code: { h: 'How structured references work', text: `=SUM(Sales[Amount])                                    # the data cells in the column
=SUMIFS(Sales[Amount],Sales[Department],"Electronics")  # works like a range
=[@Amount]*TaxRate                                     # this row, times a named value
=COUNTA(Sales[Rep])                                    # entries in a column` },
  points: { h: 'Things to know before you rely on tables', items: [
    ['The @ means “this row”','<p>Inside the table, <code>[@Amount]</code> is the amount on the same row. <code>Sales[Amount]</code> refers to the data cells in that column, without the header or totals row. If every row shows the same total, your formula probably uses the whole column where it needs <code>[@Amount]</code>.</p>'],
    ['Renaming is safe, deleting isn’t','<p>If you rename a column, Excel updates the formulas that use it. If you delete the column, those formulas show <code>#REF!</code>.</p>'],
    ['Formulas that spill don’t work inside a table','<p>Functions such as <code>FILTER</code> and <code>UNIQUE</code> return several cells. Put them outside the table and leave an empty column in between.</p>'],
  ]},
  compat: 'Tables and named ranges work in every current version of Excel. XLOOKUP, used in one practice question, needs Excel 2021 or later, or Microsoft 365. Google Sheets has both features too, but it creates and names them from different menus.',
  practiceIntro: 'Copy the table into cell A1 of a blank sheet, turn it into a table and name it Sales. Then put 8% in cell G1 and name that cell TaxRate. For questions 3 and 4, add two new columns, Margin and Tax, inside the table (E and F) and enter those formulas in E2 and F2. Try the other formulas outside the table.',
  data: { caption: 'Sales', table: 'Sales', names: { TaxRate: 0.08 }, head: ['Rep','Department','Amount','Cost'], rows: [
    ['Emma','Electronics',1200,800],['Liam','Appliances',950,600],['Sofia','Electronics',2100,1500],['Noah','Furniture',640,400],['Maya','Appliances',1780,1100],['Owen','Electronics',860,520]]},
  tasks: [
    { q:'Add up the Amount column with a structured reference.', hint:'The table name goes first, then the column in square brackets.', a:['=SUM(Sales[Amount])'], result:7530, why:'The total keeps working when you add rows.' },
    { q:'Find the total amount for Electronics with SUMIFS.', hint:'Use Sales[...] wherever you would select a range.', a:['=SUMIFS(Sales[Amount],Sales[Department],"Electronics")'], result:4160, why:'The formula says what it adds and what it tests.' },
    { q:'In a new column, calculate the margin (Amount minus Cost) for the current row. Show the formula for Emma’s row.', hint:'Use @ for “this row”.', a:['=[@Amount]-[@Cost]','=Sales[@Amount]-Sales[@Cost]','=C2-D2'], result:400, why:'Enter it once and Excel fills the column.' },
    { q:'Calculate the tax for the current row, using the named value. Show the formula for Emma’s row.', hint:'Multiply this row’s amount by the name.', a:['=[@Amount]*TaxRate','=TaxRate*[@Amount]','=Sales[@Amount]*TaxRate','=C2*TaxRate','=TaxRate*C2','=TaxRate*Sales[@Amount]'], result:96, why:'When the rate changes, you edit one cell.' },
    { q:'Count the orders from Appliances.', hint:'COUNTIF with a table column.', a:['=COUNTIF(Sales[Department],"Appliances")','=COUNTIFS(Sales[Department],"Appliances")','=COUNTIF(B2:B7,"Appliances")'], result:2, why:'Any function that accepts a range accepts a table column.' },
    { q:'Use XLOOKUP to find Noah’s amount.', hint:'Search the Rep column and return the Amount column.', a:['=XLOOKUP("Noah",Sales[Rep],Sales[Amount])','=XLOOKUP("Noah",A2:A7,C2:C7)'], result:640, why:'You can read the formula without looking at the sheet.' },
    { q:'Which of these is a valid name?', choices:['Tax Rate','2026Rate','Tax_Rate'], correct:2, hint:'Check the spaces and the first character.', why:'Names can’t contain spaces or start with a number.' },
    { q:'You type a new order directly below the table. What happens to =SUM(Sales[Amount])?', choices:['It includes the new row','It stays the same until you edit the formula','It shows #REF!'], correct:0, hint:'What happens to the table?', why:'The table expands, and Sales[Amount] always means the whole column.' },
  ],
  goals: ['Turn a list into a table and name it','Write a SUMIFS formula with structured references','Explain the difference between [@Amount] and Sales[Amount]','Name a cell and use it in a formula'],
};

export const PROTECT = {
  slug: 'protect-sheet', zh: 'P3-05',
  title: 'How to protect cells and sheets in Excel',
  h1: 'Protect an Excel sheet without locking people out',
  desc: 'Lock formulas, leave input cells open, protect the workbook structure and learn when you need a file password instead. Includes a 7-question quiz.',
  tldr: 'Unlock the cells people should fill in, then protect the sheet. This prevents accidents; it doesn’t keep data secret.',
  intro: 'You send someone a template and it comes back with the formulas typed over. Sheet protection solves that problem. Keeping information confidential is a different problem and needs a different tool.',
  choose: { h: 'Four kinds of protection', head: ['What you want','Use','Where'], rows: [
    ['Stop people changing formulas','Locked cells and Protect Sheet','Review > Protect Sheet'],['Hide a formula but show its result','Hidden, and Protect Sheet','Format Cells > Protection'],
    ['Stop people adding, deleting or moving sheets','Protect Workbook','Review > Protect Workbook'],['Stop people opening the file','Password to open','Windows: File > Info > Protect Workbook > Encrypt with Password. Mac: File > Passwords']]},
  sections: [
    { id: 'steps', h: 'Lock the formulas and leave the inputs open', html: '<p>Every cell is marked as locked from the start, but that has no effect until you protect the sheet. That is why you begin by unlocking.</p><ol><li>Select the cells people should fill in.</li><li>Open Format Cells with Ctrl + 1 (⌘ + 1 on a Mac), go to <strong>Protection</strong> and clear <strong>Locked</strong>.</li><li>Give those cells a light fill color so people can find them.</li><li>Choose <strong>Review &gt; Protect Sheet</strong>. Before you protect the sheet, apply any filter people will need. In the Protect Sheet window, select <strong>Use AutoFilter</strong> to let them change that filter. Sort works only if every cell in the sort range is unlocked, so keep formulas locked even if that limits sorting.</li><li>Add a password if you like. Keep a copy of it somewhere safe.</li></ol>' },
    { id: 'test', h: 'Test it like a user', html: '<p>Before you send the file, try to do the job yourself. Fill in every input, paste a value, use a filter and print the page. Then try to change a formula. Keep a private backup for your own edits, stored where only you can open it.</p>' },
  ],
  points: { h: 'What protection doesn’t do', items: [
    ['Sheet protection isn’t security','<p>Microsoft says worksheet protection isn’t intended as a security feature. Someone who is determined can get around it. The same goes for Protect Workbook, which covers only the structure. Don’t rely on these, or on hidden sheets, for salaries or customer data.</p>'],
    ['A file password can’t be recovered','<p>A password to open the file encrypts it. If you forget the password, Microsoft can’t get it back for you. Save it in a password manager before you set it.</p>'],
    ['Sharing settings matter more','<p>If a file is in OneDrive, SharePoint or Google Drive, limit who has access. Someone who can download a copy can keep it.</p>'],
  ]},
  compat: 'Locked cells, Protect Sheet and Protect Workbook work in Excel for Windows and Mac. In Google Sheets, use Data > Protect sheets and ranges, which controls editing by person.',
  practiceIntro: 'Choose the best answer for each situation.',
  tasks: [
    { q:'You protect a new sheet without changing any cell settings. Which cells can people edit?', choices:['All of them','Only the empty ones','None of them'], correct:2, hint:'What is the starting setting for every cell?', why:'All cells start as locked, and protecting the sheet puts that into effect.' },
    { q:'After you clear Locked for B2:B10 on an unprotected sheet, what changes about which cells people can edit?', choices:['Only B2:B10 can be edited','Nothing yet','B2:B10 is hidden'], correct:1, hint:'There are two steps.', why:'The Locked setting only matters while the sheet is protected.' },
    { q:'You want to stop people deleting a worksheet.', choices:['Protect Sheet','Protect Workbook','Clear Locked'], correct:1, hint:'A sheet is part of the structure.', why:'Protect Workbook covers adding, deleting, moving and renaming sheets.' },
    { q:'A file contains salaries, and only two people should open it.', choices:['Hide the sheet','Protect the sheet with a password','Use a password to open and limit who has access'], correct:2, hint:'This is about reading, not editing.', why:'Hiding and sheet protection don’t encrypt anything.' },
    { q:'You want to show a result but not the formula behind it.', choices:['Select Hidden in Format Cells, then protect the sheet','Make the text white','Hide the column'], correct:0, hint:'The setting is next to Locked.', why:'The formula bar stays empty for that cell while the sheet is protected.' },
    { q:'People need to filter a protected list.', choices:['It is never possible','Allow AutoFilter when you protect the sheet','Remove the password'], correct:1, hint:'Look at the list of allowed actions.', why:'Turn the filter on first, then select Use AutoFilter in the Protect Sheet window.' },
    { q:'You forgot the password needed to open a workbook. What can you do?', choices:['Remove it with Unprotect Sheet','Open the file in Google Sheets','Restore a backup you can open, because the password can’t be recovered'], correct:2, hint:'This one is encryption.', why:'Use a password manager, and test that you can open a secure backup. A copy locked with the same forgotten password won’t help.' },
  ],
  goals: ['Unlock input cells and protect a sheet','Explain why protecting a new sheet locks everything','Choose between Protect Sheet, Protect Workbook and a password to open','Test a protected file before sending it'],
};

export const ARRAYS = {
  slug: 'filter-sort-unique', zh: 'P4-01',
  title: 'FILTER, SORT and UNIQUE in Excel',
  h1: 'Dynamic arrays: FILTER, SORT and UNIQUE',
  desc: 'Build lists that update themselves with FILTER, SORT, UNIQUE and TAKE in Excel, use the # spill operator, and fix #SPILL! and #CALC! errors.',
  tldr: 'Write one formula in one cell and the results fill the cells around it. When the data changes, the list changes too.',
  intro: 'Most formulas return one value. FILTER, SORT and UNIQUE return a whole list. Excel calls this spilling: you type in the top-left cell and the rest fills in.',
  choose: { h: 'What each function gives you', head: ['You want','Function','Example'], rows: [
    ['Only the rows that match','FILTER','Everyone in Sales'],['The list in a different order','SORT','Highest score first'],['Each value once','UNIQUE','A list of departments'],
    ['A series of numbers','SEQUENCE','1 to 10'],['Only the first few rows','TAKE','Top 3']]},
  code: { h: 'Build it up one step at a time', text: `# Rows where the department is Sales
=FILTER(A2:E9,B2:B9="Sales","No results")

# Two conditions: * means and, + means or
=FILTER(A2:E9,(B2:B9="Sales")*(E2:E9>=90),"No results")

# Sort by column 5, largest first (1 = ascending, -1 = descending)
=IF(COUNTIF(B2:B9,"Sales")=0,"No results",SORT(FILTER(A2:E9,B2:B9="Sales"),5,-1))

# Departments, each listed once, in alphabetical order
=SORT(UNIQUE(B2:B9))

# Enter the sorted department formula above in H2. In J2, count its entries:
=COUNTA(H2#)` },
  sections: [{ id: 'hash', h: 'Use the whole list with #', html: '<p><code>H2#</code> means “the list that starts in H2, however long it is”. Use it in another formula, or as the source of a drop-down list: choose List in Data Validation and type <code>=H2#</code>. The drop-down then grows and shrinks with your data.</p>' }],
  points: { h: 'What the errors mean', items: [
    ['#SPILL!','<p>Something is in the way. Click the formula and Excel outlines the cells it needs. If existing data is in the way, move the formula to a clear area or move that data somewhere safe. Merged cells also cause this error. You also get this error inside a table, because tables can’t hold formulas that spill. Put the formula next to the table.</p>'],
    ['#CALC!','<p><code>FILTER</code> found nothing and you didn’t say what to show. Add a third argument such as <code>"No results"</code>.</p>'],
    ['#NAME?','<p>Check the spelling of the function and of any names first. Another cause is a function your version of Excel doesn’t have. Someone with Excel 2019 can open the file, but the formula won’t recalculate there.</p>'],
  ]},
  compat: 'FILTER, SORT, UNIQUE and SEQUENCE need Excel 2021 or later, or Microsoft 365. TAKE needs Excel 2024 or Microsoft 365. Google Sheets has FILTER and SORT as well, but the arguments are different, so these formulas need small changes there.',
  data: { caption: 'Employees', head: ['Name','Department','Salary','Years','Score'], rows: [
    ['Emma','Sales',55000,7,88],['Liam','Finance',48000,5,72],['Sofia','Sales',68000,10,95],['Noah','HR',42000,3,65],['Maya','IT',75000,8,91],['Owen','Finance',52000,6,79],['Zoe','Sales',82000,11,98],['Ivan','IT',63000,4,84]]},
  tasks: [
    { q:'List everyone in Sales, with all columns. Show “No results” if there is nobody.', hint:'FILTER(what to return, condition, if empty)', a:['=FILTER(A2:E9,B2:B9="Sales","No results")'], names:['Emma','Sofia','Zoe'], why:'The condition has to cover the same rows as the data.' },
    { q:'Return all five columns for everyone who earns 60000 or more. Show “No results” if there is nobody.', hint:'Only the condition changes.', a:['=FILTER(A2:E9,C2:C9>=60000,"No results")'], names:['Sofia','Maya','Zoe','Ivan'], why:'FILTER keeps the original order.' },
    { q:'Sort the whole list by salary, highest first.', hint:'Salary is column 3 of the range.', a:['=SORT(A2:E9,3,-1)','=SORTBY(A2:E9,C2:C9,-1)'], names:['Zoe','Maya','Sofia','Ivan','Emma','Owen','Liam','Noah'], why:'The number is the position inside the range, not the worksheet column.' },
    { q:'List each department once, in alphabetical order.', hint:'Remove the duplicates, then sort.', a:['=SORT(UNIQUE(B2:B9))','=UNIQUE(SORT(B2:B9))'], names:['Finance','HR','IT','Sales'], why:'UNIQUE runs first because it is inside SORT.' },
    { q:'Return all five columns for the people in Sales with a score of 90 or more. Show “No results” if there is nobody.', hint:'Put each test in parentheses and multiply them.', a:['=FILTER(A2:E9,(B2:B9="Sales")*(E2:E9>=90),"No results")','=FILTER(A2:E9,(E2:E9>=90)*(B2:B9="Sales"),"No results")'], names:['Sofia','Zoe'], why:'TRUE counts as 1 and FALSE as 0, so the product is 1 only when both tests pass.' },
    { q:'Return all five columns for the people who are in Sales or have a score of 90 or more. Show “No results” if there is nobody.', hint:'Add the tests instead.', a:['=FILTER(A2:E9,(B2:B9="Sales")+(E2:E9>=90),"No results")','=FILTER(A2:E9,(E2:E9>=90)+(B2:B9="Sales"),"No results")'], names:['Emma','Sofia','Maya','Zoe'], why:'FILTER keeps any row where the sum isn’t zero, so nobody is listed twice.' },
    { q:'In Excel 2024 or Microsoft 365, return all five columns for the three people with the highest scores, best first.', hint:'Sort by column 5, then keep 3 rows.', a:['=TAKE(SORT(A2:E9,5,-1),3)','=TAKE(SORTBY(A2:E9,E2:E9,-1),3)'], names:['Zoe','Sofia','Maya'], why:'TAKE keeps the first rows of the sorted list.' },
    { q:'Your department list spills from H2. Count the departments without typing the last row.', hint:'Use the # sign.', a:['=COUNTA(H2#)','=ROWS(H2#)'], result:4, check:'=COUNTA(UNIQUE(B2:B9))', why:'H2# always covers the current size of the list.' },
    { q:'Which formula lists the numbers 1 to 10 in a column?', choices:['=SEQUENCE(10)','=SEQUENCE(1,10)','=UNIQUE(10)'], correct:0, hint:'The first argument is the number of rows.', why:'=SEQUENCE(1,10) gives one row with ten columns.' },
  ],
  goals: ['Filter a list with one condition and with two','Sort the result of a FILTER formula','Refer to a spilled list with #','Fix #SPILL! and #CALC!'],
};
