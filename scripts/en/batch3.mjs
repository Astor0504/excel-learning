// Batch 3: advanced tools and automation. VBA listings can't be checked by verify.py; run them in Excel before launch.
export const LETLAMBDA = {
  slug: 'let-and-lambda', zh: 'P4-02',
  title: 'LET and LAMBDA in Excel, explained simply',
  h1: 'LET and LAMBDA: make long formulas readable',
  desc: 'Name the steps of a long Excel formula with LET, turn it into your own function with LAMBDA, and learn why INDIRECT and OFFSET can slow a workbook down.',
  tldr: 'LET gives names to the steps inside a formula. LAMBDA turns a formula you trust into a function you can reuse.',
  intro: 'If you have to scroll sideways to read a formula, nobody will want to fix it, including you. LET and LAMBDA are the two best tools for that.',
  choose: { h: 'Which tool fits?', head: ['The problem','Use','Why'], rows: [
    ['A formula repeats the same calculation','LET','You write it once and give it a name'],['The same formula appears all over the workbook','LAMBDA','You fix it in one place'],
    ['Errors in a range break your average','AGGREGATE','It can ignore errors and hidden rows'],['You build a cell address from text','INDIRECT, with care','It works, but it recalculates constantly']]},
  code: { h: 'From long to clear', text: `# Before: SUM(B3:E3) appears three times
=IF(SUM(B3:E3)>=600000,SUM(B3:E3)*1.05,SUM(B3:E3))

# After: each step has a name
=LET(total,SUM(B3:E3),
     bonus,IF(total>=600000,total*5%,0),
     total+bonus)

# A LAMBDA, tested in a cell with sample values at the end
=LAMBDA(amount,rate,amount*(1+rate))(120000,5%)` },
  sections: [
    { id: 'let', h: 'How to read LET', html: '<p>The arguments come in pairs: a name, then its value. The last argument has no name. It is the result. Later steps can use earlier names, so <code>bonus</code> can refer to <code>total</code>.</p>' },
    { id: 'lambda', h: 'Turn a formula into a function', html: '<ol><li>Get the formula working in a normal cell.</li><li>Wrap it in <code>LAMBDA</code>, with a name for each input, and test it with values in parentheses at the end.</li><li>Copy the LAMBDA without the test values.</li><li>On Windows, open <strong>Formulas &gt; Name Manager</strong> and choose New. On a Mac, choose <strong>Formulas &gt; Define Name</strong>.</li><li>Type a name such as <code>AddTax</code> and paste the LAMBDA under “Refers to”.</li></ol><p>Now <code>=AddTax(B2,8%)</code> works anywhere in that workbook.</p>' },
  ],
  points: { h: 'Use these with care', items: [
    ['INDIRECT and OFFSET recalculate a lot','<p>Both are volatile, which means Excel recalculates them whenever it recalculates anything. A few are harmless. Thousands can make a workbook slow. A table reference, <code>XLOOKUP</code> or <code>INDEX</code> usually does the same job.</p>'],
    ['INDIRECT doesn’t follow changes','<p>The address is text. With <code>=INDIRECT("A5")</code>, inserting a row above row 5 moves the old value to A6, but the formula still points at A5. A sheet name stored as text can also stop working after the sheet is renamed.</p>'],
    ['Don’t package a formula you haven’t tested','<p>An error is easier to find in a cell than inside the Name Manager. Test with normal values, zero and an empty cell first.</p>'],
  ]},
  compat: 'LET needs Excel 2021 or later, or Microsoft 365. LAMBDA needs Excel 2024 or Microsoft 365. AGGREGATE, INDIRECT and OFFSET work in older versions too. Google Sheets has LET and LAMBDA, with named functions in place of the Name Manager.',
  data: { caption: 'Sales by quarter', head: ['Year','Q1','Q2','Q3','Q4'], rows: [[2024,120000,135000,128000,145000],[2025,150000,162000,158000,175000],[2026,168000,180000,171000,190000]]},
  tasks: [
    { q:'For 2024 (row 2), use LET to name the sum of the four quarters “total” and return total divided by 4.', hint:'=LET(name, value, result)', a:['=LET(total,SUM(B2:E2),total/4)','=LET(total,SUM(B2:E2),total*0.25)'], result:132000, why:'The last argument is the result. Everything before it is a name and its value.' },
    { q:'For 2025 (row 3), name the sum “total” and the bonus “bonus”. The bonus is 5% of the total if the total is 600000 or more, otherwise 0. Return total plus bonus.', hint:'Two pairs, then the result.', a:['=LET(total,SUM(B3:E3),bonus,IF(total>=600000,total*5%,0),total+bonus)','=LET(total,SUM(B3:E3),bonus,IF(total>=600000,total*0.05,0),total+bonus)','=LET(total,SUM(B3:E3),bonus,IF(total<600000,0,total*5%),total+bonus)'], result:677250, why:'The total is 645,000 and the bonus is 32,250.' },
    { q:'For 2024, name the sum “total” and return “High” if it is 600000 or more, otherwise “Standard”.', hint:'Use IF as the last argument.', a:['=LET(total,SUM(B2:E2),IF(total>=600000,"High","Standard"))','=LET(total,SUM(B2:E2),IF(total<600000,"Standard","High"))'], result:'Standard', why:'The total for 2024 is 528,000.' },
    { q:'Write a LAMBDA with the inputs “amount” and “rate” that returns amount*(1+rate), and test it with 120000 and 5%.', hint:'Put the test values in a second pair of parentheses.', a:['=LAMBDA(amount,rate,amount*(1+rate))(120000,5%)','=LAMBDA(amount,rate,amount*(1+rate))(120000,0.05)'], result:126000, check:'=120000*(1+5%)', why:'A cell that defines a LAMBDA without calling it shows #CALC!. Calling it with the wrong number of values gives #VALUE!.' },
    { q:'What does =AGGREGATE(1,6,B2:B100) return?', choices:['The average, ignoring errors','The sum, ignoring hidden rows','The sixth value'], correct:0, hint:'In AGGREGATE, function 1 is average and 9 is sum. Option 6 skips errors and option 5 skips hidden rows.', why:'1 means AVERAGE and 6 means ignore error values.' },
    { q:'A large workbook with thousands of OFFSET formulas is slow. Why?', choices:['OFFSET opens other files','OFFSET recalculates every time Excel recalculates','OFFSET makes a copy of the data'], correct:1, hint:'Think of the word “volatile”.', why:'Replace OFFSET with INDEX or a table reference where you can.' },
    { q:'A colleague with Excel 2021 gets #NAME? from your LAMBDA. What is the cause?', choices:['The numbers are stored as text','The file is protected','Their version doesn’t have LAMBDA'], correct:2, hint:'Check the version list above.', why:'LET is available in Excel 2021, but LAMBDA isn’t.' },
  ],
  goals: ['Rewrite a formula with LET','Test a LAMBDA in a cell','Save a LAMBDA under a name','Explain what “volatile” means'],
};

export const WHATIF = {
  slug: 'goal-seek-and-what-if', zh: 'P4-03',
  title: 'Excel Goal Seek, data tables and Solver',
  h1: 'What-if analysis: Goal Seek, data tables, scenarios and Solver',
  desc: 'Find the price you need to reach a profit target with Excel Goal Seek, compare outcomes with a data table, and know when to use Scenario Manager or Solver.',
  tldr: 'Use Goal Seek to work backward from a result, a data table to compare many values, scenarios for a few named plans, and Solver when there are limits.',
  intro: 'A normal formula goes from inputs to a result. Goal Seek works backward, with questions such as “What price do we need for a profit of $20,000?” Data tables and scenarios compare results for different inputs.',
  choose: { h: 'Choose the tool by the question', head: ['The question','Tool','Inputs it can change'], rows: [
    ['What input gives me this result?','Goal Seek','One'],['How does the result change across a range of values?','Data table','One or two'],
    ['How do our best, normal and worst cases compare?','Scenario Manager','Up to 32'],['What is the best mix within our limits?','Solver','Several, with constraints']]},
  sections: [
    { id: 'model', h: 'Build a small model first', html: '<p>Put each assumption in its own cell and let one formula use them all. Paste the practice table below into A1, type Profit in A6, and enter <code>=(B2-B3)*B4-B5</code> in B6. That is price minus unit cost, times units, minus fixed costs. If you type numbers directly into the formula, these tools have nothing to change.</p>' },
    { id: 'goalseek', h: 'Goal Seek: work backward', html: '<ol><li>Choose <strong>Data &gt; What-If Analysis &gt; Goal Seek</strong>.</li><li>In <strong>Set cell</strong>, select the cell with the profit formula.</li><li>In <strong>To value</strong>, type the target, such as 20000.</li><li>In <strong>By changing cell</strong>, select the price and choose <strong>OK</strong>.</li></ol><p>Goal Seek replaces the price in your sheet, so note the old value first. Choose Cancel if you only wanted to look. It stops when it is close enough, so you may see 139.9999 instead of 140.</p>' },
    { id: 'datatable', h: 'Data table: compare many values at once', html: '<ol><li>Find an empty block of six rows and six columns on the same sheet. This example uses D1:I6, so make sure it is empty. In D1, enter a formula that points to your profit cell: <code>=B6</code></li><li>Type the prices you want to test below it, in D2:D6.</li><li>Type five sales volumes to the right of it, in E1:I1. Try 500 in E1, and 120 in D2.</li><li>Select the whole block, D1:I6, and choose <strong>Data &gt; What-If Analysis &gt; Data Table</strong>.</li><li>For <strong>Row input cell</strong>, select B4 (units). For <strong>Column input cell</strong>, select B2 (price). Click OK. With 500 units at 120, E2 should show 10,000.</li></ol><p>Don’t confuse this with Insert &gt; Table. The names are similar, but they have nothing to do with each other.</p>' },
    { id: 'solver', h: 'Turn on Solver', html: '<p>Solver is an add-in that comes with Excel. On Windows, go to <strong>File &gt; Options &gt; Add-ins</strong>, choose Excel Add-ins next to Manage, select Go, check Solver Add-in and click OK. On a Mac, choose <strong>Tools &gt; Excel Add-ins</strong>, check Solver Add-in and click OK. Look for Solver on the Data tab.</p>' },
  ],
  points: { h: 'Before you trust the answer', items: [
    ['The answer is only as good as the model','<p>If the cost is wrong, Goal Seek will calculate a precise price from the wrong cost. Check the formula with numbers you can work out by hand.</p>'],
    ['The answer may make no sense','<p>Excel doesn’t know that a price can’t be negative or that you can’t sell half a chair. Look at the result before you use it, or add limits in Solver.</p>'],
    ['Nobody can see what you assumed','<p>Keep the inputs, the limits and the result together on one sheet, with a short note about where each number comes from.</p>'],
  ]},
  compat: 'Goal Seek and Solver work in Excel for Windows and Mac. Goal Seek, data tables and Scenario Manager are all under Data > What-If Analysis in Excel for Windows and Mac. Google Sheets has no built-in version, but there are Goal Seek and Solver add-ons.',
  practiceIntro: 'Copy the table into cell A1 of a blank sheet and put the profit formula in B6. Use Goal Seek where the question asks for an input, and type the number you get, rounded to a whole number.',
  data: { caption: 'Profit model', head: ['Item','Value'], rows: [['Price',120],['Unit cost',70],['Units',500],['Fixed costs',15000]]},
  tasks: [
    { q:'What profit does the model give right now?', hint:'=(B2-B3)*B4-B5', a:['10000'], result:10000, check:'=(B2-B3)*B4-B5', why:'Each unit earns 50. 500 units earn 25,000, and 15,000 goes to fixed costs.' },
    { q:'What price do you need for a profit of 20000?', hint:'Set cell: the profit. By changing: the price.', a:['140'], result:140, check:'=(20000+B5)/B4+B3', why:'You need 35,000 from 500 units. That is 70 per unit on top of the cost of 70.' },
    { q:'Set the price back to 120. How many units do you need to break even?', hint:'Break even means a profit of 0.', a:['300'], result:300, check:'=B5/(B2-B3)', why:'15,000 divided by 50 per unit.' },
    { q:'With the price at 120, how many units do you need for a profit of 25000?', hint:'Change the units this time.', a:['800'], result:800, check:'=(25000+B5)/(B2-B3)', why:'40,000 divided by 50 per unit.' },
    { q:'What is the profit if you raise the price to 130 and sell only 400 units?', hint:'Type both values into the model.', a:['9000'], result:9000, check:'=(130-B3)*400-B5', why:'In this example, the higher price earns less because of the lost sales.' },
    { q:'You want a grid of profits for five prices and six sales volumes. Which tool calculates all the combinations at once?', choices:['Goal Seek','Data table','Scenario Manager'], correct:1, hint:'Two inputs, many results.', why:'A data table calculates all 30 combinations at once.' },
    { q:'You make three products with limited machine hours and want the most profitable mix.', choices:['Solver','Goal Seek','Data table'], correct:0, hint:'There are several inputs and a limit.', why:'Solver can change several cells and respect constraints.' },
    { q:'Goal Seek returns a price below your unit cost. What should you do first?', choices:['Use it anyway','Run Goal Seek again','Check the formula and the assumptions'], correct:2, hint:'Excel only knows what the model tells it.', why:'An unrealistic answer usually points to a problem in the model.' },
  ],
  goals: ['Build a model with separate input cells','Use Goal Seek to reach a target','Choose between a data table and scenarios','Turn on Solver'],
};

export const POWERQUERY = {
  slug: 'power-query', zh: 'P4-04',
  title: 'Power Query in Excel for beginners',
  h1: 'Power Query: clean your data once and refresh it every month',
  desc: 'Learn how Power Query imports, cleans and combines files in Excel, what works on Windows and Mac, and how to avoid the errors that break a refresh.',
  tldr: 'Power Query records every cleaning step. Next month you replace the file, select Refresh, and the same steps run again.',
  intro: 'If you delete the same columns, fix the same dates and paste the same files together every month, you are doing a job Power Query can do for you.',
  choose: { h: 'Common cleaning jobs', head: ['The job','In Power Query','Similar to'], rows: [
    ['Remove columns or rows you don’t need','Remove Columns, filters','Deleting by hand'],['Split “Emma Reed, Sales” into two columns','Split Column','LEFT, MID and FIND'],
    ['Turn month columns into rows','Unpivot Columns','Copying and pasting each month'],['Stack files that have the same columns','Append Queries','Pasting below the last row'],['Add columns from another list','Merge Queries','XLOOKUP']]},
  sections: [
    { id: 'first', h: 'Your first query', html: '<ol><li>On the <strong>Data</strong> tab, choose <strong>Get Data</strong> and select a CSV file or workbook.</li><li>Check the preview and choose <strong>Transform Data</strong> to open the editor.</li><li>Check the <strong>Applied Steps</strong> list. If an automatic Changed Type step stripped leading zeros from an ID, remove that step on a practice copy and set the ID column to Text. Then remove a column, filter out the blank rows and set the other types. Each action appears in the list.</li><li>Choose <strong>Close &amp; Load</strong>. The result lands in a new sheet as a table.</li><li>Next month, save the new file under the same name in the same folder, then choose <strong>Data &gt; Refresh All</strong>.</li></ol><p>Don’t type inside the loaded table, because a refresh replaces its contents. Keep your own notes in a separate table with an order ID, and match them by ID, not by row position.</p><p>Your source file never changes. Power Query reads it and keeps the cleaned copy in your workbook.</p>' },
    { id: 'folder', h: 'Combine a whole folder', html: '<p>In Excel for Windows, choose <strong>Get Data &gt; From File &gt; From Folder</strong>. Excel lists the files in the folder and its subfolders. Check the list for backups or unrelated files. If you need to remove some, choose <strong>Transform Data</strong> and filter the list. If all the files belong together and have the same columns, choose <strong>Combine &gt; Combine &amp; Transform</strong>, check the sample file and preview, and select OK. Power Query then applies the same steps to every file and stacks the results. Check the rows before you load them. When you add a file to the folder, the next refresh includes it.</p><p>Give the folder only the files you want to combine, with the same column names in each one.</p>' },
  ],
  code: { h: 'What the steps look like as code', text: `// A separate example. It assumes a workbook table named Orders with a numeric Amount column.
let
    Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content],
    LargeOrders = Table.SelectRows(Source, each [Amount] > 1000),
    Sorted = Table.Sort(LargeOrders, {{"Amount", Order.Descending}})
in
    Sorted` },
  extra: { id: 'm', h: 'Do you need to learn that language?', html: '<p>No. It is called M, and Excel writes it for you while you use the menus. It helps to recognize the pattern: each step has a name and starts from the previous one. You can see it under <strong>Advanced Editor</strong>.</p>' },
  points: { h: 'Why a refresh fails', items: [
    ['A column has a new name','<p>The steps look for the exact column name. If “Amount” becomes “Amount (USD)” in the new file, the query stops with an error. Rename it in the file, or edit the step.</p>'],
    ['The file moved','<p>The query remembers the full path. Keep source files in one fixed place, or change the path under <strong>Data Source Settings</strong>.</p>'],
    ['Dates are read the wrong way around','<p>03/04 can be March or April. When you change a column to a date, choose <strong>Using Locale</strong> and pick the country the file comes from.</p>'],
  ]},
  compat: 'Power Query is built into Excel 2016 and later for Windows. On a Mac you need Microsoft 365, and fewer sources are available. According to Microsoft’s list, text, CSV and workbook files work on both, but Microsoft’s list shows Local Folder only for refresh on a Mac, not for importing. The From Folder steps on this page are for Windows. Google Sheets doesn’t have Power Query.',
  practiceIntro: 'Choose the best answer for each situation.',
  tasks: [
    { q:'You receive one CSV a month and clean it the same way each time. What does Power Query save you?', choices:['Opening Excel','Repeating the cleaning steps','Checking the result'], correct:1, hint:'What does it record?', why:'The steps are stored, so a refresh repeats them. You should still check the result.' },
    { q:'You have 12 monthly files with the same columns and want one long list.', choices:['Append','Merge','Unpivot'], correct:0, hint:'You are stacking rows.', why:'Append adds rows below each other. In Excel for Windows, a folder query can do this for all the files at once.' },
    { q:'You want to add each customer’s country from a second list.', choices:['Append','Merge','Split Column'], correct:1, hint:'You are adding columns by matching an ID.', why:'Merge matches rows on a shared column, much like XLOOKUP. If the second list repeats an ID, expanding the result can add rows, so check that each ID appears once first.' },
    { q:'A sheet has one column per month and you want to build a PivotTable from it.', choices:['Unpivot the month columns','Merge the month columns','Sort the month columns'], correct:0, hint:'A PivotTable wants one column for the month and one for the value.', why:'Unpivot turns twelve columns into two: the month and its amount.' },
    { q:'You delete a column in the Power Query editor. What happens to the source file?', choices:['The column is deleted there too','Excel makes a backup first','Nothing'], correct:2, hint:'Power Query reads the source.', why:'You can remove the step later and the column comes back.' },
    { q:'A refresh stops because the column “Amount” wasn’t found. What is the likely cause?', choices:['The file has too many rows','The column was renamed in the new file','The workbook is protected'], correct:1, hint:'Compare the headers.', why:'Steps refer to columns by their exact names.' },
  ],
  goals: ['Import a CSV and open the editor','Remove, filter and change the type of a column','Explain the difference between Append and Merge','Refresh a query with a new file'],
};

export const DATAMODEL = {
  slug: 'power-pivot-data-model', zh: 'P4-05',
  title: 'Excel Data Model, Power Pivot and DAX basics',
  h1: 'Power Pivot and the Data Model: when one table isn’t enough',
  desc: 'Understand relationships, measures and DAX in the Excel Data Model, see when you really need Power Pivot, and what your options are on a Mac.',
  tldr: 'The Data Model connects several tables so that one PivotTable can use them all. Most small reports don’t need it.',
  intro: 'A normal PivotTable reads one table. Once orders, customers and products live in separate tables, you can either copy everything into one large table with lookups, or connect the tables with a Data Model.',
  choose: { h: 'Do you need a Data Model?', head: ['Your situation','Start with'], rows: [
    ['One list, up to a few tens of thousands of rows','A normal PivotTable'],['Two lists, and you need one or two extra columns','XLOOKUP, then a PivotTable'],['Files that need cleaning first','Power Query, then a PivotTable'],
    ['Several tables that share IDs','The Data Model'],['The same definition of margin in many reports','The Data Model, with measures'],['Dashboards for many people','Power BI']]},
  sections: [
    { id: 'terms', h: 'Four terms to know', html: `<div class="table-scroll"><table><thead><tr><th>Term</th><th>Meaning</th><th>Example</th></tr></thead><tbody><tr><td>Fact table</td><td>The long list of events</td><td>Orders</td></tr><tr><td>Dimension table</td><td>One row per thing, with descriptions</td><td>Customers, Products, Dates</td></tr><tr><td>Relationship</td><td>The link between two tables</td><td>Orders[CustomerID] to Customers[CustomerID]</td></tr><tr><td>Measure</td><td>A calculation that adapts to the PivotTable</td><td>Total sales, margin %</td></tr></tbody></table></div>` },
    { id: 'steps', h: 'Connect two tables in Excel for Windows', html: '<ol><li>Turn both lists into tables and give them clear names.</li><li>Choose <strong>Data &gt; Relationships &gt; New</strong> and choose Orders as the Table and CustomerID as the Column. Set Related Table to Customers and Related Column to its CustomerID. The ID must be unique in the dimension table, and both ID columns should have the same data type.</li><li>Choose <strong>Insert &gt; PivotTable</strong> and select the option to use the workbook’s Data Model.</li><li>Drag fields from both tables into the same PivotTable.</li></ol>' },
  ],
  code: { h: 'What DAX looks like', text: `// Enter one measure at a time in the Power Pivot Calculation Area: name := formula
// Total Sales needs Orders[Amount]. Margin % also needs Orders[Cost].
// Electronics Sales needs a Products table related to Orders by ProductID.
// Sales Last Year needs a marked Dates table that covers both years, related to Orders[Date].
Total Sales := SUM(Orders[Amount])

Electronics Sales := CALCULATE([Total Sales], Products[Category] = "Electronics")

Sales Last Year := CALCULATE([Total Sales], SAMEPERIODLASTYEAR(Dates[Date]))

Margin % := DIVIDE([Total Sales] - SUM(Orders[Cost]), [Total Sales])` },
  extra: { id: 'measure', h: 'Measure or calculated column?', html: '<p>A <strong>calculated column</strong> works out one value for each row and stores it, like a formula you fill down. Use it for labels, such as “Large” or “Small” order.</p><p>A <strong>measure</strong> is calculated when the PivotTable needs it, for whatever region, month or product is on that row. Use it for totals and ratios. A column can store each order’s margin percentage. For a group, use a measure that divides the total margin by the total sales, because averaging the percentages gives a small order as much weight as a large one.</p><p><code>CALCULATE</code> is the function to learn first. It runs a calculation, such as a measure, under a different filter.</p>' },
  points: { h: 'Common problems', items: [
    ['Every row shows the same total','<p>The two tables aren’t connected, or the relationship uses the wrong column. Check it under <strong>Data &gt; Relationships</strong>.</p>'],
    ['Excel refuses to create the relationship','<p>The ID appears more than once on the side where it should be unique. Work on a copy. Compare the records that share an ID, settle any conflicting values with the data owner, and build a separate lookup table with one verified row per ID. Keep the original records.</p>'],
    ['Time comparisons return blanks','<p>Functions such as <code>SAMEPERIODLASTYEAR</code> need a separate date table with every day in the period, without gaps, that is marked as a date table.</p>'],
  ]},
  compat: 'Microsoft’s instructions for the Data Model and Power Pivot cover Excel for Windows, and Power Pivot isn’t included in every Office edition. It isn’t part of Excel for Mac. On a Mac, use Power Query or XLOOKUP with a normal PivotTable, or open shared Power BI reports in a browser. Power BI Desktop, the app for building reports, is for Windows only.',
  practiceIntro: 'Choose the best answer for each situation.',
  tasks: [
    { q:'You have one list with 8,000 orders and need sales by month.', choices:['A normal PivotTable','A Data Model with measures','Power BI'], correct:0, hint:'How many tables are there?', why:'One table is exactly what a normal PivotTable is for.' },
    { q:'Orders, customers and products are separate tables, and you need margin by customer type and category.', choices:['Conditional formatting','The Data Model','Goal Seek'], correct:1, hint:'The answer uses all three tables.', why:'Relationships let one PivotTable use fields from all of them.' },
    { q:'Which table is the fact table?', choices:['Products','Customers','Orders'], correct:2, hint:'Which one gets a new row for every event?', why:'The other two describe things. Orders records what happened.' },
    { q:'You need margin percent by region, product and month.', choices:['A measure','A calculated column','A text column'], correct:0, hint:'It has to be right at every level.', why:'A measure recalculates the ratio from the totals for each group.' },
    { q:'You choose Customers[CustomerID] as the unique lookup side of a relationship to Orders. One ID appears twice in Customers. What happens?', choices:['Excel uses the first one','Excel won’t create the relationship','The order amounts double without a warning'], correct:1, hint:'One side has to be unique.', why:'Each order must point to exactly one customer.' },
    { q:'You work on a Mac and need shared measures for a team.', choices:['Build it on a Windows computer with Excel or Power BI Desktop','Turn on Power Pivot in the Mac settings','Protect the sheet'], correct:0, hint:'Check the version notes above.', why:'Power Pivot isn’t part of Excel for Mac.' },
  ],
  goals: ['Explain a relationship between two tables','Tell a fact table from a dimension table','Choose between a measure and a calculated column','Decide whether a report needs a Data Model at all'],
};

export const VBABASICS = {
  slug: 'vba-for-beginners', zh: 'P5-01',
  title: 'Excel VBA for beginners: write your first macro',
  h1: 'Excel VBA basics: your first macro',
  desc: 'Open the VBA editor on Windows or Mac, write your first macro, use variables and a For loop, and save the workbook so the macro is still there tomorrow.',
  tldr: 'VBA tells Excel to carry out steps for you. Start with a small job you already do by hand, and keep a copy of the file before you run anything.',
  intro: 'VBA is the programming language built into desktop Excel. It is useful for repeating actions, such as formatting a sheet or exporting a PDF. For cleaning data, try Power Query first.',
  choose: { h: 'Should this be a macro?', head: ['The job','Better tool'], rows: [
    ['Calculate a value in each row','A formula'],['Clean and combine files every month','Power Query'],['Summarize a long list','A PivotTable'],['Click through the same menus every week','VBA'],['Export, rename or create sheets','VBA']]},
  sections: [
    { id: 'open', h: 'Open the editor and run a macro', html: '<ol><li>Save your work and close other workbooks. Create a new blank workbook and save it as .xlsm. Keep its empty sheet active: this example overwrites A1:A3, and Undo doesn’t work after most macros.</li><li>Open the editor with Alt + F11 on Windows. On a Mac, choose <strong>Tools &gt; Macro &gt; Visual Basic Editor</strong>.</li><li>Choose <strong>Insert &gt; Module</strong>. An empty page appears.</li><li>Type or paste the code below.</li><li>Click inside the macro and press F5, or choose <strong>Run</strong>. On some laptops you need Fn + F5.</li></ol>' },
    { id: 'first', h: 'Write to cells', code: `Sub FirstMacro()
    Range("A1").Value = "Price"
    Range("A2").Value = 100
    Range("A3").Formula = "=A2*1.08"
    MsgBox "Done"
End Sub`, html: '<p>A macro starts with <code>Sub</code> and a name and finishes with <code>End Sub</code>. <code>Range("A1")</code> is a cell, <code>.Value</code> is its content, and <code>MsgBox</code> shows a message. The macro writes to the sheet that is open, so start with an empty one.</p>' },
    { id: 'loop', h: 'Repeat something with a loop', code: `Option Explicit

Sub AddPositiveAmounts()
    Dim i As Long
    Dim total As Double

    For i = 2 To 100
        If IsNumeric(Cells(i, 2).Value) Then
            If CDbl(Cells(i, 2).Value) > 0 Then
                total = total + CDbl(Cells(i, 2).Value)
            End If
        End If
    Next i

    MsgBox "Total: " & total
End Sub`, html: '<p>Use a second module for this one, or put <code>Option Explicit</code> once above all procedures in the module you have. If the editor already added it, don’t paste it twice. Type a few numbers in B2:B100 first, or the total will be 0.</p><p><code>Dim</code> creates a variable. <code>For i = 2 To 100</code> runs the lines in between 99 times, with <code>i</code> going from 2 to 100. <code>Cells(i, 2)</code> means row i, column 2. <code>IsNumeric</code> accepts numbers and text that VBA reads as a number, such as <code>"32"</code>. It rejects text such as <code>"pending"</code>. <code>Option Explicit</code> makes Excel warn you about misspelled variable names.</p>' },
    { id: 'save', h: 'Save the file as .xlsm', html: '<p>A normal .xlsx file can’t hold macros. Choose <strong>Save As</strong> and the type <strong>Excel Macro-Enabled Workbook (.xlsm)</strong>.</p>' },
  ],
  points: { h: 'When nothing happens', items: [
    ['Excel has blocked the macro','<p>On Windows, Office can block macros in files that came from the internet, including email attachments. This block doesn’t apply on a Mac. Check the file and its code before you run anything, and follow your organization’s rules. If you aren’t sure, don’t run it. A macro can change or delete files.</p>'],
    ['The macro runs on the wrong sheet','<p>In a standard module, <code>Range("A1")</code> means A1 on the active sheet. To name a sheet in the workbook that holds the macro, use <code>ThisWorkbook.Worksheets("Report").Range("A1")</code>.</p>'],
    ['A yellow line appears in the code','<p>The highlighted line is where the macro has paused. Check whether it is a breakpoint or an error message. Look at what the macro has already changed before you choose <strong>Run &gt; Reset</strong> and run it again. Press F8 to go through a macro one line at a time. On some laptops you need Fn + F8.</p>'],
  ]},
  compat: 'VBA works in desktop Excel for Windows and Mac. It doesn’t run in Excel for the web or on phones. Google Sheets uses Apps Script, which is a different language.',
  practiceIntro: 'Choose the best answer.',
  tasks: [
    { q:'You saved a workbook with a macro as .xlsx. What happens to the macro?', choices:['It is removed','It is kept but turned off','It moves to another file'], correct:0, hint:'Which file type can hold code?', why:'Excel warns you first. Save as .xlsm to keep the macro.' },
    { q:'What does Cells(3, 2) refer to?', choices:['C2','B3','Both C2 and B3'], correct:1, hint:'The row comes first.', why:'Row 3, column 2 is B3.' },
    { q:'How many times does the code inside For i = 2 To 10 run?', choices:['8','9','10'], correct:1, hint:'Count 2 and 10 as well.', why:'10 − 2 + 1 = 9.' },
    { q:'What should you do before you run a macro for the first time?', choices:['Close the VBA editor','Turn off your internet connection','Save a copy of the workbook'], correct:2, hint:'Can you press Undo?', why:'Most macro changes can’t be undone.' },
    { q:'What does Option Explicit do?', choices:['Makes Excel report variables you haven’t declared','Makes the macro faster','Hides the code'], correct:0, hint:'Think about typing errors.', why:'Without it, a misspelled name becomes a new, empty variable.' },
    { q:'You need to remove the same three columns from a new CSV every month. What should you try first?', choices:['A VBA loop','Power Query','Conditional formatting'], correct:1, hint:'Which tool records cleaning steps?', why:'It takes no code, and the next person can see each step.' },
  ],
  goals: ['Open the VBA editor','Write a value and a formula to a cell','Write a For loop','Save a workbook as .xlsm'],
};

export const VBANEXT = {
  slug: 'vba-arrays-and-error-handling', zh: 'P5-02',
  title: 'Faster, safer Excel macros with VBA',
  h1: 'VBA beyond the basics: speed, error handling and events',
  desc: 'Speed up Excel macros with arrays, count unique values, restore settings when something fails, and run code when a cell changes, on Windows and Mac.',
  tldr: 'Read data into memory once, write it back once, and always restore Excel’s settings, even when the macro fails.',
  intro: 'A macro that works on your computer with 50 rows isn’t finished. Other people have 50,000 rows, blank cells and missing sheets. This lesson is about getting a macro ready for them.',
  choose: { h: 'What to fix first', head: ['The problem','The technique'], rows: [
    ['The macro takes minutes','Read and write whole ranges with an array'],['You need each value once','A Collection, or a Dictionary on Windows'],
    ['Excel stays frozen or silent after an error','Error handling with a clean-up section'],['Something should happen when a cell changes','A worksheet event']]},
  sections: [
    { id: 'arrays', h: 'Use an array for speed', code: `Sub DoubleAmounts()
    ' Needs a sheet named Practice in this workbook, with B2:B10000 empty
    Dim ws As Worksheet
    Dim data As Variant
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets("Practice")
    If Application.CountA(ws.Range("B2:B10000")) > 0 Then
        MsgBox "Output cells are not empty. No changes made."
        Exit Sub
    End If

    data = ws.Range("A2:A10000").Value   ' read everything once

    For i = 1 To UBound(data, 1)
        If IsNumeric(data(i, 1)) And Not IsEmpty(data(i, 1)) Then
            data(i, 1) = data(i, 1) * 2
        End If
    Next i

    ws.Range("B2:B10000").Value = data   ' write everything once
End Sub`, html: '<p>Try it in a new .xlsm workbook: name a blank sheet Practice, type test amounts in A2:A10 and leave column B empty. The macro writes to B2:B10000 on that sheet and stops if column B already has data, because Undo won’t bring old values back. Numbers are doubled, and anything else is copied unchanged.</p><p>Reading or writing a cell is slow compared with a calculation. An array moves the entire range into memory in one step. An array that comes from a range of two or more cells has two dimensions and starts at 1, even if the range is one column wide. A single cell gives you a plain value instead.</p>' },
    { id: 'unique', h: 'List unique values on Windows and Mac', code: `Function UniqueValues(source As Range) As Collection
    Dim result As New Collection
    Dim cell As Range

    Dim errCode As Long
    Dim errText As String

    For Each cell In source.Cells
        If IsError(cell.Value) Then Err.Raise vbObjectError + 1, , "Error value in " & cell.Address
        If Len(cell.Value) > 0 Then
            On Error Resume Next         ' only a repeated key (error 457) is safe to ignore
            Err.Clear
            result.Add cell.Value, CStr(cell.Value)
            errCode = Err.Number
            errText = Err.Description
            On Error GoTo 0              ' normal error handling again
            If errCode <> 0 And errCode <> 457 Then Err.Raise errCode, , errText
        End If
    Next cell

    Set UniqueValues = result
End Function

Sub CountUniqueNames()
    MsgBox UniqueValues(Range("A2:A100")).Count & " different values"
End Sub`, html: '<p>You will often see <code>CreateObject("Scripting.Dictionary")</code> for this job. That object is a Windows component, so the code fails on a Mac. A <code>Collection</code> is part of VBA and works on both. It ignores the difference between “Apple” and “apple”. If you only need the list in a sheet, the <code>UNIQUE</code> function is simpler.</p>' },
    { id: 'errors', h: 'Restore the settings when something fails', code: `Sub SafeMacro()
    Dim failed As Boolean
    Dim restoreFailed As Boolean
    Dim prevEvents As Boolean
    Dim prevScreen As Boolean

    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    On Error GoTo HandleError
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' your main code goes here

CleanUp:
    On Error Resume Next                 ' try every restore, even if one fails
    Application.EnableEvents = prevEvents
    If Err.Number <> 0 Then restoreFailed = True: Err.Clear
    Application.ScreenUpdating = prevScreen
    If Err.Number <> 0 Then restoreFailed = True: Err.Clear
    On Error GoTo 0                      ' an error from here on must not jump back
    If restoreFailed Then MsgBox "Check the event and display settings."
    If Not failed Then MsgBox "Finished"
    Exit Sub

HandleError:
    failed = True
    MsgBox "Something went wrong: " & Err.Description
    Resume CleanUp
End Sub`, html: '<p>The clean-up section runs after success and after failure. It saves the settings first and puts each one back separately, so one failure doesn’t skip the other. Then <code>On Error GoTo 0</code> turns local error handling off, which prevents an endless loop. The <code>failed</code> variable is there for a reason: <code>Resume</code> resets <code>Err</code>, so a test such as <code>If Err.Number = 0</code> in the clean-up section would report success after every error.</p>' },
    { id: 'events', h: 'React when a cell changes', code: `' Goes in the sheet's own module, not in a normal module
Private Sub Worksheet_Change(ByVal Target As Range)
    If Intersect(Target, Me.Range("A2:A500")) Is Nothing Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub

    If IsEmpty(Target.Value) Then Exit Sub                       ' the cell was cleared
    If Not IsEmpty(Target.Offset(0, 1).Value) Then Exit Sub      ' keep an existing value or formula

    On Error GoTo WriteFailed
    Application.EnableEvents = False
    Target.Offset(0, 1).Value = Now
    Application.EnableEvents = True
    Exit Sub

WriteFailed:
    Application.EnableEvents = True
    MsgBox "Check the timestamp cell: " & Err.Description
End Sub`, html: '<p>On a practice sheet, enter one value at a time in A2:A500. The macro writes the date and time in the empty cell to its right, the first time only. It does nothing if you clear a cell, edit several cells at once or the right-hand cell already has something in it, and it doesn’t run when formulas recalculate. Save the workbook as .xlsm, and turn events off before a macro changes a cell. Otherwise its own change starts the event again.</p>' },
  ],
  points: { h: 'Before you give it to someone else', items: [
    ['Test the cases that fail','<p>Run it on an empty sheet, with a missing sheet and with text where a number should be. Then check that Excel still responds normally.</p>'],
    ['Events have stopped working','<p>A macro probably stopped while <code>EnableEvents</code> was False. Open the Immediate window in the editor, type <code>Application.EnableEvents = True</code> and press Enter.</p>'],
    ['It works on Windows but not on a Mac','<p>Excel for Mac runs in a sandbox, so macros may need permission to open or save files. Windows components such as Outlook automation and ActiveX controls aren’t available.</p>'],
  ]},
  compat: 'Arrays, collections, error handling and worksheet events work in Excel for Windows and Mac. The examples on this page avoid Windows-only components.',
  practiceIntro: 'Choose the best answer.',
  tasks: [
    { q:'A macro changes 20,000 cells one at a time and is slow. What helps most?', choices:['A shorter macro name','Reading the range into an array and writing it back once','More MsgBox lines'], correct:1, hint:'What is the slow part?', why:'You replace 40,000 separate reads and writes with two.' },
    { q:'data = Range("A2:A10").Value. How do you get the first value?', choices:['data(1, 1)','data(0)','data(1)'], correct:0, hint:'It has rows and columns.', why:'An array from a range has two dimensions and starts at 1.' },
    { q:'Events were on before the macro started. Why must the clean-up section turn them back on?', choices:['It makes the macro run twice','Otherwise events stay off after the macro ends','It saves the file'], correct:1, hint:'Does Excel reset it for you?', why:'The setting stays as it was until some code changes it or you restart Excel.' },
    { q:'After Resume CleanUp, what does Err.Number contain?', choices:['The number of the last error','0','The line number'], correct:1, hint:'Resume ends the error handling.', why:'That is why the example uses its own variable to remember the failure.' },
    { q:'Where does Worksheet_Change have to go?', choices:['In a normal module','In the module of that worksheet','In a cell'], correct:1, hint:'Which object does the event belong to?', why:'In a normal module, Excel never calls it.' },
    { q:'Which part of a macro is likely to fail on a Mac?', choices:['A For loop','CreateObject("Scripting.Dictionary")','Range("A1").Value'], correct:1, hint:'Which one depends on Windows?', why:'Use a Collection if the file has to work on both.' },
  ],
  goals: ['Read a range into an array and write it back','Add a clean-up section to a macro','Explain why EnableEvents matters','List what to test before sharing a macro'],
};

export const VBAREPORT = {
  slug: 'automate-monthly-report', zh: 'P5-03',
  title: 'Automate a monthly report in Excel with VBA',
  h1: 'Project: refresh, check and export a monthly report with one click',
  desc: 'Build an Excel macro that refreshes data, checks the report, exports a PDF and records each run, with error handling and a button people can understand.',
  tldr: 'Let Power Query clean, let PivotTables summarize, and let VBA press the buttons: refresh, check, export and record.',
  intro: 'A good report macro is short. If the macro also cleans the data, every small change in the source means changing code. Give each tool the part it does best.',
  choose: { h: 'Divide the work', head: ['Stage','Tool','Finished when'], rows: [
    ['Input','A fixed folder and file name','Anyone can find and replace the file'],['Clean','Power Query','A refresh needs no manual steps'],['Summarize','PivotTable or formulas','The Report sheet updates by itself'],
    ['Check and deliver','VBA','There is a PDF and a line in the log']]},
  sections: [
    { id: 'setup', h: 'Set up the workbook', html: '<ol><li>Create a sheet called <code>Report</code> with the summary you want to export.</li><li>In the Report sheet, put the grand total in a cell and name that cell <code>ReportTotal</code>.</li><li>Create a sheet called <code>Log</code> with the headers Time, Result and File.</li><li>For each query, open its properties and turn off <strong>Enable background refresh</strong> if the option is there. With background refresh off, the macro waits for each query to finish before it continues. That alone doesn’t prove the data is current, so the macro also checks the result.</li><li>Save a local copy as .xlsm and put the macro in a module of this workbook. Give <code>ReportTotal</code> workbook scope.</li></ol>' },
    { id: 'macro', h: 'The macro', code: `Option Explicit

Sub ExportMonthlyReport()
    Dim pdfPath As String
    Dim failed As Boolean
    Dim message As String

    On Error GoTo HandleError
    If ThisWorkbook.Path = "" Then Err.Raise vbObjectError + 3, , "Save the workbook first."

    ' 1. Refresh queries and PivotTables
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    ThisWorkbook.RefreshAll              ' again, for PivotTables that use the new query results
    Application.CalculateUntilAsyncQueriesDone
    Application.Calculate

    ' 2. Check the result before anyone sees it
    If Not IsNumeric(ThisWorkbook.Names("ReportTotal").RefersToRange.Value) Then
        Err.Raise vbObjectError + 1, , "The report total is not a number."
    End If
    If ThisWorkbook.Names("ReportTotal").RefersToRange.Value = 0 Then
        Err.Raise vbObjectError + 2, , "The report total is zero."
    End If

    ' 3. Export the PDF next to the workbook
    pdfPath = ThisWorkbook.Path & Application.PathSeparator & _
              "Report_" & Format(Now, "yyyy-mm-dd_hhnn") & ".pdf"
    EnsureFileDoesNotExist pdfPath
    ThisWorkbook.Worksheets("Report").ExportAsFixedFormat _
        Type:=xlTypePDF, Filename:=pdfPath

    message = "Saved " & pdfPath

CleanUp:
    On Error GoTo 0                      ' an error from here on must not jump back
    MsgBox message, IIf(failed, vbCritical, vbInformation)
    WriteLog IIf(failed, "FAILED: " & message, "OK"), pdfPath
    Exit Sub

HandleError:
    failed = True
    message = Err.Description
    Resume CleanUp
End Sub

Private Sub WriteLog(result As String, filePath As String)
    Dim nextRow As Long
    With ThisWorkbook.Worksheets("Log")
        nextRow = Application.Max(.Cells(.Rows.Count, 1).End(xlUp).Row, _
                                  .Cells(.Rows.Count, 2).End(xlUp).Row, _
                                  .Cells(.Rows.Count, 3).End(xlUp).Row) + 1
        If nextRow > .Rows.Count Then Err.Raise vbObjectError + 7, , "The log is full."
        .Cells(nextRow, 1).Value = Now
        .Cells(nextRow, 2).Value = result
        .Cells(nextRow, 3).Value = filePath
    End With
End Sub

Private Sub EnsureFileDoesNotExist(filePath As String)
    Dim hit As String
    Dim errCode As Long
    Dim errText As String

    On Error Resume Next
    Err.Clear
    hit = Dir(filePath)
    errCode = Err.Number
    errText = Err.Description
    On Error GoTo 0

    If errCode <> 0 Then
        Err.Raise vbObjectError + 8, , _
            "Could not check whether the PDF already exists (" & errCode & ": " & errText & ")."
    End If
    If Len(hit) > 0 Then
        Err.Raise vbObjectError + 6, , "That PDF already exists."
    End If
End Sub`, html: '<p>Test it on a copy of the workbook first, because it writes files and refreshes data. The order matters. The check runs before the export, so a failed refresh doesn’t produce a PDF full of zeros. The file name includes the time, so an earlier PDF is never overwritten, and the macro stops if it cannot verify whether that file already exists. The macro tries to log both outcomes, after it shows the message. If the Log sheet is missing or protected, you get a second error, and you need to save the workbook to keep each log line.</p>' },
    { id: 'button', h: 'Add a button', html: '<p>Choose <strong>Insert &gt; Shapes</strong>, draw a rectangle on the Report sheet and type “Update and export report”. Right-click it, choose <strong>Assign Macro</strong> and select <code>ExportMonthlyReport</code>. In the shape’s properties, turn off printing so that the button doesn’t appear in the PDF.</p>' },
  ],
  points: { h: 'Before you hand it over', items: [
    ['The PDF contains last month’s numbers','<p>The export ran before the refresh finished, or a PivotTable was refreshed before its query. Check every query for errors, check the background refresh setting of each one, and keep the second <code>RefreshAll</code>. A nonzero total doesn’t prove the data is fresh, so compare the dates in the report with the dates in the source file.</p>'],
    ['The export fails on a Mac','<p>Excel for Mac may ask for permission to save in a folder. Allow it, and keep the workbook in a normal folder, not in an email attachment.</p>'],
    ['The workbook has never been saved','<p><code>ThisWorkbook.Path</code> is empty until you save the file, so the macro stops and asks you to save first. If the file is in OneDrive, the path can be a web address and the export can fail. Try it with a local copy first.</p>'],
  ]},
  compat: 'RefreshAll and PDF export are available in Excel for Windows and Mac. Test the whole process on the computer where the report will run, because saved locations and query sources differ.',
  practiceIntro: 'Choose the best answer.',
  tasks: [
    { q:'The source file has a new column that should be ignored. Where should you handle that?', choices:['In the VBA macro','In Power Query','In the PDF'], correct:1, hint:'Which tool is responsible for cleaning?', why:'If cleaning stays in Power Query, the macro doesn’t change.' },
    { q:'Why does the macro check the total before it exports?', choices:['To make the PDF smaller','To avoid sending an empty or broken report','To speed up the refresh'], correct:1, hint:'What happens if the refresh brings in nothing?', why:'An error message is better than a report full of zeros.' },
    { q:'What is the log for?', choices:['Seeing when the report ran and whether it worked','Storing the source data','Undoing the macro'], correct:0, hint:'Think about a question you will get next month.', why:'It answers “When did this last work?” without guessing.' },
    { q:'Which button label is best?', choices:['Run','Macro1','Update and export report'], correct:2, hint:'Imagine you have never seen the file.', why:'It tells people what will happen.' },
    { q:'The PDF shows old data. What should you check first?', choices:['The page margins','Whether the refresh finishes before the export','The font'], correct:1, hint:'Look at the order of the steps.', why:'A query that refreshes in the background lets the macro continue too early.' },
  ],
  goals: ['Assign each stage of a report to a tool','Add a check that stops a bad report','Write a log entry for success and failure','Create a button with a clear label'],
};

export const CHALLENGE = {
  slug: 'excel-practice-challenges', zh: 'P5-04',
  title: 'Excel practice problems: choose the right tool',
  h1: 'Final challenge: choose the right Excel tool, then solve it',
  desc: 'Test your Excel skills on one employee table: dates, IFS, SUMIFS, lookups and FILTER, plus questions on when to use a PivotTable, Power Query or VBA.',
  tldr: 'Before you type, spend 30 seconds deciding which tool fits. That decision saves more time than any shortcut.',
  intro: 'This lesson brings the course together. The formulas are not new. The harder part, and the part you need at work, is knowing which tool to use.',
  choose: { h: 'What kind of question is it?', head: ['The question is about','Start with'], rows: [
    ['A value for each row','A formula'],['Finding one matching value','XLOOKUP, or INDEX + MATCH'],['Totals for many groups','A PivotTable'],['The same cleaning every month','Power Query'],['A list that updates itself','FILTER, SORT, UNIQUE'],['Steps you repeat by clicking','VBA'],['Several related tables with shared measures','The Data Model or Power BI']]},
  sections: [{ id: 'projects', h: 'Three projects to build', html: `<h3>1. Order list with prices</h3><p>Create an Orders table with a product code and a quantity, and a Products table with the code, name and price. Use <code>XLOOKUP</code> to bring in the name and price, then calculate the total per order. <strong>Done when:</strong> a new product in the Products table is found without changing a formula.</p>
<h3>2. Live sales overview</h3><p>From a Sales table, list each rep once with <code>UNIQUE</code>, add their total with <code>SUMIFS</code> and rank them with <code>RANK</code>. Highlight the top rep with conditional formatting. <strong>Done when:</strong> a small sale updates that rep’s total, and a sale big enough to put another rep first moves the rank and the highlight together.</p>
<h3>3. Monthly report</h3><p>Import a CSV with Power Query, summarize it in a PivotTable and export the result with the macro from the previous lesson. <strong>Done when:</strong> you can replace the CSV with next month’s, check the period and total yourself, and press one button to export a PDF under a new name.</p>` }],
  points: { h: 'How to check your own work', items: [
    ['Recalculate one row by hand','<p>Pick a row with an unusual value and work it out on paper. If it matches, that row is right. Also check the first and last rows and each cut-off.</p>'],
    ['Compare two totals','<p>After a refresh, an unfiltered PivotTable grand total (set to Sum) should equal the <code>SUM</code> of the same source column. If it doesn’t, check filters, the source range, the refresh and the summary function. Matching totals can still hide numbers stored as text.</p>'],
    ['Change something','<p>On a copy, add a test row with a known amount, change its date, then delete only that row. Refresh if needed and check each total.</p>'],
  ]},
  compat: 'The last formula question uses FILTER, which needs Excel 2021 or later, or Microsoft 365. The others work in Excel 2019 and later. Projects 1 and 2 use XLOOKUP and UNIQUE, which also need Excel 2021 or later, or Microsoft 365.',
  practiceIntro: 'Paste the table into A1 of a blank sheet. Check that =COUNT(D2:D9) returns 8; if not, convert the text dates to real dates before you try the formulas. You can also type your answers below.',
  data: { caption: 'Employees', head: ['ID','Name','Department','Start date','Salary','Score'], rows: [
    ['E001','Emma','Sales','2019-03-15',55000,88],['E002','Liam','Finance','2021-07-01',48000,72],['E003','Sofia','Sales','2016-11-20',68000,95],['E004','Noah','HR','2023-01-10',42000,65],
    ['E005','Maya','IT','2018-05-28',75000,91],['E006','Owen','Finance','2020-09-01',52000,79],['E007','Zoe','Sales','2015-04-12',82000,98],['E008','Ivan','IT','2022-08-15',63000,84]]},
  tasks: [
    { q:'How many complete years had Emma (row 2) worked here on March 31, 2026?', hint:'DATEDIF with DATE for the end date.', a:['=DATEDIF(D2,DATE(2026,3,31),"Y")'], result:7, why:'She started on March 15, 2019, so her seventh anniversary was two weeks earlier.' },
    { q:'Show Emma’s salary band: “Senior” for 70000 or more, “Mid” for 50000 or more, otherwise “Junior”. Use IFS.', hint:'Highest cut-off first, TRUE last.', a:['=IFS(E2>=70000,"Senior",E2>=50000,"Mid",TRUE,"Junior")','=IFS(E2<50000,"Junior",E2<70000,"Mid",TRUE,"Senior")'], result:'Mid', why:'55,000 fails the first test and passes the second.' },
    { q:'What is the total salary for Sales?', hint:'One condition.', a:['=SUMIF(C2:C9,"Sales",E2:E9)','=SUMIFS(E2:E9,C2:C9,"Sales")'], result:205000, why:'If you needed every department, a PivotTable would be faster.' },
    { q:'What is the average score in IT?', hint:'Same pattern, different calculation.', a:['=AVERAGEIF(C2:C9,"IT",F2:F9)','=AVERAGEIFS(F2:F9,C2:C9,"IT")'], result:87.5, why:'Maya scored 91 and Ivan 84.' },
    { q:'How many people started before January 1, 2020?', hint:'Join "<" to a DATE with &.', a:['=COUNTIF(D2:D9,"<"&DATE(2020,1,1))','=COUNTIFS(D2:D9,"<"&DATE(2020,1,1))'], result:4, why:'Emma, Sofia, Maya and Zoe.' },
    { q:'Find the name for ID E005 with INDEX and MATCH.', hint:'MATCH finds the position in column A.', a:['=INDEX(B2:B9,MATCH("E005",A2:A9,0))'], result:'Maya', why:'This version also works in older versions of Excel.' },
    { q:'List the names of everyone with a score of 90 or more. Show “None” if there is nobody.', hint:'Return column B, test column F.', a:['=FILTER(B2:B9,F2:F9>=90,"None")'], names:['Sofia','Maya','Zoe'], why:'The list updates when a score changes.' },
    { q:'Which tool lets your manager see total salary by department and start year, then rearrange the groups by dragging fields, without rewriting formulas or code?', choices:['SUMIFS formulas','A PivotTable','VBA'], correct:1, hint:'Two groupings, and the question may change.', why:'You can drag fields around instead of rewriting formulas.' },
    { q:'Each month, ten branches send separate CSV files with the same columns. Which tool can combine the files from one folder and repeat the same cleaning when you refresh?', choices:['Copy and paste','Power Query','XLOOKUP'], correct:1, hint:'It repeats.', why:'Build the steps once and refresh them every month.' },
    { q:'Which tool can automate exporting the same three updated sheets to PDF each Friday?', choices:['VBA','Data validation','Goal Seek'], correct:0, hint:'You are repeating clicks, not calculations.', why:'This is a fixed sequence of actions, which is what macros do well.' },
  ],
  goals: ['Say which tool you would use before you start','Solve the formula questions without looking at the hints','Build at least one of the three projects','Check a result in a second way'],
};
