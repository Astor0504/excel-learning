// English lesson content. Text fields may contain inline HTML; formulas are plain text (escaped at build time).
// `result` is the value the first listed answer returns on the practice table - checked by scripts/en/verify.py.
import { SHORTCUTS, COUNTIF, PIVOT, CONDFMT, VALIDATION } from './batch1.mjs';
import { TEXTDATE, CHARTS, TABLES, PROTECT, ARRAYS } from './batch2.mjs';
import { LETLAMBDA, WHATIF, POWERQUERY, DATAMODEL, VBABASICS, VBANEXT, VBAREPORT, CHALLENGE } from './batch3.mjs';

const [BASICS, LOGIC, LOOKUP] = [
{
  slug: 'sum-average-count', zh: 'P1-02',
  title: 'SUM, AVERAGE, COUNT and LARGE in Excel',
  h1: 'Basic Excel functions: totals, averages, counts and top values',
  desc: 'Learn when to use SUM, AVERAGE, COUNT, COUNTA, MAX, LARGE and MEDIAN in Excel, with a small sales table and 8 practice problems you can check on the page.',
  tldr: 'Decide whether you need a total, an average, a count or a ranking. Once that is clear, the function picks itself.',
  intro: 'You don’t need to memorize a list of functions. Start with the question your report has to answer, then choose the function that answers it.',
  choose: { h: 'Match the question to the function', head: ['What you want to know','Function','Watch out for'], rows: [
    ['The total','SUM','Ignores text and blank cells in a range'],
    ['The average','AVERAGE','Skips blanks and text, but includes zeros'],
    ['How many entries there are','COUNT / COUNTA','COUNT counts numbers only; COUNTA counts every non-empty cell'],
    ['The highest, lowest or Nth value','MAX / MIN / LARGE / SMALL','Use LARGE or SMALL as soon as the question is about rank'],
    ['A typical value when there are outliers','MEDIAN','Often fairer than an average for salaries, house prices and bonuses'],
  ]},
  code: { h: 'The formulas side by side', text: `# Column A = sales rep, column B = amount, headers in row 1
# Enter these formulas in D2:D7, not in A or B, so they don’t count themselves
=SUM(B:B)              # total sales
=AVERAGE(B2:B100)      # average sale
=COUNT(B:B)            # number of sales amounts
=COUNTA(A:A)-1         # number of names, minus the header
=MAX(B:B)              # largest sale
=LARGE(B:B,3)          # third-largest sale` },
  points: { h: 'Three things people mix up', items: [
    ['COUNT or COUNTA?', '<p><code>COUNT</code> only counts numbers (dates are numbers too). <code>COUNTA</code> counts any cell that isn’t empty, including text and formulas that return an empty string. Use <code>COUNT</code> for “how many amounts were entered?” and <code>COUNTA</code> for “how many entries are on the list?” It equals the number of people only if each person appears once.</p>'],
    ['How AVERAGE treats zeros, blanks and text', `<div class="table-scroll"><table><thead><tr><th>Cell contains</th><th>COUNT</th><th>COUNTA</th><th>AVERAGE</th></tr></thead><tbody><tr><td>120000</td><td>Counted</td><td>Counted</td><td>Included</td></tr><tr><td>0</td><td>Counted</td><td>Counted</td><td>Included</td></tr><tr><td>(blank)</td><td>Skipped</td><td>Skipped</td><td>Skipped</td></tr><tr><td>TBD</td><td>Skipped</td><td>Counted</td><td>Skipped</td></tr></tbody></table></div><p>For the values 120000, 0, blank, TBD and 95000, <code>AVERAGE</code> calculates (120000 + 0 + 95000) ÷ 3, or about 71,667 when shown with no decimal places. A zero is a real value, so it pulls the average down. A blank doesn’t.</p>`],
    ['MAX or LARGE?', '<p><code>MAX</code> gives you first place and nothing else. <code>LARGE(range, 3)</code> gives you third place. <code>MIN</code> and <code>SMALL</code> work the same way from the bottom.</p>'],
  ]},
  shortcuts: [['AutoSum','Alt + =','⌘ + Shift + T'],['Fill down','Ctrl + D','⌘ + D or Control + D'],['Enter the same thing in all selected cells','Ctrl + Enter','⌘ + Return or Control + Return']],
  compat: 'Every function in this lesson works in all current versions of Excel and in Google Sheets.',
  data: { caption: 'Monthly sales by rep', head: ['Rep','Jan','Feb','Mar','Apr','May','Jun'], rows: [
    ['Emma',42000,38000,51000,47000,55000,60000],['Liam',35000,41000,39000,43000,40000,38000],['Sofia',58000,62000,57000,65000,70000,68000],['Noah',29000,33000,31000,28000,35000,37000],['Maya',47000,45000,50000,52000,49000,53000]]},
  tasks: [
    { q:'Find the total sales for January.', hint:'You want everything in column B added up.', a:['=SUM(B2:B6)','=SUM(B1:B6)','=SUM(B:B)'], result:211000, why:'SUM adds every number in the range.' },
    { q:'Find the average January sales per rep.', hint:'Same range, different question.', a:['=AVERAGE(B2:B6)','=AVERAGE(B1:B6)','=AVERAGE(B:B)','=SUM(B2:B6)/COUNT(B2:B6)'], result:42200, why:'AVERAGE is the total divided by the number of numeric cells: 211,000 ÷ 5.' },
    { q:'Find the highest January figure.', hint:'You only need first place.', a:['=MAX(B2:B6)','=LARGE(B2:B6,1)','=MAX(B:B)'], result:58000, why:'MAX returns the largest value in the range.' },
    { q:'Find the lowest January figure.', hint:'The opposite of the last one.', a:['=MIN(B2:B6)','=SMALL(B2:B6,1)','=MIN(B:B)'], result:29000, why:'MIN returns the smallest value in the range.' },
    { q:'Count the reps by using the names in column A.', hint:'Names are text, so COUNT would return 0.', a:['=COUNTA(A2:A6)','=COUNTA(A:A)-1','=COUNTA(A1:A6)-1'], result:5, why:'COUNTA counts every cell that isn’t empty, including text.' },
    { q:'Count how many January amounts are numbers.', hint:'This should ignore text such as “TBD”.', a:['=COUNT(B2:B6)','=COUNT(B:B)'], result:5, why:'COUNT looks at numbers only. Change one amount to “TBD” and the result drops to 4.' },
    { q:'Find the second-highest January figure.', hint:'The second argument is the rank.', a:['=LARGE(B2:B6,2)','=LARGE(B:B,2)'], result:47000, why:'LARGE(range, 2) returns second place. MAX can’t do that.' },
    { q:'Find the median January figure.', hint:'Sort the values and take the middle one.', a:['=MEDIAN(B2:B6)','=MEDIAN(B:B)'], result:42000, why:'MEDIAN returns the middle value after sorting (with an even count, the average of the two middle values), so one exceptional result has little effect on it.' },
  ],
  goals: ['Explain the difference between COUNT and COUNTA','Predict how AVERAGE treats zeros, blanks and text','Choose between MAX and LARGE','Say when MEDIAN is a better choice than AVERAGE'],
},
{
  slug: 'if-ifs-switch', zh: 'P1-03',
  title: 'IF, IFS, AND, OR and SWITCH in Excel',
  h1: 'Conditional logic in Excel: IF, IFS, AND, OR and SWITCH',
  desc: 'Choose the right Excel logic function for yes/no checks, score bands, combined conditions and fixed codes. Includes clear examples and 8 practice problems.',
  tldr: 'Use IF for one yes/no question, IFS for score bands, AND or OR to combine tests, and SWITCH to turn one fixed value into another.',
  intro: 'Logic functions let each row decide what it should show. Before you type anything, work out which kind of decision you are making.',
  choose: { h: 'Four kinds of decisions', head: ['What you are checking','Function','Remember'], rows: [
    ['One condition that is true or false','IF','If this, then that, otherwise something else'],
    ['Several cut-offs for the same value','IFS','Tests in order and uses the result of the first TRUE test'],
    ['More than one condition at once','AND / OR','AND needs every test to pass; OR needs at least one'],
    ['A fixed value that maps to a fixed result','SWITCH','Good for department codes, status codes and month numbers'],
  ]},
  code: { h: 'The syntax', text: `# One condition (here B2 is a score)
=IF(B2>=60,"Pass","Fail")

# Several cut-offs, highest first
=IFS(B2>=90,"A",B2>=80,"B",B2>=70,"C",TRUE,"F")

# Combined conditions, wrapped in IF
# For AND, B2 and C2 are scores. For OR, D2 is a member status and E2 is spending.
=IF(AND(B2>=60,C2>=60),"Passed both","Retake")
=IF(OR(D2="VIP",E2>10000),"Discount","Full price")

# Fixed values (here B2 is a department name)
=SWITCH(B2,"Sales","SLS","Finance","FIN","IT","IT","Other")` },
  points: { h: 'Three things people mix up', items: [
    ['The order of conditions in IFS', '<p><code>IFS</code> uses the first TRUE condition to choose the result. If you test <code>B2&gt;=70</code> before <code>B2&gt;=90</code>, a score of 95 gets a C. Start with the strictest cut-off.</p><p>Take a score of 85 with the formula above. <code>85&gt;=90</code> is FALSE, so Excel moves on. <code>85&gt;=80</code> is TRUE, so the result is B, even though 85 also meets the 70 cut-off.</p>'],
    ['What TRUE does at the end of IFS', '<p>The final <code>TRUE</code> means “everything else”. Without it, a value that matches none of the conditions returns <code>#N/A</code>. In <code>SWITCH</code>, a last value on its own does the same job.</p>'],
    ['SWITCH matches exact values', '<p><code>SWITCH</code> is tidy for “Sales becomes SLS”. For ranges such as “90 or more”, use <code>IFS</code>.</p>'],
  ]},
  compat: 'IF, AND and OR work everywhere. IFS and SWITCH need Excel 2019 or later, or Microsoft 365; both also work in Google Sheets. In Excel 2016 and earlier, use nested IF instead.',
  data: { caption: 'Employee reviews', head: ['Name','Department','Salary','Score','Days present'], rows: [
    ['Emma','Sales',55000,88,22],['Liam','Finance',48000,72,20],['Sofia','Sales',68000,95,23],['Noah','HR',42000,65,18],['Maya','IT',75000,91,22],['Owen','Finance',52000,79,21]]},
  tasks: [
    { q:'For Emma (row 2), show “Good” if the score is 80 or more, otherwise “Needs work”.', hint:'IF(test, value if true, value if false)', a:['=IF(D2>=80,"Good","Needs work")','=IF(D2<80,"Needs work","Good")'], result:'Good', why:'Emma scored 88, so the test is TRUE and IF returns the first result.' },
    { q:'For Emma, show “High” if the salary is 60000 or more, otherwise “Standard”.', hint:'Same shape as before, using column C.', a:['=IF(C2>=60000,"High","Standard")','=IF(C2<60000,"Standard","High")'], result:'Standard', why:'55,000 is below the cut-off, so IF returns the second result.' },
    { q:'Grade Emma’s score with IFS: 90 or more is “A”, at least 75 but below 90 is “B”, and below 75 is “C”.', hint:'Put the highest cut-off first and finish with TRUE.', a:['=IFS(D2>=90,"A",D2>=75,"B",TRUE,"C")','=IFS(D2<75,"C",D2<90,"B",TRUE,"A")'], result:'B', why:'88 fails the first test and passes the second, so IFS stops at B.' },
    { q:'Write the same grading rule with nested IF.', hint:'The second IF goes where the “otherwise” value would be.', a:['=IF(D2>=90,"A",IF(D2>=75,"B","C"))'], result:'B', why:'This version also works in Excel 2016 and earlier.' },
    { q:'Show “Star” if Emma was present 22 days or more and scored 80 or more, otherwise “Standard”.', hint:'Both tests have to pass.', a:['=IF(AND(E2>=22,D2>=80),"Star","Standard")','=IF(AND(D2>=80,E2>=22),"Star","Standard")'], result:'Star', why:'AND is TRUE only when every test inside it is TRUE.' },
    { q:'For Maya (row 6), show “Review” if the department is Sales or the score is 90 or more, otherwise “Standard”.', hint:'One passing test is enough.', a:['=IF(OR(B6="Sales",D6>=90),"Review","Standard")','=IF(OR(D6>=90,B6="Sales"),"Review","Standard")'], result:'Review', why:'Maya isn’t in Sales, but a score of 91 is enough for OR.' },
    { q:'Use IFS to calculate Emma’s bonus: 10% of salary for a score of 90 or more, 5% for a score of at least 75 but below 90, and 0 otherwise.', hint:'The results can be calculations such as C2*10%.', a:['=IFS(D2>=90,C2*10%,D2>=75,C2*5%,TRUE,0)','=IFS(D2>=90,C2*0.1,D2>=75,C2*0.05,TRUE,0)','=C2*IFS(D2>=90,10%,D2>=75,5%,TRUE,0)','=IFS(D2>=90,10%,D2>=75,5%,TRUE,0)*C2'], result:2750, why:'88 falls in the second band, so the result is 55,000 × 5%.' },
    { q:'Use SWITCH to turn Emma’s department into a code: Sales is “SLS”, Finance is “FIN”, anything else is “Other”.', hint:'SWITCH(value, match 1, result 1, match 2, result 2, default)', a:['=SWITCH(B2,"Sales","SLS","Finance","FIN","Other")','=SWITCH(B2,"Finance","FIN","Sales","SLS","Other")'], result:'SLS', why:'SWITCH compares B2 with each listed value and uses the last value if nothing matches.' },
  ],
  goals: ['Write an IF formula for a yes/no check','Grade a score with IFS and explain the final TRUE','Combine conditions with AND and OR','Map fixed values with SWITCH'],
},
{
  slug: 'xlookup-vlookup-index-match', zh: 'P2-02',
  title: 'XLOOKUP vs VLOOKUP vs INDEX MATCH in Excel',
  h1: 'Excel lookups: XLOOKUP, VLOOKUP and INDEX + MATCH',
  desc: 'See when to use XLOOKUP, VLOOKUP or INDEX + MATCH, how to avoid wrong matches and #N/A errors, then practice with 10 problems on a product table.',
  tldr: 'Use XLOOKUP if your version has it. Know INDEX + MATCH for older versions, and learn enough VLOOKUP to fix the workbooks you inherit.',
  intro: 'Every lookup answers four questions. What are you looking for? Which column should Excel search? Which column holds the answer? What should appear if there is no match?',
  choose: { h: 'Which lookup should you use?', head: ['Your situation','Use','Why'], rows: [
    ['Microsoft 365, or Excel 2021 and later','XLOOKUP','You select the search and return columns directly, so there is nothing to count'],
    ['An older version, or a file shared with people who have one','INDEX + MATCH','Works in every version and can return a column to the left'],
    ['A workbook that already uses VLOOKUP','VLOOKUP','For IDs and codes, check that the last argument is FALSE or 0. Approximate match is right only for sorted bands, such as tax brackets'],
    ['A missing match would break the report','XLOOKUP’s fourth argument, or IFERROR','Readers see a useful message instead of #N/A'],
  ]},
  code: { h: 'The same lookup, three ways', text: `# For these formulas, paste the practice table into A1 of a sheet named Products.
# On another sheet, put P003 in A2 and enter each formula in its own cell in column B.
# XLOOKUP(what, where to look, what to return, if not found)
=XLOOKUP(A2,Products!A:A,Products!B:B,"Not found")

# MATCH finds the position, INDEX returns the value there
=INDEX(Products!B:B,MATCH(A2,Products!A:A,0))

# VLOOKUP searches the first column and returns the 2nd
=VLOOKUP(A2,Products!A:E,2,FALSE)

# A friendly message in older versions
=IFERROR(VLOOKUP(A2,Products!A:E,2,FALSE),"Not found")` },
  points: { h: 'Three mistakes that return the wrong answer', items: [
    ['Leaving out VLOOKUP’s last argument', '<p>If you leave it out, <code>VLOOKUP</code> uses approximate match and expects sorted data. On an unsorted list it can return the wrong row without any error. For product codes, employee IDs and customer numbers, always end with <code>FALSE</code> or <code>0</code>.</p>'],
    ['Counting columns by hand', '<p>In <code>=VLOOKUP(A2,A:E,4,FALSE)</code>, the 4 is typed in. If someone inserts a column inside the table, the formula may still work but return the wrong field. <code>XLOOKUP</code> and <code>INDEX</code> + <code>MATCH</code> refer to the column itself, so they adjust.</p>'],
    ['Looking to the left with VLOOKUP', '<p><code>VLOOKUP</code> can return the first column of its lookup range or any column to the right of it. It can’t return a column to the left of that range. If you know the product name and need the code beside it on the left, use <code>XLOOKUP</code> or <code>INDEX</code> + <code>MATCH</code>.</p>'],
  ]},
  shortcuts: [['Jump to the edge of the data','Ctrl + arrow key','⌘ + arrow key'],['While editing a formula, cycle a reference through A1, $A$1, A$1 and $A1','F4','⌘ + T or F4 (Fn + F4 on many laptops)']],
  compat: 'XLOOKUP needs Excel 2021 or later, or Microsoft 365; it also works in Google Sheets. VLOOKUP, INDEX, MATCH and IFERROR work in all current versions of both.',
  data: { caption: 'Product list', head: ['Code','Product','Category','Price','Stock'], rows: [
    ['P001','Wireless mouse','Accessories',19,120],['P002','Mechanical keyboard','Accessories',75,45],['P003','27-inch monitor','Displays',289,18],['P004','USB hub','Accessories',12,200],['P005','Webcam','Accessories',49,63],['P006','Headset','Audio',25,85]]},
  tasks: [
    { q:'Use XLOOKUP to find the product name for P003. Show “Not found” if there is no match.', hint:'XLOOKUP(what, where to look, what to return, if not found)', a:['=XLOOKUP("P003",A2:A7,B2:B7,"Not found")','=XLOOKUP("P003",A:A,B:B,"Not found")'], result:'27-inch monitor', why:'Excel finds P003 in column A and returns the value from the same row in column B.' },
    { q:'Use XLOOKUP to find the price of P005. Show “Not found” if there is no match.', hint:'Change the code to P005 and return the price from column D.', a:['=XLOOKUP("P005",A2:A7,D2:D7,"Not found")','=XLOOKUP("P005",A:A,D:D,"Not found")'], result:49, why:'You point to column D instead of counting columns.' },
    { q:'Use VLOOKUP to find the product name for P003.', hint:'Search A2:E7 and return the 2nd column. Don’t forget exact match.', a:['=VLOOKUP("P003",A2:E7,2,FALSE)','=VLOOKUP("P003",A2:E7,2,0)','=VLOOKUP("P003",A2:B7,2,FALSE)'], result:'27-inch monitor', why:'The search column has to be the first column of the range. FALSE asks for an exact match.' },
    { q:'Use VLOOKUP to find the price of P005.', hint:'Price is the 4th column of the range.', a:['=VLOOKUP("P005",A2:E7,4,FALSE)','=VLOOKUP("P005",A2:E7,4,0)','=VLOOKUP("P005",A2:D7,4,FALSE)'], result:49, why:'The 4 means the fourth column of A2:E7. It is also the part that breaks when someone inserts a column.' },
    { q:'Use INDEX and MATCH to find the product name for P003.', hint:'MATCH goes inside INDEX and supplies the position.', a:['=INDEX(B2:B7,MATCH("P003",A2:A7,0))','=INDEX(A2:E7,MATCH("P003",A2:A7,0),2)'], result:'27-inch monitor', why:'MATCH returns 3, and INDEX returns the third value in B2:B7.' },
    { q:'Use INDEX and MATCH to find the code for “Mechanical keyboard”.', hint:'This time, search column B and return column A.', a:['=INDEX(A2:A7,MATCH("Mechanical keyboard",B2:B7,0))'], result:'P002', why:'The answer is to the left of the search column, so VLOOKUP can’t do this.' },
    { q:'Look up the name of P999 with XLOOKUP and show “No such product”.', hint:'Use the fourth argument.', a:['=XLOOKUP("P999",A2:A7,B2:B7,"No such product")','=XLOOKUP("P999",A:A,B:B,"No such product")'], result:'No such product', why:'The fourth argument is what XLOOKUP shows when nothing matches.' },
    { q:'Do the same with VLOOKUP and IFERROR.', hint:'Wrap the whole VLOOKUP in IFERROR.', a:['=IFERROR(VLOOKUP("P999",A2:E7,2,FALSE),"No such product")','=IFERROR(VLOOKUP("P999",A2:E7,2,0),"No such product")'], result:'No such product', why:'VLOOKUP returns #N/A and IFERROR replaces it. IFERROR also hides other errors, so get the lookup working first.' },
    { q:'Use MATCH to find the position of “27-inch monitor” in B2:B7.', hint:'Finish with 0 for an exact match.', a:['=MATCH("27-inch monitor",B2:B7,0)'], result:3, why:'MATCH returns the position inside the range (3), not the worksheet row (4).' },
    { q:'Use XLOOKUP to find the code for “Webcam”. Show “Not found” if there is no match.', hint:'XLOOKUP can look left.', a:['=XLOOKUP("Webcam",B2:B7,A2:A7,"Not found")','=XLOOKUP("Webcam",B:B,A:A,"Not found")'], result:'P005', why:'The search and return columns are separate, so their order doesn’t matter.' },
  ],
  goals: ['Find a name and a price with XLOOKUP','Explain where VLOOKUP goes wrong','Look to the left with INDEX and MATCH','Replace #N/A with a message people understand'],
},
];

// Same order as the Chinese course
export const LESSONS = [SHORTCUTS, BASICS, LOGIC, COUNTIF, LOOKUP, PIVOT, CONDFMT, VALIDATION, TEXTDATE, CHARTS, TABLES, PROTECT, ARRAYS,
  LETLAMBDA, WHATIF, POWERQUERY, DATAMODEL, VBABASICS, VBANEXT, VBAREPORT, CHALLENGE];
