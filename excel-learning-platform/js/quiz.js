/**
 * Excel Mastery - Quiz Engine
 * Handles quiz functionality, scoring, and feedback
 */

// ========================================
// Quiz Data
// ========================================

const quizData = {
    beginner: {
        title: 'Beginner Quiz',
        questions: [
            {
                question: 'Which keyboard shortcut opens the Format Cells dialog in Excel?',
                options: ['Ctrl+F', 'Ctrl+1', 'Ctrl+Shift+F', 'Alt+F'],
                correct: 1,
                explanation: 'Ctrl+1 is the keyboard shortcut to open the Format Cells dialog, where you can access all formatting options.'
            },
            {
                question: 'What does the "Merge & Center" feature do?',
                options: [
                    'Copies cell content to multiple cells',
                    'Combines multiple cells into one and centers the content',
                    'Centers text within a single cell',
                    'Merges two spreadsheets together'
                ],
                correct: 1,
                explanation: 'Merge & Center combines the selected cells into one larger cell and centers the content horizontally within it.'
            },
            {
                question: 'To freeze the top row so it stays visible while scrolling, which cell should you select before clicking Freeze Panes?',
                options: ['A1', 'A2', 'B1', 'Any cell in row 1'],
                correct: 1,
                explanation: 'Select cell A2 (or any cell in row 2) before clicking Freeze Panes. Everything above the selected cell will be frozen.'
            },
            {
                question: 'Which button in the Home tab adds a background color to selected cells?',
                options: ['Font Color (A with colored line)', 'Fill Color (paint bucket)', 'Border button', 'Highlight button'],
                correct: 1,
                explanation: 'The Fill Color button (paint bucket icon) is used to add background colors to cells.'
            },
            {
                question: 'If you enter "0.25" in a cell and format it as Percentage, what will be displayed?',
                options: ['0.25%', '25%', '2.5%', '250%'],
                correct: 1,
                explanation: 'When formatted as percentage, Excel multiplies by 100 and adds the % sign. So 0.25 becomes 25%.'
            },
            {
                question: 'What is the keyboard shortcut for Bold text in Excel?',
                options: ['Ctrl+I', 'Ctrl+U', 'Ctrl+B', 'Alt+B'],
                correct: 2,
                explanation: 'Ctrl+B toggles bold formatting on selected cells, just like in most other applications.'
            },
            {
                question: 'Which tab on the ribbon contains the Freeze Panes option?',
                options: ['Home', 'Insert', 'View', 'Data'],
                correct: 2,
                explanation: 'The Freeze Panes option is located in the View tab, under the Window group.'
            },
            {
                question: 'What happens when you press the Delete key on a selected cell?',
                options: ['Deletes the entire row', 'Clears the cell content only', 'Deletes the cell and shifts others', 'Clears content and formatting'],
                correct: 1,
                explanation: 'The Delete key clears only the cell content, leaving formatting intact. Use Clear All to remove everything.'
            },
            {
                question: 'How do you select an entire column in Excel?',
                options: ['Click the column letter header', 'Ctrl+Spacebar', 'Both A and B are correct', 'Double-click any cell in the column'],
                correct: 2,
                explanation: 'You can select an entire column by clicking its letter header or by pressing Ctrl+Spacebar while in that column.'
            },
            {
                question: 'What does the Format Painter tool do?',
                options: ['Changes cell colors randomly', 'Copies formatting from one cell to others', 'Creates a picture of the cell', 'Paints borders around cells'],
                correct: 1,
                explanation: 'Format Painter copies all formatting (fonts, colors, borders) from one cell and applies it to other selected cells.'
            },
            {
                question: 'Which of these is NOT a valid cell alignment option?',
                options: ['Top', 'Middle', 'Bottom', 'Diagonal'],
                correct: 3,
                explanation: 'Vertical alignment options are Top, Middle, and Bottom. Diagonal is a text orientation option, not an alignment.'
            },
            {
                question: 'What is the quickest way to adjust column width to fit the content?',
                options: ['Drag the column border', 'Double-click the column border', 'Right-click and select Width', 'Use Format menu'],
                correct: 1,
                explanation: 'Double-clicking the right border of a column header automatically adjusts the width to fit the widest content.'
            },
            {
                question: 'How do you select multiple non-adjacent cells?',
                options: ['Hold Shift and click', 'Hold Ctrl and click', 'Hold Alt and click', 'Double-click each cell'],
                correct: 1,
                explanation: 'Hold Ctrl while clicking to select multiple cells that are not next to each other.'
            },
            {
                question: 'What does Ctrl+Z do in Excel?',
                options: ['Zooms in', 'Undoes the last action', 'Closes the workbook', 'Opens zoom dialog'],
                correct: 1,
                explanation: 'Ctrl+Z is the universal undo shortcut that reverses your last action in Excel.'
            },
            {
                question: 'Which number format adds thousand separators (commas) to numbers?',
                options: ['Currency', 'Number with commas', 'Accounting', 'All of the above'],
                correct: 3,
                explanation: 'Currency, Number (with Use 1000 Separator checked), and Accounting formats all add thousand separators.'
            },
            {
                question: 'What is the default font in Excel 2016 and later versions?',
                options: ['Arial', 'Times New Roman', 'Calibri', 'Helvetica'],
                correct: 2,
                explanation: 'Calibri has been the default font in Excel since Office 2007.'
            },
            {
                question: 'How do you wrap text within a cell so it displays on multiple lines?',
                options: ['Press Enter while typing', 'Click Wrap Text in Home tab', 'Use Alt+Enter', 'Both B and C work'],
                correct: 3,
                explanation: 'Click Wrap Text to enable automatic wrapping, or use Alt+Enter to manually insert line breaks within a cell.'
            },
            {
                question: 'What happens when you clear a cells formatting but not its content?',
                options: ['Cell becomes empty', 'Content remains, default formatting applied', 'Content is deleted', 'Nothing changes'],
                correct: 1,
                explanation: 'Clearing formatting removes fonts, colors, borders etc. but keeps the data. The cell reverts to default formatting.'
            },
            {
                question: 'Which shortcut selects all cells in the worksheet?',
                options: ['Ctrl+A', 'Ctrl+Shift+End', 'Ctrl+Home', 'Alt+A'],
                correct: 0,
                explanation: 'Ctrl+A selects all cells in the current data region. Press it twice to select the entire worksheet.'
            },
            {
                question: 'What is the maximum number of columns in an Excel worksheet?',
                options: ['256', '1,024', '16,384', '1,048,576'],
                correct: 2,
                explanation: 'Excel worksheets have 16,384 columns (A to XFD) and 1,048,576 rows.'
            }
        ]
    },
    intermediate: {
        title: 'Intermediate Quiz',
        questions: [
            {
                question: 'What is the correct syntax for the SUM function?',
                options: [
                    '=SUM[A1:A10]',
                    '=SUM(A1-A10)',
                    '=SUM(A1:A10)',
                    '=SUM A1:A10'
                ],
                correct: 2,
                explanation: 'The correct syntax uses parentheses and a colon to define the range: =SUM(A1:A10)'
            },
            {
                question: 'In the formula =10+5*2, what is the result?',
                options: ['30', '20', '25', '17'],
                correct: 1,
                explanation: 'Following order of operations, multiplication happens first: 5*2=10, then 10+10=20. Use parentheses =(10+5)*2 to get 30.'
            },
            {
                question: 'What does SUMIF do differently from SUM?',
                options: [
                    'SUMIF adds numbers faster',
                    'SUMIF only adds values that meet a specified condition',
                    'SUMIF can add text values',
                    'SUMIF rounds the result automatically'
                ],
                correct: 1,
                explanation: 'SUMIF adds only the values that match a criteria you specify, like summing sales only for a specific region.'
            },
            {
                question: 'Which feature would you use to create a dropdown list of options in a cell?',
                options: ['Conditional Formatting', 'Data Validation', 'Filter', 'Sort'],
                correct: 1,
                explanation: 'Data Validation with the "List" option creates dropdown lists that restrict cell input to predefined options.'
            },
            {
                question: 'Conditional formatting can automatically do which of the following?',
                options: [
                    'Delete duplicate values',
                    'Sort data alphabetically',
                    'Change cell colors based on values',
                    'Create formulas'
                ],
                correct: 2,
                explanation: 'Conditional formatting changes cell appearance (colors, icons, bars) automatically based on cell values or conditions.'
            },
            {
                question: 'What does the AVERAGE function ignore when calculating?',
                options: [
                    'Cells containing zero',
                    'Text and empty cells',
                    'Negative numbers',
                    'The largest value'
                ],
                correct: 1,
                explanation: 'AVERAGE ignores text and empty cells in its calculation. Cells with 0 are included, which can affect your average.'
            },
            {
                question: 'What is the correct syntax for SUMIF?',
                options: [
                    '=SUMIF(sum_range, criteria, criteria_range)',
                    '=SUMIF(criteria_range, criteria, sum_range)',
                    '=SUMIF(criteria, criteria_range, sum_range)',
                    '=SUMIF(sum_range, criteria_range, criteria)'
                ],
                correct: 1,
                explanation: 'SUMIF syntax is: =SUMIF(range to check, criteria, range to sum). The sum_range is optional and comes last.'
            },
            {
                question: 'Which operator is used for "not equal to" in Excel criteria?',
                options: ['!=', '!==', '<>', '#'],
                correct: 2,
                explanation: 'Excel uses <> for "not equal to". For example, "<>Complete" means not equal to Complete.'
            },
            {
                question: 'What does the COUNT function count?',
                options: ['All cells including empty', 'Only cells with numbers', 'Only cells with text', 'Only non-empty cells'],
                correct: 1,
                explanation: 'COUNT counts only cells containing numbers. Use COUNTA for all non-empty cells or COUNTBLANK for empty cells.'
            },
            {
                question: 'In conditional formatting, what does a "Color Scale" do?',
                options: ['Adds borders in different colors', 'Applies gradient colors based on values', 'Changes text color randomly', 'Creates a color legend'],
                correct: 1,
                explanation: 'Color Scales apply a gradient of colors across cells based on their values, showing relative differences visually.'
            },
            {
                question: 'What is the result of =MAX(5, 10, 3, 8)?',
                options: ['5', '10', '26', '3'],
                correct: 1,
                explanation: 'MAX returns the largest value from the arguments. In this case, 10 is the maximum value.'
            },
            {
                question: 'Which function returns the current date?',
                options: ['=NOW()', '=TODAY()', '=DATE()', '=CURRENT()'],
                correct: 1,
                explanation: 'TODAY() returns the current date. NOW() returns both date and time. DATE() creates a date from year, month, day.'
            },
            {
                question: 'What does COUNTIF do?',
                options: ['Counts all cells in a range', 'Counts cells that meet a specific condition', 'Counts only number cells', 'Counts blank cells'],
                correct: 1,
                explanation: 'COUNTIF counts only the cells that match a specified criterion, like counting how many times "Sales" appears.'
            },
            {
                question: 'How do you enter a formula that references the same cell when copied?',
                options: ['Use relative reference (A1)', 'Use absolute reference ($A$1)', 'Use mixed reference (A$1)', 'Use named ranges only'],
                correct: 1,
                explanation: 'Absolute references with $ signs ($A$1) dont change when the formula is copied to other cells.'
            },
            {
                question: 'What is the result of =IF(10>5, "Yes", "No")?',
                options: ['10', '5', 'Yes', 'No'],
                correct: 2,
                explanation: 'Since 10>5 is TRUE, the IF function returns the value_if_true argument, which is "Yes".'
            },
            {
                question: 'Which function combines text from multiple cells?',
                options: ['COMBINE()', 'CONCATENATE() or CONCAT()', 'MERGE()', 'JOIN()'],
                correct: 1,
                explanation: 'CONCATENATE (older) and CONCAT (newer) functions join text from multiple cells into one cell.'
            },
            {
                question: 'What does the Data Validation "Input Message" do?',
                options: ['Shows an error when invalid data entered', 'Displays a helpful tip when the cell is selected', 'Validates the input format', 'Creates a dropdown list'],
                correct: 1,
                explanation: 'Input Message displays a tooltip when the user selects the cell, providing guidance before data entry.'
            },
            {
                question: 'In conditional formatting, Icon Sets are useful for:',
                options: ['Adding decorative images', 'Showing status or trends with visual indicators', 'Creating custom icons', 'Replacing cell values with icons'],
                correct: 1,
                explanation: 'Icon Sets display arrows, flags, or other symbols to indicate status, trends, or ratings based on cell values.'
            },
            {
                question: 'What happens if SUMIF criteria is just a number like 100?',
                options: ['It sums all numbers', 'It sums cells exactly equal to 100', 'It causes an error', 'It sums cells greater than 100'],
                correct: 1,
                explanation: 'A plain number as criteria means "equal to". Use ">100" for greater than, ">=100" for greater than or equal.'
            },
            {
                question: 'Which function rounds a number to a specified number of digits?',
                options: ['TRIM()', 'ROUND()', 'CUT()', 'FIX()'],
                correct: 1,
                explanation: 'ROUND(number, num_digits) rounds a number. Use ROUNDUP to always round up, ROUNDDOWN to always round down.'
            }
        ]
    },
    advanced: {
        title: 'Advanced Quiz',
        questions: [
            {
                question: 'What is a key advantage of XLOOKUP over VLOOKUP?',
                options: [
                    'XLOOKUP is faster',
                    'XLOOKUP can look to the left (return column can be before lookup column)',
                    'XLOOKUP works with numbers only',
                    'XLOOKUP was available in earlier Excel versions'
                ],
                correct: 1,
                explanation: 'Unlike VLOOKUP which can only return values to the right, XLOOKUP can return values from any column, including those to the left of the lookup column.'
            },
            {
                question: 'In SUMIFS, where does the sum_range argument appear?',
                options: [
                    'Last',
                    'After each criteria pair',
                    'First',
                    'It\'s optional'
                ],
                correct: 2,
                explanation: 'In SUMIFS, the sum_range comes FIRST: =SUMIFS(sum_range, criteria_range1, criteria1, ...). This is opposite to SUMIF where sum_range is last.'
            },
            {
                question: 'In the IFS function, what happens when multiple conditions are TRUE?',
                options: [
                    'All matching values are returned',
                    'An error occurs',
                    'Only the first TRUE condition\'s value is returned',
                    'The last TRUE condition\'s value is returned'
                ],
                correct: 2,
                explanation: 'IFS returns the value for the FIRST condition that evaluates to TRUE and stops checking further conditions. Order matters!'
            },
            {
                question: 'How do you specify a "default" or "else" value in an IFS function?',
                options: [
                    'Use ELSE as the last condition',
                    'Use TRUE as the last condition',
                    'Leave the last value blank',
                    'IFS doesn\'t support default values'
                ],
                correct: 1,
                explanation: 'Use TRUE as the final condition: =IFS(condition1, value1, ..., TRUE, "default"). TRUE always evaluates as true, catching all remaining cases.'
            },
            {
                question: 'What is the result of =AVERAGEIF(A1:A5, ">10") if A1:A5 contains 5, 15, 8, 20, 12?',
                options: ['12', '15.67', '47', '9.4'],
                correct: 1,
                explanation: 'AVERAGEIF averages only values greater than 10: (15+20+12)/3 = 47/3 = 15.67 (rounded). Values 5 and 8 are excluded.'
            },
            {
                question: 'What does the 4th argument in XLOOKUP specify?',
                options: [
                    'The column to search',
                    'The value to return if not found',
                    'Whether to match exactly',
                    'The sort order'
                ],
                correct: 1,
                explanation: 'The 4th argument [if_not_found] specifies what to return when no match is found, avoiding #N/A errors.'
            },
            {
                question: 'How many criteria pairs can SUMIFS handle?',
                options: ['2', '5', '10', 'Up to 127'],
                correct: 3,
                explanation: 'SUMIFS can handle up to 127 criteria pairs (range/criteria), allowing for very complex multi-condition calculations.'
            },
            {
                question: 'What is the difference between SUMIFS and SUMPRODUCT for multiple criteria?',
                options: [
                    'No difference, they work the same',
                    'SUMIFS uses AND logic, SUMPRODUCT can do both AND and OR',
                    'SUMPRODUCT is faster',
                    'SUMIFS is newer and replaces SUMPRODUCT'
                ],
                correct: 1,
                explanation: 'SUMIFS uses AND logic (all conditions must be met). SUMPRODUCT is more flexible and can handle OR logic with + operator.'
            },
            {
                question: 'In XLOOKUP, what does match_mode = -1 do?',
                options: [
                    'Exact match only',
                    'Exact match or next smaller item',
                    'Exact match or next larger item',
                    'Wildcard match'
                ],
                correct: 1,
                explanation: 'Match_mode -1 finds exact match or the next smaller item. Use 1 for next larger, 0 for exact only, 2 for wildcards.'
            },
            {
                question: 'Which function can replace nested IF statements most effectively?',
                options: ['SUMIF', 'IFS', 'CHOOSE', 'SWITCH'],
                correct: 1,
                explanation: 'IFS is specifically designed to replace nested IF statements, making formulas cleaner and easier to read.'
            },
            {
                question: 'What is the result of =COUNTIFS(A:A, "North", B:B, ">1000")?',
                options: [
                    'Counts cells where A="North" OR B>1000',
                    'Counts cells where A="North" AND B>1000',
                    'Returns an error',
                    'Counts all cells in both ranges'
                ],
                correct: 1,
                explanation: 'COUNTIFS uses AND logic - it counts only rows where BOTH conditions are true: A is "North" AND B is greater than 1000.'
            },
            {
                question: 'In AVERAGEIFS, where does the average_range argument appear?',
                options: ['Last', 'First', 'After each criteria', 'It\'s optional'],
                correct: 1,
                explanation: 'Like SUMIFS, AVERAGEIFS puts the average_range FIRST, followed by criteria_range/criteria pairs.'
            },
            {
                question: 'What wildcard character matches any single character in XLOOKUP?',
                options: ['*', '?', '#', '%'],
                correct: 1,
                explanation: 'The question mark ? matches any single character. The asterisk * matches any sequence of characters.'
            },
            {
                question: 'Which formula correctly uses XLOOKUP to return multiple columns?',
                options: [
                    '=XLOOKUP(value, lookup, return1, return2)',
                    '=XLOOKUP(value, lookup, return1:return3)',
                    '=XLOOKUP(value, lookup, return1) & XLOOKUP(value, lookup, return2)',
                    'XLOOKUP cannot return multiple columns'
                ],
                correct: 1,
                explanation: 'XLOOKUP can return multiple columns by specifying a range as the return_array, like B:D instead of just B:B.'
            },
            {
                question: 'What does MAXIFS do?',
                options: [
                    'Returns the maximum of all IFS results',
                    'Returns the maximum value from cells that meet multiple criteria',
                    'Returns TRUE if any value exceeds the max',
                    'Combines MAX and IF functions'
                ],
                correct: 1,
                explanation: 'MAXIFS returns the maximum value among cells specified by a given set of conditions or criteria.'
            },
            {
                question: 'In XLOOKUP, what is the default search_mode?',
                options: [
                    'Search first to last (1)',
                    'Search last to first (-1)',
                    'Binary search ascending (2)',
                    'Binary search descending (-2)'
                ],
                correct: 0,
                explanation: 'By default, XLOOKUP searches from first to last (search_mode = 1). Use -1 to search from last to first.'
            },
            {
                question: 'What happens if you omit the [if_not_found] argument in XLOOKUP and no match is found?',
                options: [
                    'Returns 0',
                    'Returns empty string',
                    'Returns #N/A error',
                    'Returns FALSE'
                ],
                correct: 2,
                explanation: 'Without the if_not_found argument, XLOOKUP returns #N/A when no match is found, similar to VLOOKUP.'
            },
            {
                question: 'Which function pair are the "IFS" versions of MAX and MIN?',
                options: [
                    'MAXIF/MINIF',
                    'MAXIFS/MINIFS',
                    'IFSMAX/IFSMIN',
                    'MAX.IF/MIN.IF'
                ],
                correct: 1,
                explanation: 'MAXIFS and MINIFS return maximum and minimum values from cells that meet multiple criteria.'
            },
            {
                question: 'How does XLOOKUP handle multiple matches by default?',
                options: [
                    'Returns all matches as an array',
                    'Returns the first match found',
                    'Returns the last match found',
                    'Returns an error'
                ],
                correct: 1,
                explanation: 'By default (search_mode = 1), XLOOKUP returns the first match. Use search_mode = -1 to get the last match.'
            },
            {
                question: 'What is the purpose of the FILTER function?',
                options: [
                    'Applies AutoFilter to a range',
                    'Returns an array of values that meet specified criteria',
                    'Removes duplicate values',
                    'Sorts data based on criteria'
                ],
                correct: 1,
                explanation: 'FILTER is a dynamic array function that returns rows/columns from a range that meet specified criteria.'
            }
        ]
    },
    tables: {
        title: 'Tables Quiz',
        questions: [
            {
                question: 'What is the keyboard shortcut to convert a data range into an Excel Table?',
                options: [
                    'Ctrl+T',
                    'Ctrl+Shift+T',
                    'Alt+T',
                    'Ctrl+L'
                ],
                correct: 0,
                explanation: 'Ctrl+T is the keyboard shortcut to create an Excel Table from selected data. Ctrl+L also works as an alternative shortcut.'
            },
            {
                question: 'What happens when you add data directly below an Excel Table?',
                options: [
                    'The data remains outside the table',
                    'Excel asks if you want to include it',
                    'The table automatically expands to include the new data',
                    'An error occurs'
                ],
                correct: 2,
                explanation: 'Excel Tables automatically expand when you add data directly below or to the right of the table. This is one of the key benefits of using tables.'
            },
            {
                question: 'In a structured reference formula, what does [@ColumnName] refer to?',
                options: [
                    'The entire column',
                    'The first cell in the column',
                    'The value in that column for the current row',
                    'The column header'
                ],
                correct: 2,
                explanation: 'The @ symbol in [@ColumnName] refers to the value in that column for the current row. This allows formulas to automatically reference the correct row.'
            },
            {
                question: 'What function does the Total Row in an Excel Table use to calculate sums?',
                options: [
                    'SUM',
                    'SUBTOTAL',
                    'AGGREGATE',
                    'TOTAL'
                ],
                correct: 1,
                explanation: 'The Total Row uses the SUBTOTAL function, which automatically ignores hidden (filtered) rows. This ensures totals always reflect only visible data.'
            },
            {
                question: 'When creating a PivotTable, which area would you use to show categories as row labels?',
                options: [
                    'Values',
                    'Columns',
                    'Filters',
                    'Rows'
                ],
                correct: 3,
                explanation: 'The Rows area displays field values as row labels on the left side of the PivotTable. Columns shows them across the top, Values shows the summarized numbers.'
            },
            {
                question: 'How do you update a PivotTable after the source data has changed?',
                options: [
                    'PivotTables update automatically',
                    'Delete and recreate the PivotTable',
                    'Right-click and select Refresh, or press Alt+F5',
                    'Close and reopen the workbook'
                ],
                correct: 2,
                explanation: 'PivotTables do not update automatically. You need to refresh them manually by right-clicking > Refresh, pressing Alt+F5, or using the Refresh button on the PivotTable Analyze tab.'
            },
            {
                question: 'What is a Slicer in Excel?',
                options: [
                    'A tool to delete rows',
                    'A visual filter for Tables and PivotTables',
                    'A chart type',
                    'A formatting option'
                ],
                correct: 1,
                explanation: 'Slicers are visual filter buttons that make it easy to filter Tables and PivotTables with a single click.'
            },
            {
                question: 'How do you remove an Excel Table but keep the data?',
                options: [
                    'Press Delete',
                    'Use Table Design > Convert to Range',
                    'Clear the formatting',
                    'You cannot remove a table without deleting data'
                ],
                correct: 1,
                explanation: 'Convert to Range removes the table structure while preserving all data and formatting. Find it in the Table Design tab.'
            },
            {
                question: 'What does the Table Style Options "Banded Rows" do?',
                options: [
                    'Adds borders to rows',
                    'Alternates row colors for easier reading',
                    'Highlights selected rows',
                    'Groups rows together'
                ],
                correct: 1,
                explanation: 'Banded Rows alternates the background color of rows (e.g., white and light blue), making it easier to read across wide tables.'
            },
            {
                question: 'In a PivotTable, what does the Values area typically contain?',
                options: [
                    'Category labels',
                    'Numeric data to be summarized (sum, count, average)',
                    'Filter options',
                    'Column headers'
                ],
                correct: 1,
                explanation: 'The Values area contains the numeric data that will be summarized using functions like Sum, Count, Average, Max, or Min.'
            },
            {
                question: 'What is a structured reference?',
                options: [
                    'A reference to another workbook',
                    'A formula syntax using table and column names instead of cell addresses',
                    'A link to external data',
                    'A reference to a named range'
                ],
                correct: 1,
                explanation: 'Structured references use table and column names like =SUM(Table1[Sales]) instead of cell references like =SUM(B2:B100).'
            },
            {
                question: 'How do you add a Total Row to an Excel Table?',
                options: [
                    'Insert a row and type SUM formulas',
                    'Check "Total Row" in Table Design tab',
                    'Right-click and select Add Totals',
                    'Use the Data tab'
                ],
                correct: 1,
                explanation: 'Check the "Total Row" checkbox in the Table Style Options group of the Table Design tab to add a Total Row.'
            },
            {
                question: 'What happens to formulas referencing a table when you rename the table?',
                options: [
                    'Formulas break and show errors',
                    'Formulas automatically update to use the new name',
                    'You must manually update all formulas',
                    'Excel prevents renaming tables with references'
                ],
                correct: 1,
                explanation: 'Excel automatically updates all structured references when you rename a table, keeping your formulas working correctly.'
            },
            {
                question: 'Which PivotTable feature lets you drill down into summarized data?',
                options: [
                    'Filter',
                    'Slicer',
                    'Double-click on a value cell',
                    'Expand/Collapse'
                ],
                correct: 2,
                explanation: 'Double-clicking a value cell in a PivotTable creates a new sheet showing all the detail records that make up that value.'
            },
            {
                question: 'What is the benefit of using an Excel Table as a PivotTable source?',
                options: [
                    'Faster performance',
                    'The PivotTable automatically includes new data added to the table',
                    'More formatting options',
                    'Smaller file size'
                ],
                correct: 1,
                explanation: 'When a PivotTable is based on an Excel Table, refreshing the PivotTable automatically includes any new rows added to the source table.'
            },
            {
                question: 'How do you reference an entire table column in a formula?',
                options: [
                    'TableName[ColumnName]',
                    'TableName.ColumnName',
                    'TableName->ColumnName',
                    'ColumnName@TableName'
                ],
                correct: 0,
                explanation: 'Use TableName[ColumnName] to reference an entire column. For example: =SUM(Sales[Amount])'
            },
            {
                question: 'What is a Calculated Column in an Excel Table?',
                options: [
                    'A column that only shows when calculated',
                    'A column where the formula automatically fills to all rows',
                    'A column created by a PivotTable',
                    'A column with conditional formatting'
                ],
                correct: 1,
                explanation: 'When you enter a formula in one cell of a table column, Excel automatically copies it to all other cells in that column.'
            },
            {
                question: 'In PivotTable field settings, what does "Show Values As" allow you to do?',
                options: [
                    'Change the font of values',
                    'Display values as percentages, differences, or running totals',
                    'Show/hide the values area',
                    'Change the number format'
                ],
                correct: 1,
                explanation: '"Show Values As" lets you display values as % of total, % of parent, difference from previous, running total, and more.'
            },
            {
                question: 'What does the #All specifier mean in a structured reference?',
                options: [
                    'All cells in the workbook',
                    'All data including headers and totals',
                    'All selected cells',
                    'All tables in the workbook'
                ],
                correct: 1,
                explanation: '#All refers to the entire table including headers, data, and total row. Other specifiers: #Data, #Headers, #Totals.'
            },
            {
                question: 'How do you group dates by month in a PivotTable?',
                options: [
                    'Create a helper column with month names',
                    'Right-click a date > Group > select Months',
                    'Use the Group button in PivotTable Analyze',
                    'Both B and C are correct'
                ],
                correct: 3,
                explanation: 'You can group dates by right-clicking and selecting Group, or using the Group button. You can group by days, months, quarters, years, etc.'
            }
        ]
    }
};

// ========================================
// Quiz State
// ========================================

let currentQuiz = null;
let currentQuestion = 0;
let score = 0;
let answered = false;
let selectedOption = null;

// ========================================
// Quiz Functions
// ========================================

/**
 * Start a quiz for the specified level
 * @param {string} level - The quiz level (beginner, intermediate, advanced)
 */
function startQuiz(level) {
    currentQuiz = quizData[level];
    currentQuestion = 0;
    score = 0;
    answered = false;
    selectedOption = null;

    renderQuestion();
}

/**
 * Render the current question
 */
function renderQuestion() {
    const quizContent = document.getElementById('quiz-content');
    const question = currentQuiz.questions[currentQuestion];
    const totalQuestions = currentQuiz.questions.length;
    const progress = ((currentQuestion) / totalQuestions) * 100;

    // Update progress bar
    const progressFill = document.querySelector('.quiz-progress-fill');
    if (progressFill) {
        progressFill.style.width = `${progress}%`;
    }

    // Update progress text
    const progressText = document.querySelector('.quiz-progress');
    if (progressText) {
        progressText.textContent = `Question ${currentQuestion + 1} of ${totalQuestions}`;
    }

    // Build question HTML
    const optionLetters = ['A', 'B', 'C', 'D'];
    const optionsHtml = question.options.map((option, index) => `
        <div class="quiz-option" onclick="selectOption(${index})" data-index="${index}">
            <span class="option-letter">${optionLetters[index]}</span>
            <span class="option-text">${option}</span>
        </div>
    `).join('');

    quizContent.innerHTML = `
        <div class="quiz-question">${question.question}</div>
        <div class="quiz-options">
            ${optionsHtml}
        </div>
        <div class="quiz-feedback" id="quiz-feedback"></div>
        <div class="quiz-actions">
            <button class="btn btn-secondary" onclick="restartQuiz()" id="restart-btn" style="display: none;">
                Restart Quiz
            </button>
            <button class="btn btn-primary" onclick="nextQuestion()" id="next-btn" disabled>
                ${currentQuestion === totalQuestions - 1 ? 'See Results' : 'Next Question'}
            </button>
        </div>
    `;

    answered = false;
    selectedOption = null;
}

/**
 * Handle option selection
 * @param {number} index - The index of the selected option
 */
function selectOption(index) {
    if (answered) return;

    const options = document.querySelectorAll('.quiz-option');
    const question = currentQuiz.questions[currentQuestion];

    // Remove previous selection
    options.forEach(opt => opt.classList.remove('selected'));

    // Add selection to clicked option
    options[index].classList.add('selected');
    selectedOption = index;

    // Check answer
    answered = true;
    const isCorrect = index === question.correct;

    if (isCorrect) {
        score++;
        options[index].classList.add('correct');
    } else {
        options[index].classList.add('incorrect');
        options[question.correct].classList.add('correct');
    }

    // Disable all options
    options.forEach(opt => opt.classList.add('disabled'));

    // Show feedback
    const feedback = document.getElementById('quiz-feedback');
    feedback.className = `quiz-feedback show ${isCorrect ? 'correct' : 'incorrect'}`;
    feedback.innerHTML = `
        <strong>${isCorrect ? '✓ Correct!' : '✗ Incorrect'}</strong>
        <p>${question.explanation}</p>
    `;

    // Enable next button
    document.getElementById('next-btn').disabled = false;
}

/**
 * Move to the next question or show results
 */
function nextQuestion() {
    if (!answered) return;

    currentQuestion++;

    if (currentQuestion >= currentQuiz.questions.length) {
        showResults();
    } else {
        renderQuestion();
    }
}

/**
 * Show quiz results
 */
function showResults() {
    const quizContent = document.getElementById('quiz-content');
    const totalQuestions = currentQuiz.questions.length;
    const percentage = Math.round((score / totalQuestions) * 100);

    // Update progress bar to 100%
    const progressFill = document.querySelector('.quiz-progress-fill');
    if (progressFill) {
        progressFill.style.width = '100%';
    }

    const progressText = document.querySelector('.quiz-progress');
    if (progressText) {
        progressText.textContent = 'Quiz Complete!';
    }

    // Determine message based on score
    let icon, message;
    if (percentage >= 80) {
        icon = '🏆';
        message = 'Excellent work! You have a strong understanding of these concepts.';
    } else if (percentage >= 60) {
        icon = '👍';
        message = 'Good job! Review the topics you missed and try again.';
    } else {
        icon = '📚';
        message = 'Keep learning! Review the modules and take the quiz again.';
    }

    quizContent.innerHTML = `
        <div class="quiz-results">
            <div class="results-icon">${icon}</div>
            <h3 class="results-title">Quiz Complete!</h3>
            <div class="results-score">${score}/${totalQuestions}</div>
            <p class="results-message">${message}</p>
            <p style="color: var(--color-muted); margin-bottom: 20px;">You scored ${percentage}%</p>
            <div class="results-actions">
                <button class="btn btn-secondary" onclick="restartQuiz()">Try Again</button>
                <button class="btn btn-primary" onclick="reviewQuiz()">Review Answers</button>
            </div>
        </div>
    `;
}

/**
 * Restart the current quiz
 */
function restartQuiz() {
    const quizStart = document.getElementById('quiz-start');
    if (quizStart) {
        // Show start screen again
        const quizContent = document.getElementById('quiz-content');
        quizContent.innerHTML = `
            <div class="quiz-start" id="quiz-start">
                <h3>Ready to Test Your Knowledge?</h3>
                <p>Take this quiz to see how well you've learned the ${currentQuiz.title.toLowerCase().replace(' quiz', '')} Excel concepts.</p>
                <div class="quiz-info">
                    <div class="quiz-info-item">
                        <span class="number">${currentQuiz.questions.length}</span>
                        <span class="label">Questions</span>
                    </div>
                    <div class="quiz-info-item">
                        <span class="number">∞</span>
                        <span class="label">Attempts</span>
                    </div>
                </div>
                <button class="btn btn-primary" onclick="startQuiz('${Object.keys(quizData).find(key => quizData[key] === currentQuiz)}')">Start Quiz</button>
            </div>
        `;

        // Reset progress bar
        const progressFill = document.querySelector('.quiz-progress-fill');
        if (progressFill) {
            progressFill.style.width = '0%';
        }

        const progressText = document.querySelector('.quiz-progress');
        if (progressText) {
            progressText.textContent = 'Test your knowledge';
        }
    }
}

/**
 * Review all quiz answers
 */
function reviewQuiz() {
    const quizContent = document.getElementById('quiz-content');
    const optionLetters = ['A', 'B', 'C', 'D'];

    let reviewHtml = '<div class="quiz-review"><h3 style="margin-bottom: 20px;">Answer Review</h3>';

    currentQuiz.questions.forEach((question, qIndex) => {
        reviewHtml += `
            <div style="margin-bottom: 30px; padding-bottom: 20px; border-bottom: 1px solid var(--color-border);">
                <p style="font-weight: 600; margin-bottom: 15px;">
                    ${qIndex + 1}. ${question.question}
                </p>
                <div style="margin-left: 20px;">
                    ${question.options.map((option, oIndex) => {
                        let style = 'padding: 8px 12px; margin: 5px 0; border-radius: 5px;';
                        if (oIndex === question.correct) {
                            style += 'background: var(--color-success-light); color: var(--color-success);';
                        }
                        return `<div style="${style}">
                            <strong>${optionLetters[oIndex]}.</strong> ${option}
                            ${oIndex === question.correct ? ' ✓' : ''}
                        </div>`;
                    }).join('')}
                </div>
                <p style="margin-top: 10px; color: var(--color-text-light); font-size: 14px;">
                    <em>${question.explanation}</em>
                </p>
            </div>
        `;
    });

    reviewHtml += `
        <div class="results-actions">
            <button class="btn btn-secondary" onclick="restartQuiz()">Try Again</button>
            <button class="btn btn-primary" onclick="window.scrollTo({top: 0, behavior: 'smooth'})">Back to Top</button>
        </div>
    </div>`;

    quizContent.innerHTML = reviewHtml;
}

// ========================================
// Initialize Quiz on Page Load
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Quiz is initialized when user clicks "Start Quiz" button
    // No automatic initialization needed
});
