/**
 * Excel Mastery - PDF Reference Guide Generator
 * Generates downloadable PDF reference guides for each course
 */

// PDF Content Data for each course
const pdfContent = {
    beginner: {
        title: 'Beginner Excel Reference Guide',
        subtitle: 'Getting Started with Microsoft Excel',
        sections: [
            {
                title: 'Module 1: Basic Formatting',
                content: [
                    'Select cells by clicking and dragging, or use Shift+Click for ranges',
                    'Add borders: Home tab → Borders button (grid icon) → Choose style',
                    'Align text: Use alignment buttons in Home tab for horizontal/vertical alignment',
                    'Merge cells: Select cells → Click "Merge & Center" in Home tab',
                    'Keyboard shortcut: Ctrl+1 opens Format Cells dialog'
                ]
            },
            {
                title: 'Module 2: Freeze Panes',
                content: [
                    'Click cell below/right of rows/columns to freeze',
                    'View tab → Freeze Panes → Choose option',
                    'Freeze Top Row: Keeps header row visible while scrolling',
                    'Freeze First Column: Keeps column A visible',
                    'Unfreeze: View → Freeze Panes → Unfreeze Panes'
                ]
            },
            {
                title: 'Module 3: Fonts and Colors',
                content: [
                    'Change font: Home tab → Font dropdown',
                    'Font size: Use dropdown or A↑/A↓ buttons',
                    'Text color: Font Color button (A with colored line)',
                    'Cell background: Fill Color button (paint bucket)',
                    'Format Painter: Copy formatting to other cells'
                ]
            },
            {
                title: 'Module 4: Cell Formats',
                content: [
                    'Number Format dropdown in Home tab → Number group',
                    'Currency: Adds £ symbol and 2 decimal places',
                    'Percentage: Multiplies by 100 and adds % sign',
                    'Date formats: Short Date, Long Date, or custom',
                    'Ctrl+1: Opens Format Cells for all options'
                ]
            },
            {
                title: 'Module 5: Cell Selection & Navigation',
                content: [
                    'Arrow keys: Move one cell at a time',
                    'Ctrl+Arrow: Jump to edge of data region',
                    'Ctrl+Home: Go to cell A1',
                    'Ctrl+End: Go to last used cell',
                    'Shift+Arrow: Select cells while moving',
                    'Ctrl+A: Select all data (press twice for entire sheet)'
                ]
            },
            {
                title: 'Module 6: Copy, Cut & Paste Special',
                content: [
                    'Ctrl+C: Copy, Ctrl+X: Cut, Ctrl+V: Paste',
                    'Ctrl+Alt+V: Open Paste Special dialog',
                    'Paste Values: Removes formulas, keeps results',
                    'Paste Formats: Copies only formatting',
                    'Transpose: Converts rows to columns'
                ]
            },
            {
                title: 'Module 7: Find and Replace',
                content: [
                    'Ctrl+F: Open Find dialog',
                    'Ctrl+H: Open Find and Replace',
                    'Find All: Lists all matches',
                    'Wildcards: * matches any characters, ? matches single character',
                    'Options: Search in formulas, values, or comments'
                ]
            },
            {
                title: 'Module 8: Printing Basics',
                content: [
                    'Ctrl+P: Open Print Preview',
                    'Page Layout tab: Set orientation, margins, paper size',
                    'Print Titles: Repeat header rows on each page',
                    'Set Print Area: Only print selected range',
                    'Page Break Preview: View → Adjust page breaks'
                ]
            }
        ]
    },
    intermediate: {
        title: 'Intermediate Excel Reference Guide',
        subtitle: 'Building Your Excel Skills',
        sections: [
            {
                title: 'Module 1: SUM Function',
                content: [
                    'Syntax: =SUM(number1, [number2], ...)',
                    'Range: =SUM(B2:B10) - adds all cells in range',
                    'Multiple ranges: =SUM(B2:B5, D2:D5)',
                    'AutoSum: Alt+= or click Σ button',
                    'Ignores text and empty cells'
                ]
            },
            {
                title: 'Module 2: AVERAGE Function',
                content: [
                    'Syntax: =AVERAGE(number1, [number2], ...)',
                    'Ignores text and empty cells',
                    'Cells with 0 ARE included in average',
                    'AVERAGEA: Includes text as 0',
                    'Use with ROUND for cleaner results'
                ]
            },
            {
                title: 'Module 3: Brackets in Formulas',
                content: [
                    'Order of operations: BODMAS/PEMDAS',
                    'Brackets first, then Exponents, Multiply/Divide, Add/Subtract',
                    '=10+5*2 equals 20 (not 30)',
                    '=(10+5)*2 equals 30',
                    'Use brackets to control calculation order'
                ]
            },
            {
                title: 'Module 4: SUMIF Function',
                content: [
                    'Syntax: =SUMIF(range, criteria, [sum_range])',
                    'Example: =SUMIF(A:A, "Sales", B:B)',
                    'Criteria operators: >, <, >=, <=, <>',
                    'Text criteria in quotes: "Sales"',
                    'Wildcards: * and ? supported'
                ]
            },
            {
                title: 'Module 5: Data Validation',
                content: [
                    'Data tab → Data Validation',
                    'List: Create dropdown from range or typed values',
                    'Whole Number/Decimal: Restrict to number ranges',
                    'Date: Restrict to date ranges',
                    'Input Message: Show help text when cell selected',
                    'Error Alert: Customize error message'
                ]
            },
            {
                title: 'Module 6: Conditional Formatting',
                content: [
                    'Home tab → Conditional Formatting',
                    'Highlight Cell Rules: Greater than, Less than, etc.',
                    'Top/Bottom Rules: Top 10, Above Average',
                    'Data Bars: Visual bars based on values',
                    'Color Scales: Gradient colors',
                    'Icon Sets: Arrows, flags, ratings'
                ]
            },
            {
                title: 'Module 7: IF Function',
                content: [
                    'Syntax: =IF(logical_test, value_if_true, value_if_false)',
                    'Example: =IF(A1>50, "Pass", "Fail")',
                    'Comparison: =, <>, >, <, >=, <=',
                    'Nested IF: =IF(A1>=90, "A", IF(A1>=80, "B", "C"))',
                    'AND/OR: =IF(AND(A1>50, B1>50), "Both Pass", "Failed")'
                ]
            },
            {
                title: 'Module 8: COUNT Functions',
                content: [
                    'COUNT: Counts cells with numbers only',
                    'COUNTA: Counts all non-empty cells',
                    'COUNTBLANK: Counts empty cells',
                    'COUNTIF: Counts cells matching criteria',
                    'Example: =COUNTIF(A:A, "Sales")',
                    'Wildcards: =COUNTIF(A:A, "*Ltd*")'
                ]
            }
        ]
    },
    advanced: {
        title: 'Advanced Excel Reference Guide',
        subtitle: 'Expert Level Functions & Techniques',
        sections: [
            {
                title: 'Module 1: XLOOKUP Function',
                content: [
                    'Syntax: =XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])',
                    'Can look left or right (unlike VLOOKUP)',
                    'if_not_found: Custom error message',
                    'match_mode: 0=exact, -1=next smaller, 1=next larger, 2=wildcard',
                    'Can return multiple columns'
                ]
            },
            {
                title: 'Module 2: SUMIFS Function',
                content: [
                    'Syntax: =SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)',
                    'Sum range comes FIRST (opposite of SUMIF)',
                    'Multiple criteria use AND logic',
                    'Up to 127 criteria pairs',
                    'Example: =SUMIFS(C:C, A:A, "North", B:B, ">1000")'
                ]
            },
            {
                title: 'Module 3: IFS Function',
                content: [
                    'Syntax: =IFS(condition1, value1, [condition2, value2], ...)',
                    'Replaces nested IF statements',
                    'Returns first TRUE result',
                    'Use TRUE as last condition for default/else',
                    'Example: =IFS(A1>=90, "A", A1>=80, "B", TRUE, "C")'
                ]
            },
            {
                title: 'Module 4: AVERAGEIF Function',
                content: [
                    'Syntax: =AVERAGEIF(range, criteria, [average_range])',
                    'Example: =AVERAGEIF(A:A, "Sales", B:B)',
                    'AVERAGEIFS for multiple criteria (average_range first)',
                    'Ignores text, blanks, and logical values',
                    'Criteria supports operators and wildcards'
                ]
            },
            {
                title: 'Module 5: VLOOKUP Function',
                content: [
                    'Syntax: =VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])',
                    'Searches first column, returns value from specified column',
                    'range_lookup: FALSE for exact match (recommended)',
                    'Cannot look to the left',
                    'Use $ for absolute references in table_array'
                ]
            },
            {
                title: 'Module 6: INDEX/MATCH',
                content: [
                    'INDEX: =INDEX(array, row_num, [col_num])',
                    'MATCH: =MATCH(lookup_value, lookup_array, [match_type])',
                    'Combined: =INDEX(return_range, MATCH(lookup, lookup_range, 0))',
                    'Can look in any direction',
                    'More flexible than VLOOKUP'
                ]
            },
            {
                title: 'Module 7: Text Functions',
                content: [
                    'LEFT(text, num_chars): Extract from start',
                    'RIGHT(text, num_chars): Extract from end',
                    'MID(text, start, num_chars): Extract from middle',
                    'LEN(text): Count characters',
                    'TRIM(text): Remove extra spaces',
                    'CONCAT/TEXTJOIN: Join text together'
                ]
            },
            {
                title: 'Module 8: Dynamic Arrays',
                content: [
                    'FILTER: =FILTER(array, include, [if_empty])',
                    'SORT: =SORT(array, [sort_index], [sort_order])',
                    'UNIQUE: =UNIQUE(array)',
                    'Results spill automatically',
                    'Combine: =SORT(UNIQUE(A:A))',
                    'Available in Excel 365/2021+'
                ]
            }
        ]
    },
    tables: {
        title: 'Excel Tables Reference Guide',
        subtitle: 'Mastering Tables & PivotTables',
        sections: [
            {
                title: 'Module 1: Creating Excel Tables',
                content: [
                    'Select data → Ctrl+T or Insert → Table',
                    'Check "My table has headers"',
                    'Tables auto-expand when adding data',
                    'Rename table in Table Design tab',
                    'Table names cannot contain spaces'
                ]
            },
            {
                title: 'Module 2: Table Styles and Formatting',
                content: [
                    'Table Design tab → Table Styles gallery',
                    'Banded Rows: Alternating row colors',
                    'Banded Columns: Alternating column colors',
                    'Header Row: Toggle header visibility',
                    'Total Row: Add summary calculations'
                ]
            },
            {
                title: 'Module 3: Filtering and Sorting',
                content: [
                    'Click dropdown arrow in header',
                    'Sort A-Z, Z-A, or by color',
                    'Filter by value, color, or condition',
                    'Multiple filters combine with AND',
                    'Clear filter: Click dropdown → Clear Filter',
                    'Ctrl+Shift+L: Toggle filters'
                ]
            },
            {
                title: 'Module 4: Structured References',
                content: [
                    'Reference column: TableName[ColumnName]',
                    'Current row: [@ColumnName]',
                    'Entire table: TableName[#All]',
                    'Data only: TableName[#Data]',
                    'Headers: TableName[#Headers]',
                    'Formulas auto-fill in table columns'
                ]
            },
            {
                title: 'Module 5: Creating PivotTables',
                content: [
                    'Select data → Insert → PivotTable',
                    'Drag fields to Rows, Columns, Values, Filters',
                    'Values: Sum, Count, Average, Max, Min',
                    'Refresh: Right-click → Refresh or Alt+F5',
                    'Use Table as source for auto-expanding range'
                ]
            },
            {
                title: 'Module 6: PivotTable Analysis',
                content: [
                    'Double-click value to drill down',
                    'Right-click → Group for date grouping',
                    'Value Field Settings → Show Values As',
                    'Slicers: Insert → Slicer for visual filtering',
                    'Calculated Fields: Analyze → Fields, Items & Sets'
                ]
            }
        ]
    },
    shortcuts: {
        title: 'Excel Keyboard Shortcuts Reference',
        subtitle: 'Speed Up Your Workflow',
        sections: [
            {
                title: 'Navigation Shortcuts',
                content: [
                    'Ctrl+Home: Go to cell A1',
                    'Ctrl+End: Go to last used cell',
                    'Ctrl+Arrow: Jump to edge of data',
                    'Ctrl+G or F5: Go To dialog',
                    'Ctrl+Page Up/Down: Switch worksheets',
                    'Alt+Page Up/Down: Scroll left/right'
                ]
            },
            {
                title: 'Selection Shortcuts',
                content: [
                    'Ctrl+A: Select all (current region, then all)',
                    'Ctrl+Shift+End: Select to last used cell',
                    'Shift+Arrow: Extend selection',
                    'Ctrl+Shift+Arrow: Select to edge of data',
                    'Ctrl+Space: Select entire column',
                    'Shift+Space: Select entire row'
                ]
            },
            {
                title: 'Editing Shortcuts',
                content: [
                    'F2: Edit cell (cursor in cell)',
                    'Ctrl+C/X/V: Copy/Cut/Paste',
                    'Ctrl+Z: Undo',
                    'Ctrl+Y: Redo',
                    'Ctrl+D: Fill down',
                    'Ctrl+R: Fill right',
                    'Delete: Clear cell contents'
                ]
            },
            {
                title: 'Formatting Shortcuts',
                content: [
                    'Ctrl+1: Format Cells dialog',
                    'Ctrl+B: Bold',
                    'Ctrl+I: Italic',
                    'Ctrl+U: Underline',
                    'Ctrl+Shift+&: Apply outline border',
                    'Ctrl+Shift+_: Remove borders',
                    'Alt+Enter: New line in cell'
                ]
            },
            {
                title: 'Formula Shortcuts',
                content: [
                    'Alt+=: AutoSum',
                    'F4: Toggle absolute reference ($)',
                    'Ctrl+`: Show/hide formulas',
                    'Ctrl+Shift+Enter: Array formula (legacy)',
                    'Tab: Accept AutoComplete suggestion',
                    'Ctrl+Shift+A: Insert function arguments'
                ]
            },
            {
                title: 'Workbook Shortcuts',
                content: [
                    'Ctrl+N: New workbook',
                    'Ctrl+O: Open workbook',
                    'Ctrl+S: Save',
                    'Ctrl+W: Close workbook',
                    'Ctrl+P: Print',
                    'F12: Save As',
                    'Ctrl+F4: Close window'
                ]
            }
        ]
    }
};

/**
 * Generate PDF for a specific course
 * @param {string} course - The course name (beginner, intermediate, advanced, tables, shortcuts)
 */
function generatePDF(course) {
    const content = pdfContent[course];
    if (!content) {
        console.error('Course not found:', course);
        return;
    }

    // Create a new window for the PDF content
    const printWindow = window.open('', '_blank');

    // Build HTML content for PDF
    const html = `
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${content.title}</title>
    <style>
        @page {
            size: A4;
            margin: 20mm;
        }

        * {
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }

        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            font-size: 11pt;
            line-height: 1.5;
            color: #333;
            background: white;
            position: relative;
        }

        .watermark {
            position: fixed;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%) rotate(-30deg);
            opacity: 0.06;
            font-size: 120px;
            font-weight: bold;
            color: #1D4ED8;
            pointer-events: none;
            z-index: -1;
            white-space: nowrap;
        }

        .header {
            text-align: center;
            padding-bottom: 20px;
            border-bottom: 3px solid #1D4ED8;
            margin-bottom: 30px;
        }

        .logo {
            max-width: 150px;
            margin-bottom: 15px;
        }

        .title {
            font-size: 24pt;
            color: #1D4ED8;
            margin-bottom: 5px;
        }

        .subtitle {
            font-size: 14pt;
            color: #666;
        }

        .section {
            margin-bottom: 25px;
            page-break-inside: avoid;
        }

        .section-title {
            font-size: 14pt;
            color: #1D4ED8;
            background: #EFF6FF;
            padding: 10px 15px;
            border-left: 4px solid #1D4ED8;
            margin-bottom: 12px;
        }

        .content-list {
            list-style: none;
            padding-left: 20px;
        }

        .content-list li {
            padding: 6px 0;
            padding-left: 25px;
            position: relative;
        }

        .content-list li::before {
            content: "✓";
            position: absolute;
            left: 0;
            color: #10B981;
            font-weight: bold;
        }

        .footer {
            margin-top: 40px;
            padding-top: 20px;
            border-top: 1px solid #ddd;
            text-align: center;
            font-size: 10pt;
            color: #666;
        }

        .footer-logo {
            font-weight: bold;
            color: #1D4ED8;
        }

        @media print {
            .no-print {
                display: none;
            }

            body {
                -webkit-print-color-adjust: exact;
                print-color-adjust: exact;
            }
        }

        .print-button {
            position: fixed;
            top: 20px;
            right: 20px;
            background: #1D4ED8;
            color: white;
            border: none;
            padding: 12px 24px;
            font-size: 14px;
            border-radius: 8px;
            cursor: pointer;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        }

        .print-button:hover {
            background: #1e40af;
        }
    </style>
</head>
<body>
    <div class="watermark">PROXIMO</div>

    <button class="print-button no-print" onclick="window.print()">
        Save as PDF / Print
    </button>

    <div class="header">
        <div style="font-size: 28px; font-weight: bold; color: #1D4ED8; margin-bottom: 10px;">PROXIMO</div>
        <h1 class="title">${content.title}</h1>
        <p class="subtitle">${content.subtitle}</p>
    </div>

    ${content.sections.map(section => `
        <div class="section">
            <h2 class="section-title">${section.title}</h2>
            <ul class="content-list">
                ${section.content.map(item => `<li>${item}</li>`).join('')}
            </ul>
        </div>
    `).join('')}

    <div class="footer">
        <p class="footer-logo">PROXIMO GROUP</p>
        <p>Excel Training Course - Reference Guide</p>
        <p>© ${new Date().getFullYear()} All rights reserved</p>
    </div>
</body>
</html>
    `;

    printWindow.document.write(html);
    printWindow.document.close();
}

// Make function globally available
window.generatePDF = generatePDF;
