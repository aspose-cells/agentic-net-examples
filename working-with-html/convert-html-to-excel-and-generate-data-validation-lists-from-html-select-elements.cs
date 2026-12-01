// Title: Convert an HTML file to XLSX and create Excel drop‑down validation lists from <select> elements using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML page to Excel workbook with data validation lists | How to generate Excel drop‑down lists from HTML <select> tags using Aspose.Cells | Parse select elements in C# and add list validation to worksheet columns | Load HTML into an Aspose.Cells workbook and apply list validation based on option values | Create dynamic column headers from HTML select names when exporting to Excel with Aspose.Cells
// Tags: Aspose.Cells HTML to XLSX conversion | list data validation from select options Aspose.Cells | C# extract select elements with regex | dynamic column header creation Aspose.Cells | apply validation to cell range Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithValidation
{
    // The example loads an HTML file into an Aspose.Cells Workbook, extracts all <select> elements and their option values using regular expressions, creates or reuses columns named after each select's id/name, and adds list‑type data validation to a defined cell range so the Excel sheet shows drop‑down lists matching the HTML options. The workbook is then saved as an XLSX file.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source HTML file (default: "input.html")
        /// args[1] – path to the destination Excel file (default: "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Resolve input / output file names
                // -----------------------------------------------------------------
                string htmlPath = args.Length > 0 ? args[0] : "input.html";
                string excelPath = args.Length > 1 ? args[1] : "output.xlsx";

                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file \"{htmlPath}\" does not exist.");
                    return;
                }

                // -----------------------------------------------------------------
                // 2. Load the HTML into a workbook (Aspose.Cells can parse HTML)
                // -----------------------------------------------------------------
                Workbook workbook;
                try
                {
                    workbook = new Workbook(htmlPath);
                    Console.WriteLine("HTML successfully loaded into workbook.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load HTML with Aspose.Cells: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 3. Parse the HTML to extract <select> elements and their options
                // -----------------------------------------------------------------
                string htmlContent = File.ReadAllText(htmlPath);
                var selects = ExtractSelectElements(htmlContent);

                if (selects.Count == 0)
                {
                    Console.WriteLine("No <select> elements found – only HTML conversion will be performed.");
                }
                else
                {
                    Console.WriteLine($"{selects.Count} <select> element(s) detected. Adding data‑validation lists.");
                }

                // -----------------------------------------------------------------
                // 4. Add validation lists to the worksheet
                // -----------------------------------------------------------------
                Worksheet ws = workbook.Worksheets[0];
                int startDataRow = 1; // Row index 1 = second row (0‑based) – first row used for headers
                int maxRows = 1000;   // Arbitrary limit for the validation range

                foreach (var select in selects)
                {
                    // Determine column index: try to find an existing header that matches the select name/id,
                    // otherwise append a new column at the end.
                    int colIndex = FindOrCreateHeaderColumn(ws, select.Name, startDataRow - 1);

                    // Build a comma‑separated list for the validation formula.
                    string listFormula = string.Join(",", select.Options);

                    // Define the area where the validation will be applied.
                    CellArea area = new CellArea
                    {
                        StartRow = startDataRow,
                        EndRow = maxRows,
                        StartColumn = colIndex,
                        EndColumn = colIndex
                    };

                    // Add validation for the defined area.
                    int validationIndex = ws.Validations.Add(area);
                    Validation validation = ws.Validations[validationIndex];
                    validation.Type = ValidationType.List;
                    validation.Operator = OperatorType.None;
                    validation.InCellDropDown = true;
                    validation.IgnoreBlank = true;
                    validation.Formula1 = listFormula;
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                try
                {
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{excelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        private class SelectInfo
        {
            public string Name { get; set; } = string.Empty; // id or name attribute
            public List<string> Options { get; set; } = new List<string>();
        }

        /// <summary>
        /// Extracts all <select> elements from the supplied HTML string.
        /// </summary>
        /// <param name="html">Raw HTML content.</param>
        /// <returns>List of SelectInfo objects.</returns>
        private static List<SelectInfo> ExtractSelectElements(string html)
        {
            var result = new List<SelectInfo>();

            // Regex to capture <select ...>...</select> blocks.
            // It looks for an id or name attribute to use as the column header.
            string selectPattern = @"<select\b[^>]*?(?:id|name)\s*=\s*[""'](?<name>[^""']+)[""'][^>]*>(?<inner>.*?)</select>";
            var selectMatches = Regex.Matches(html, selectPattern, RegexOptions.Singleline | RegexOptions.IgnoreCase);

            foreach (Match selectMatch in selectMatches)
            {
                var selectInfo = new SelectInfo
                {
                    Name = selectMatch.Groups["name"].Value.Trim()
                };

                string innerHtml = selectMatch.Groups["inner"].Value;

                // Regex to capture <option ...>text</option>
                string optionPattern = @"<option\b[^>]*?(?:value\s*=\s*[""'](?<value>[^""']*)[""'])?[^>]*>(?<text>.*?)</option>";
                var optionMatches = Regex.Matches(innerHtml, optionPattern, RegexOptions.Singleline | RegexOptions.IgnoreCase);

                foreach (Match optionMatch in optionMatches)
                {
                    // Prefer the value attribute; if missing, use the displayed text.
                    string value = optionMatch.Groups["value"].Success && !string.IsNullOrEmpty(optionMatch.Groups["value"].Value)
                                   ? optionMatch.Groups["value"].Value.Trim()
                                   : optionMatch.Groups["text"].Value.Trim();

                    // Escape commas (Excel list separator) by wrapping the whole entry in double quotes.
                    if (value.Contains(","))
                        value = $"\"{value}\"";

                    selectInfo.Options.Add(value);
                }

                // Only add if we actually found options.
                if (selectInfo.Options.Count > 0)
                    result.Add(selectInfo);
            }

            return result;
        }

        /// <summary>
        /// Finds a column with the specified header text; if not found, creates a new column at the end.
        /// Returns the zero‑based column index.
        /// </summary>
        /// <param name="ws">Worksheet to operate on.</param>
        /// <param name="header">Header text to locate.</param>
        /// <param name="headerRowIndex">Zero‑based row index where headers are stored.</param>
        /// <returns>Column index (zero‑based).</returns>
        private static int FindOrCreateHeaderColumn(Worksheet ws, string header, int headerRowIndex)
        {
            // Scan existing headers.
            int lastCol = ws.Cells.MaxColumn;
            for (int col = 0; col <= lastCol; col++)
            {
                var cell = ws.Cells[headerRowIndex, col];
                if (cell != null && cell.Type == CellValueType.IsString && string.Equals(cell.StringValue, header, StringComparison.OrdinalIgnoreCase))
                {
                    return col;
                }
            }

            // Header not found – create a new column after the last used column.
            int newCol = lastCol + 1;
            ws.Cells[headerRowIndex, newCol].PutValue(header);
            // Optional: make the header bold.
            Style style = ws.Workbook.CreateStyle();
            style.Font.IsBold = true;
            ws.Cells[headerRowIndex, newCol].SetStyle(style);
            return newCol;
        }
    }
}
