using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    // Regular expression to capture href attribute and inner text of an anchor tag.
    private static readonly Regex AnchorRegex = new Regex(
        @"<a\s+[^>]*href\s*=\s*[""'](?<href>[^""']+)[""'][^>]*>(?<text>.*?)</a>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

    static void Main(string[] args)
    {
        // Paths – adjust as needed.
        string inputHtmlPath = "input.html";
        string outputExcelPath = "output.xlsx";

        // Validate input file.
        if (!File.Exists(inputHtmlPath))
        {
            Console.WriteLine($"Error: HTML file not found at '{inputHtmlPath}'.");
            return;
        }

        try
        {
            // Load the HTML file into a workbook using HtmlLoadOptions.
            HtmlLoadOptions loadOptions = new HtmlLoadOptions();
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
            Console.WriteLine("HTML loaded successfully.");

            // Process each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type != CellValueType.IsString)
                            continue;

                        string cellText = cell.StringValue;
                        if (string.IsNullOrEmpty(cellText))
                            continue;

                        // Look for an anchor tag.
                        Match match = AnchorRegex.Match(cellText);
                        if (!match.Success)
                            continue;

                        string href = match.Groups["href"].Value;
                        string displayText = match.Groups["text"].Value;

                        try
                        {
                            // Update the cell's displayed text.
                            cell.PutValue(displayText);

                            // Add a new hyperlink for the cell (single‑cell range).
                            // Note: Add method signature is (firstRow, firstColumn, totalRows, totalColumns, address)
                            sheet.Hyperlinks.Add(row, col, 1, 1, href);

                            Console.WriteLine($"Converted anchor in sheet '{sheet.Name}' cell {cell.Name}: '{href}' -> '{displayText}'.");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to convert anchor in cell {cell.Name}: {ex.Message}");
                        }
                    }
                }
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputExcelPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Save the workbook as an Excel file.
            workbook.Save(outputExcelPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputExcelPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}