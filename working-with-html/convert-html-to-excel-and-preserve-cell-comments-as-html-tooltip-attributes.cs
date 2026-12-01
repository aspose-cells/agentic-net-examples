// Title: Convert an HTML table to an Excel workbook while preserving <title> tooltips as cell comments using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert HTML table to XLSX and keep td title attributes as comments | How to extract tooltip (title) from HTML cells and add them as comments in an Excel file with Aspose.Cells | Aspose.Cells example for parsing HTML table with regex and writing cell comments in .NET | Save HTML table to Excel preserving cell comments from title attributes using C# | Generate XLSX from HTML while mapping title attributes to Excel comments in Aspose.Cells
// Tags: Aspose.Cells HTML table import to workbook | cell comment generation from title attribute C# | using regex to extract table rows for Excel export | save workbook with comments as .xlsx using Aspose.Cells | add comments to cells programmatically in .NET

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithComments
{
    // The sample reads an HTML file, extracts the first <table> element with regular expressions, iterates through rows and cells, writes plain‑text values to a new Aspose.Cells workbook, captures any title attribute on <td>/<th> elements and creates a matching cell comment, then saves the workbook as an .xlsx file, creating the output directory if necessary.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – you can change these or pass them via command‑line arguments
            string htmlPath = args.Length > 0 ? args[0] : "input.html";
            string excelPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(htmlPath))
            {
                Console.Error.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            try
            {
                // Load the HTML content as plain text
                string htmlContent = File.ReadAllText(htmlPath);

                // Extract the first <table> element
                var tableMatch = Regex.Match(htmlContent,
                    @"<table[^>]*>(.*?)</table>",
                    RegexOptions.Singleline | RegexOptions.IgnoreCase);
                if (!tableMatch.Success)
                {
                    Console.Error.WriteLine("Error: No <table> element found in the HTML file.");
                    return;
                }

                string tableHtml = tableMatch.Groups[1].Value;

                // Create a new workbook and get the first worksheet
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                var cells = worksheet.Cells;

                int rowIndex = 0;

                // Iterate through each <tr> element
                var rowMatches = Regex.Matches(tableHtml,
                    @"<tr[^>]*>(.*?)</tr>",
                    RegexOptions.Singleline | RegexOptions.IgnoreCase);
                foreach (Match rowMatch in rowMatches)
                {
                    string rowHtml = rowMatch.Groups[1].Value;
                    int colIndex = 0;

                    // Iterate through each <td> or <th> element within the row
                    var cellMatches = Regex.Matches(rowHtml,
                        @"<(td|th)([^>]*)>(.*?)</\1>",
                        RegexOptions.Singleline | RegexOptions.IgnoreCase);
                    foreach (Match cellMatch in cellMatches)
                    {
                        string attributes = cellMatch.Groups[2].Value;
                        string innerHtml = cellMatch.Groups[3].Value;

                        // Remove any nested HTML tags to get plain text
                        string cellText = Regex.Replace(innerHtml, "<.*?>", string.Empty).Trim();
                        cells[rowIndex, colIndex].PutValue(cellText);

                        // Extract the title attribute (tooltip) if present
                        var titleMatch = Regex.Match(attributes,
                            @"title\s*=\s*[""']([^""']*)[""']",
                            RegexOptions.IgnoreCase);
                        if (titleMatch.Success && !string.IsNullOrEmpty(titleMatch.Groups[1].Value))
                        {
                            // Add a comment to the cell
                            int commentIndex = worksheet.Comments.Add(rowIndex, colIndex);
                            var comment = worksheet.Comments[commentIndex];
                            comment.Note = titleMatch.Groups[1].Value; // plain‑text tooltip
                        }

                        colIndex++;
                    }

                    rowIndex++;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(excelPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully converted '{htmlPath}' to '{excelPath}'.");
                Console.WriteLine("Cell comments (if any) have been stored as HTML tooltip attributes.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
