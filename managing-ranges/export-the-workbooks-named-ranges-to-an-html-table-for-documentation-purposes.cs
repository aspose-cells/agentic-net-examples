// Title: Export all named ranges from an Excel workbook to an HTML documentation table using Aspose.Cells for .NET (C#)
// Common Searches: how can I export named ranges from an Excel workbook to an HTML file using Aspose.Cells C# | Aspose.Cells C# export named ranges as HTML table for documentation | generate HTML documentation of Excel named ranges with Aspose.Cells | save named range values to HTML using Aspose.Cells .NET | list all named ranges in workbook and output to HTML Aspose.Cells
// Tags: Aspose.Cells named ranges HTML export | C# HTML table generation for Excel named ranges | Aspose.Cells documentation of named ranges | HTML report generation for workbook named ranges | Aspose.Cells range values HTML conversion

using System;
using System.IO;
using System.Text;
using System.Net; // For WebUtility.HtmlEncode
using Aspose.Cells;

namespace ExportNamedRangesToHtml
{
    // The C# program loads an Excel workbook with Aspose.Cells, retrieves every defined named range, and creates a comprehensive HTML file. The HTML includes a summary table listing each range's name, worksheet, and address, followed by detailed sections that show metadata and a sub‑table of the actual cell values. The resulting document (NamedRanges.html) is saved alongside the source workbook, providing ready‑to‑publish documentation of all named ranges.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.WriteLine("Please provide a valid path to an Excel workbook as the first argument.");
                return;
            }

            // Output HTML file path (same folder as workbook)
            string outputHtmlPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? string.Empty, "NamedRanges.html");

            try
            {
                // Load the workbook (ensure file exists)
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve all named ranges in the workbook
                Aspose.Cells.Range[] namedRanges = workbook.Worksheets.GetNamedRanges();

                if (namedRanges == null || namedRanges.Length == 0)
                {
                    Console.WriteLine("No named ranges were found in the workbook.");
                    return;
                }

                // Build HTML content
                StringBuilder html = new StringBuilder();

                // Basic HTML header
                html.AppendLine("<!DOCTYPE html>");
                html.AppendLine("<html lang=\"en\">");
                html.AppendLine("<head>");
                html.AppendLine("    <meta charset=\"UTF-8\">");
                html.AppendLine("    <title>Workbook Named Ranges Documentation</title>");
                html.AppendLine("    <style>");
                html.AppendLine("        table { border-collapse: collapse; width: 100%; margin-bottom: 30px; }");
                html.AppendLine("        th, td { border: 1px solid #ccc; padding: 8px; text-align: left; }");
                html.AppendLine("        th { background-color: #f2f2f2; }");
                html.AppendLine("        .range-values { margin-top: 10px; }");
                html.AppendLine("    </style>");
                html.AppendLine("</head>");
                html.AppendLine("<body>");
                html.AppendLine("    <h1>Named Ranges Documentation</h1>");

                // Table of named ranges summary
                html.AppendLine("    <h2>Summary</h2>");
                html.AppendLine("    <table>");
                html.AppendLine("        <tr><th>Name</th><th>Worksheet</th><th>Address</th></tr>");

                foreach (Aspose.Cells.Range range in namedRanges)
                {
                    string sheetName = range.Worksheet?.Name ?? "N/A";
                    string address = range.Address ?? "N/A";
                    string name = range.Name ?? "Unnamed";

                    html.AppendLine($"        <tr><td>{WebUtility.HtmlEncode(name)}</td><td>{WebUtility.HtmlEncode(sheetName)}</td><td>{WebUtility.HtmlEncode(address)}</td></tr>");
                }

                html.AppendLine("    </table>");

                // Detailed sections for each named range
                foreach (Aspose.Cells.Range range in namedRanges)
                {
                    string sheetName = range.Worksheet?.Name ?? "N/A";
                    string address = range.Address ?? "N/A";
                    string name = range.Name ?? "Unnamed";

                    html.AppendLine($"    <h2>Range: {WebUtility.HtmlEncode(name)}</h2>");
                    html.AppendLine("    <ul>");
                    html.AppendLine($"        <li><strong>Worksheet:</strong> {WebUtility.HtmlEncode(sheetName)}</li>");
                    html.AppendLine($"        <li><strong>Address:</strong> {WebUtility.HtmlEncode(address)}</li>");
                    html.AppendLine($"        <li><strong>Rows:</strong> {range.RowCount}, <strong>Columns:</strong> {range.ColumnCount}</li>");
                    html.AppendLine("    </ul>");

                    // Export the actual cell values as a sub‑table
                    html.AppendLine("    <table class=\"range-values\">");
                    html.AppendLine("        <tr>");

                    // Header row with column letters (A, B, …)
                    for (int col = 0; col < range.ColumnCount; col++)
                    {
                        int colIndex = range.FirstColumn + col;
                        string colLetter = CellsHelper.ColumnIndexToName(colIndex);
                        html.AppendLine($"            <th>{WebUtility.HtmlEncode(colLetter)}</th>");
                    }
                    html.AppendLine("        </tr>");

                    for (int row = 0; row < range.RowCount; row++)
                    {
                        html.AppendLine("        <tr>");
                        for (int col = 0; col < range.ColumnCount; col++)
                        {
                            Cell cell = range[row, col];
                            string cellValue = cell?.Value?.ToString() ?? string.Empty;
                            html.AppendLine($"            <td>{WebUtility.HtmlEncode(cellValue)}</td>");
                        }
                        html.AppendLine("        </tr>");
                    }

                    html.AppendLine("    </table>");
                    html.AppendLine("    <hr/>");
                }

                // Footer
                html.AppendLine("</body>");
                html.AppendLine("</html>");

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write HTML to file
                File.WriteAllText(outputHtmlPath, html.ToString(), Encoding.UTF8);
                Console.WriteLine($"Named ranges exported successfully to: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
