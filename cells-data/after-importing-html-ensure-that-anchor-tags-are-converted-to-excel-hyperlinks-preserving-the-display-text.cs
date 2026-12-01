// Title: C# program to import HTML into an Aspose.Cells workbook and convert <a> tags into Excel hyperlinks while keeping the link text
// Common Searches: how to transform HTML anchor elements into Excel hyperlinks using Aspose.Cells in C# | preserving link display text when loading HTML files into an Aspose.Cells workbook | add hyperlinks to cells after importing HTML with Aspose.Cells .NET library | extract href attribute from <a> tag and create Excel hyperlink programmatically in C# | convert HTML tables with links to Excel while keeping link text using Aspose.Cells
// Tags: Aspose.Cells HTML import hyperlink conversion | C# regex href extraction for Excel cells | cell hyperlink insertion after HTML load Aspose.Cells | preserve anchor text during HTML to XLSX conversion | Workbook.Save Xlsx with hyperlinks Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an HTML file into an Aspose.Cells Workbook, scans each cell for simple <a> tags using a regular expression, replaces the cell content with the anchor's display text, adds a hyperlink pointing to the extracted href, and saves the workbook as an XLSX file.
class Program
{
    // Regular expression to capture href attribute and inner text of an <a> tag.
    // Works for simple anchor tags like: <a href="url">display text</a>
    private static readonly Regex AnchorRegex = new Regex(
        @"<a\s+(?:[^>]*?\s)?href\s*=\s*[""'](?<url>[^""']+)[""'][^>]*>(?<text>.*?)</a>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

    static void Main(string[] args)
    {
        // Validate arguments.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputHtmlPath> <outputExcelPath>");
            return;
        }

        string inputHtmlPath = args[0];
        string outputExcelPath = args[1];

        // Verify input file exists.
        if (!File.Exists(inputHtmlPath))
        {
            Console.WriteLine($"Error: Input file \"{inputHtmlPath}\" does not exist.");
            return;
        }

        // Ensure output directory exists.
        try
        {
            string outputDir = Path.GetDirectoryName(outputExcelPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to prepare output directory:");
            Console.WriteLine(ex.Message);
            return;
        }

        try
        {
            // Load the HTML file into a workbook using HtmlLoadOptions.
            HtmlLoadOptions loadOptions = new HtmlLoadOptions();
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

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

                        // Look for an anchor tag in the cell text.
                        Match match = AnchorRegex.Match(cellText);
                        if (match.Success)
                        {
                            string url = match.Groups["url"].Value;
                            string displayText = match.Groups["text"].Value;

                            // Replace cell content with display text.
                            cell.PutValue(displayText);

                            // Add a hyperlink pointing to the extracted URL.
                            sheet.Hyperlinks.Add(row, col, row, col, url);

                            Console.WriteLine($"Converted anchor at Sheet \"{sheet.Name}\" Cell [{row},{col}] to hyperlink: {url}");
                        }
                    }
                }
            }

            // Save the resulting workbook as an Excel file.
            workbook.Save(outputExcelPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputExcelPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
