// Title: Convert HTML to XLSX and generate a Table of Contents worksheet with internal hyperlinks using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells import HTML file and create a Table of Contents sheet with hyperlinks | How to add a TOC worksheet to an Excel file generated from HTML using Aspose.Cells | Generate internal links to heading cells after loading HTML into a workbook with Aspose.Cells .NET | Parse h1‑h6 tags from HTML and map them to Excel cells using Aspose.Cells C# | Aspose.Cells example for converting HTML to XLSX and building a clickable TOC
// Tags: HTML to XLSX conversion using Aspose.Cells | generate TOC worksheet with Aspose.Cells | add internal cell hyperlinks Aspose.Cells | extract heading tags from HTML C# regex | auto‑fit rows and columns Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

namespace HtmlToExcelWithToc
{
    // The sample loads an HTML file into an Aspose.Cells Workbook, extracts all h1‑h6 headings via a regular expression, creates a new "Table of Contents" worksheet, writes each heading with indentation based on its level, styles the entries, adds internal hyperlinks that point to the exact cells containing the headings in the original sheet, auto‑fits rows and the TOC column, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string htmlPath = "input.html";
            string outputExcelPath = "output.xlsx";

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"HTML file not found: {htmlPath}");
                return;
            }

            try
            {
                // 1. Load HTML into a workbook using the appropriate constructor
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Assume the first worksheet contains the imported HTML content
                Worksheet contentSheet = workbook.Worksheets[0];

                // 2. Parse headings from the original HTML
                string htmlContent = File.ReadAllText(htmlPath);
                var headingPattern = new Regex(@"<(h[1-6])[^>]*>(.*?)</\1>", RegexOptions.IgnoreCase);
                var matches = headingPattern.Matches(htmlContent);

                if (matches.Count == 0)
                {
                    Console.WriteLine("No headings (h1‑h6) found in the HTML file.");
                }

                // 3. Create Table of Contents worksheet
                Worksheet tocSheet = workbook.Worksheets.Add("Table of Contents");
                int tocRow = 0; // zero‑based index

                // Style for TOC entries (optional)
                Style tocStyle = workbook.CreateStyle();
                tocStyle.Font.Size = 11;
                tocStyle.Font.Color = Color.Blue;
                tocStyle.Font.Underline = FontUnderlineType.Single;

                // 4. Process each heading
                foreach (Match match in matches)
                {
                    string tag = match.Groups[1].Value.ToLower(); // h1 … h6
                    string headingText = match.Groups[2].Value.Trim();

                    // Determine heading level (1‑6)
                    int level = int.Parse(tag.Substring(1));

                    // Find the cell that contains this heading text
                    Cell targetCell = FindCellWithExactText(contentSheet, headingText);
                    if (targetCell == null)
                    {
                        Console.WriteLine($"Warning: Heading \"{headingText}\" not found in worksheet cells.");
                        continue;
                    }

                    // Write entry in TOC sheet
                    Cell tocCell = tocSheet.Cells[tocRow, 0];
                    // Indent according to heading level (2 spaces per level)
                    string indentedText = new string(' ', (level - 1) * 2) + headingText;
                    tocCell.PutValue(indentedText);
                    tocCell.SetStyle(tocStyle);

                    // Create internal hyperlink to the target cell
                    string internalLink = $"'{contentSheet.Name}'!{targetCell.Name}";
                    tocSheet.Hyperlinks.Add(tocRow, 0, tocRow, 0, internalLink);

                    // Autofit the row for better appearance
                    tocSheet.AutoFitRow(tocRow);

                    tocRow++;
                }

                // Autofit columns in TOC sheet
                tocSheet.AutoFitColumn(0);

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 5. Save the workbook
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Conversion completed. Excel file saved as \"{outputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        private static Cell FindCellWithExactText(Worksheet sheet, string text)
        {
            foreach (Cell cell in sheet.Cells)
            {
                if (cell.Type == CellValueType.IsString &&
                    cell.StringValue.Equals(text, StringComparison.Ordinal))
                {
                    return cell;
                }
            }
            return null;
        }
    }
}
