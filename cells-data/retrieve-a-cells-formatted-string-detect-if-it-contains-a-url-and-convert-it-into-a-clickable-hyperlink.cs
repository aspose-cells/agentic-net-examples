// Title: Read a cell's displayed text, detect embedded URLs, and add a clickable hyperlink with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read cell display text and convert detected URL to hyperlink | C# detect http link in Excel cell using GetStringValue and add Hyperlinks.Add | Replace URL text with clickable hyperlink in an existing .xlsx using Aspose.Cells | Remove existing hyperlinks before adding a new one in an Aspose.Cells worksheet | Create sample workbook and auto‑hyperlink URLs in C# with Aspose.Cells
// Tags: GetStringValue display text Aspose.Cells | regex URL detection in Excel cell C# | Hyperlinks.Add single‑cell hyperlink Aspose.Cells | clear existing worksheet hyperlinks Aspose.Cells | save workbook after hyperlink insertion Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHyperlinkDemo
{
    // The example loads an Excel file, retrieves a cell's formatted display string via GetStringValue with the DisplayString strategy, uses a regular expression to find an http/https URL, removes any existing hyperlinks on the worksheet, adds a new clickable hyperlink to the same cell with Hyperlinks.Add, optionally replaces the cell value with the URL, and saves the updated workbook.
    class Program
    {
        // Regular expression to detect URLs (http or https)
        private static readonly Regex UrlRegex = new Regex(@"https?://[^\s]+", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure a workbook exists. If not, create a sample workbook.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Work with the first worksheet

                // Define the cell to process (e.g., A1). Adjust as needed.
                string cellName = "A1";
                Cell cell = worksheet.Cells[cellName];

                // Retrieve the cell's formatted (display) string.
                string formattedText = cell.GetStringValue(CellValueFormatStrategy.DisplayString);

                Console.WriteLine($"Cell {cellName} formatted text: \"{formattedText}\"");

                // Detect URL(s) in the formatted text.
                Match match = UrlRegex.Match(formattedText);
                if (match.Success)
                {
                    string url = match.Value;
                    Console.WriteLine($"URL detected: {url}");

                    // Remove any existing hyperlink on this worksheet to avoid duplicates.
                    RemoveAllHyperlinks(worksheet);

                    // Add a clickable hyperlink covering the same cell.
                    // Hyperlinks.Add(firstRow, firstColumn, totalRows, totalColumns, address)
                    worksheet.Hyperlinks.Add(cell.Row, cell.Column, 1, 1, url);

                    // Optionally, set the cell's display text to the URL (or keep original text).
                    // Here we replace the cell value with the URL for clarity.
                    cell.PutValue(url);

                    // Save the modified workbook.
                    workbook.Save(outputPath);
                    Console.WriteLine($"Hyperlink added. Workbook saved as '{outputPath}'.");
                }
                else
                {
                    Console.WriteLine("No URL found in the cell's formatted text. No changes made.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cell sampleCell = ws.Cells["A1"];
                sampleCell.PutValue("Visit https://www.example.com for more information.");
                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Removes all hyperlinks from the specified worksheet.
        /// </summary>
        /// <param name="worksheet">Worksheet from which hyperlinks will be removed.</param>
        private static void RemoveAllHyperlinks(Worksheet worksheet)
        {
            // Iterate in reverse to safely delete items.
            for (int i = worksheet.Hyperlinks.Count - 1; i >= 0; i--)
            {
                try
                {
                    worksheet.Hyperlinks[i].Delete();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to delete hyperlink at index {i}: {ex.Message}");
                }
            }
        }
    }
}
