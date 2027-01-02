using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHyperlinkDemo
{
    class Program
    {
        // Regular expression to detect URLs (http or https)
        private static readonly Regex UrlRegex = new Regex(@"\bhttps?://[^\s]+", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first worksheet

                // Example: process a specific cell (A1). You can change this to iterate over a range if needed.
                string targetCellName = "A1";
                Cell cell = worksheet.Cells[targetCellName];

                // Retrieve the cell's formatted string (applies number/date formatting, etc.)
                // Use CellValueFormatStrategy.DisplayString to get the formatted representation.
                string formattedText = cell.GetStringValue(CellValueFormatStrategy.DisplayString);

                Console.WriteLine($"Cell {targetCellName} formatted text: \"{formattedText}\"");

                // Detect URL inside the formatted text
                Match match = UrlRegex.Match(formattedText);
                if (match.Success)
                {
                    string url = match.Value;
                    Console.WriteLine($"URL detected: {url}");

                    // Add a clickable hyperlink to the same cell
                    // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                    worksheet.Hyperlinks.Add(cell.Row, cell.Column, cell.Row, cell.Column, url);

                    // Optionally, set the displayed text to the URL (or keep original formatted text)
                    cell.PutValue(url);

                    Console.WriteLine($"Hyperlink added to cell {targetCellName}.");
                }
                else
                {
                    Console.WriteLine("No URL found in the cell's formatted text.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}