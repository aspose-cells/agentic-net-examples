// Title: How to highlight cells with dates in dd/MM/yyyy format within J1:J30 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# find cells with dd/MM/yyyy pattern in column J | apply regex to Excel range J1:J30 using Aspose.Cells .NET | highlight date strings formatted as dd/MM/yyyy in a specific range with Aspose.Cells | C# code to search and style cells matching a date regex in an Excel workbook | using Aspose.Cells to validate and color cells containing dates in dd/MM/yyyy format
// Tags: Aspose.Cells regex date highlighting | C# Excel range regex search | style cells based on date pattern | validate dd/MM/yyyy format in Excel | process J1:J30 with Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsRegexDateSearch
{
    // The example loads an Excel workbook, defines the range J1:J30, and uses a compiled regular expression (^\d{2}/\d{2}/\d{4}$) to detect cells whose displayed text matches the dd/MM/yyyy date format. Matching cells are highlighted with a yellow background style, the number of matches is logged, and the modified workbook is saved as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Use the first worksheet (or change index/name as required)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range J1:J30
                int startRow = 0;   // Row index is zero‑based (J1 -> row 0)
                int endRow = 29;    // J30 -> row 29
                int columnIndex = 9; // Column J is the 10th column (zero‑based index 9)

                // Prepare a style to highlight matching cells
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.ForegroundColor = Color.Yellow;
                highlightStyle.Pattern = BackgroundType.Solid;
                StyleFlag styleFlag = new StyleFlag
                {
                    CellShading = true
                };

                // Regular expression for dates in dd/MM/yyyy format
                string datePattern = @"^\d{2}/\d{2}/\d{4}$";
                Regex regex = new Regex(datePattern, RegexOptions.Compiled);

                int matchCount = 0;

                // Iterate through the cells in the specified range
                for (int row = startRow; row <= endRow; row++)
                {
                    Cell cell = worksheet.Cells[row, columnIndex];
                    // Get the cell's displayed string (works for both text and formatted dates)
                    string cellText = cell.StringValue?.Trim() ?? string.Empty;

                    if (regex.IsMatch(cellText))
                    {
                        // Highlight the cell
                        cell.SetStyle(highlightStyle, styleFlag);
                        matchCount++;
                        Console.WriteLine($"Match found at {cell.Name}: \"{cellText}\"");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. {matchCount} matching cell(s) highlighted.");
                Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
