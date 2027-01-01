// Title: Copy background shading from a template row to generated rows using Aspose.Cells CopyStyle in C#
// Common Searches: asp.net copy row background color with Aspose.Cells CopyStyle in C# | generate Excel rows that inherit template shading using Aspose.Cells | how to duplicate cell style from a source range to new rows in C# Aspose.Cells | apply template row formatting to multiple rows with Aspose.Cells CopyStyle | copystyle method example for preserving background color in Excel files C#
// Tags: copystyle method aspose.cells c# | inherit row background aspose.cells | template row shading duplication aspose.cells | excel range style copy aspose.cells | apply background color to generated rows aspose.cells

using System;
using System.IO;
using Aspose.Cells;
using ARange = Aspose.Cells.Range;

namespace CopyStyleDemo
{
    // The example loads a template workbook, extracts the style (including background shading) from range A2:D2, and uses the CopyStyle method to apply that style to rows 3‑10 (A3:D3 to A10:D10). Each generated row is filled with sample data, the output directory is created if needed, and the workbook is saved as output.xlsx with error handling for file‑related issues.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template and the result workbook.
            string templatePath = "template.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the template file exists before loading.
                if (!File.Exists(templatePath))
                {
                    Console.Error.WriteLine($"Template file not found: \"{templatePath}\"");
                    return;
                }

                // Load the template workbook.
                Workbook workbook = new Workbook(templatePath);
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Identify the source range that contains the desired shading.
                //    In this example we assume the template has a styled row at A2:D2.
                // ------------------------------------------------------------
                ARange sourceRange = sheet.Cells.CreateRange("A2:D2");

                // Retrieve the style of the first cell in the source range for logging.
                Style sourceStyle = sourceRange[0, 0].GetStyle();
                Console.WriteLine($"Source range pattern: {sourceStyle.Pattern}");

                // ------------------------------------------------------------
                // 2. Generate new rows and inherit the background (and any other) style.
                // ------------------------------------------------------------
                int firstGeneratedRow = 3; // Row numbers are 1‑based in the Excel UI.
                int lastGeneratedRow = 10;

                for (int row = firstGeneratedRow; row <= lastGeneratedRow; row++)
                {
                    // Define the destination range for the current row (e.g., A3:D3, A4:D4, …).
                    string destAddress = $"A{row}:D{row}";
                    ARange destRange = sheet.Cells.CreateRange(destAddress);

                    // Copy the entire style from the source range to the destination range.
                    destRange.CopyStyle(sourceRange);

                    // Optionally fill the row with sample data so the style is visible.
                    for (int col = 0; col < 4; col++) // Columns A (0) to D (3)
                    {
                        Cell cell = sheet.Cells[row - 1, col]; // Zero‑based indices for Cells[row, col]
                        cell.PutValue($"R{row}C{col + 1}");
                    }
                }

                // ------------------------------------------------------------
                // 3. Save the modified workbook.
                // ------------------------------------------------------------
                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception (file not found, permission issues, etc.) will be reported here.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
