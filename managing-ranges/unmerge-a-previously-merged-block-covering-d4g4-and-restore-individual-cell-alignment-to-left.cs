// Title: Unmerge the D4:G4 range and set each cell’s horizontal alignment to left with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unmerge a merged range D4:G4 and apply left alignment | How to programmatically remove merged cells and reset alignment in Excel using Aspose.Cells | Aspose.Cells example for unmerging cells and setting horizontal alignment to left | Unmerge cells D4 to G4 with Aspose.Cells and update cell style in .NET | Remove merged block and set left text alignment in Excel via Aspose.Cells C# code
// Tags: unmerge range Aspose.Cells C# | set horizontal alignment left Aspose.Cells | modify merged cells Excel Aspose.Cells | Aspose.Cells cell style update example | Excel range operations Aspose.Cells .NET | C# Aspose.Cells cell formatting

using System;
using System.IO;
using Aspose.Cells;

// This C# program loads an Excel workbook, creates a range for D4:G4, calls UnMerge to break any merged cells, then iterates each cell in that former block to set its horizontal alignment to left, and finally saves the workbook. It includes error handling for missing files and I/O issues.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the range D4:G4
            Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange("D4", "G4");

            // Unmerge the range (no exception if it is not merged)
            mergedRange.UnMerge();
            Console.WriteLine("Range D4:G4 has been unmerged (if it was merged).");

            // Restore left alignment for each cell in the former merged block
            int startRow = 3; // D4 row index (zero‑based)
            int endRow   = 3; // only one row
            int startCol = 3; // D column index (zero‑based)
            int endCol   = 6; // G column index (zero‑based)

            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    try
                    {
                        Cell cell = worksheet.Cells[row, col];
                        Style style = cell.GetStyle();
                        style.HorizontalAlignment = TextAlignmentType.Left;
                        cell.SetStyle(style);
                    }
                    catch (Exception cellEx)
                    {
                        Console.WriteLine($"Failed to set alignment for cell [{row}, {col}]: {cellEx.Message}");
                    }
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
