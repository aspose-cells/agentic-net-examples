// Title: Unmerge the merged range D4:G4 and reset each cell's horizontal alignment to left using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unmerge cells D4 to G4 and apply left alignment | programmatically unmerge a merged block in Excel with Aspose.Cells .NET | set horizontal alignment for each cell after unmerging a range using Aspose.Cells | C# example to unmerge D4:G4 and change text alignment in a workbook | Aspose.Cells range.UnMerge method and cell style update tutorial
// Tags: Aspose.Cells range unmerge C# | Excel cell left horizontal alignment Aspose.Cells | modify merged cells Aspose.Cells .NET | Aspose.Cells style adjustment after unmerge | C# unmerge Excel range D4:G4

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, accesses the first worksheet, creates a range for D4:G4, unmerges it, then iterates over each cell in the former merged block to set the horizontal alignment to left, and finally saves the updated workbook.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output_unmerged.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the merged range D4:G4 (use fully qualified Aspose.Cells.Range to avoid ambiguity)
            Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange("D4", "G4");

            // Unmerge the range
            mergedRange.UnMerge();

            // After unmerging, set each individual cell's horizontal alignment to Left
            int startRow = 3; // Row 4 (zero‑based)
            int endRow   = 3; // Only one row in this case
            int startCol = 3; // Column D (zero‑based)
            int endCol   = 6; // Column G (zero‑based)

            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    try
                    {
                        // Retrieve the cell
                        Cell cell = worksheet.Cells[row, col];

                        // Get the current style, modify alignment, and apply it back
                        Style style = cell.GetStyle();
                        style.HorizontalAlignment = TextAlignmentType.Left;
                        cell.SetStyle(style);
                    }
                    catch (Exception exCell)
                    {
                        Console.WriteLine($"Failed to set style for cell [{row}, {col}]: {exCell.Message}");
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully unmerged D4:G4 and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
