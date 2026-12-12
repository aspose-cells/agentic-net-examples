// Title: Transfer only cell values from a source range to a destination range on another worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to copy only values from one worksheet range to another using Aspose.Cells C# | Aspose.Cells copy cell values without preserving formatting | C# example to move Excel range values between worksheets | using CopyValue method to transfer data between worksheets in Aspose.Cells | copy values only between worksheets with Aspose.Cells .NET
// Tags: CopyValue method Aspose.Cells | range value transfer between worksheets C# | copy cell values without formatting Aspose.Cells | Aspose.Cells worksheet value copy | Excel range value migration .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads source.xlsx, defines a source range (A1:C5) on the first worksheet, creates a matching destination range starting at E1 on the second worksheet, and calls srcRange.CopyValue(dstRange) to copy only the cell values—excluding formatting, formulas, and comments—before saving the result to result.xlsx.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "source.xlsx";
        string outputPath = "result.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Ensure there are at least two worksheets.
        if (workbook.Worksheets.Count < 2)
        {
            workbook.Worksheets.Add();
        }

        // Get source and destination worksheets.
        Worksheet srcSheet = workbook.Worksheets[0]; // first worksheet
        Worksheet dstSheet = workbook.Worksheets[1]; // second worksheet

        // Define the source range (e.g., A1:C5).
        string srcAddress = "A1:C5";
        Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange(srcAddress);

        // Define the destination range starting at cell E1.
        int dstStartRow = 0;      // zero‑based index (row 1)
        int dstStartColumn = 4;   // zero‑based index (column E)
        int dstEndRow = dstStartRow + srcRange.RowCount - 1;
        int dstEndColumn = dstStartColumn + srcRange.ColumnCount - 1;
        Aspose.Cells.Range dstRange = dstSheet.Cells.CreateRange(dstStartRow, dstStartColumn, dstEndRow, dstEndColumn);

        // Transfer only the values (no formatting, formulas, comments, etc.).
        try
        {
            srcRange.CopyValue(dstRange);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during value copy: {ex.Message}");
            return;
        }

        // Ensure the output directory exists.
        try
        {
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
            return;
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Values transferred successfully. Output saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
