// Title: Merge cells Z4:AA4, apply a 45‑degree text rotation, and save as XLSX with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge Z4 to AA4 and rotate text 45 degrees | how to set text rotation on a merged range using Aspose.Cells .NET | save a workbook with merged and rotated cells to XLSX in C# | create a cell range Z4:AA4 and apply a style with Aspose.Cells | example of merging cells and applying text rotation with Aspose.Cells
// Tags: merge cells range Aspose.Cells C# | apply text rotation style Aspose.Cells | save workbook as XLSX Aspose.Cells | create range Z4 AA4 Aspose.Cells | style flag apply to merged range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The C# program opens (or creates) an Excel workbook, merges the cells Z4:AA4 on the first worksheet, applies a 45‑degree text rotation style to the merged range, and saves the result as an XLSX file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;

            // Open existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Opened workbook \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found. Created a new workbook.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the range Z4:AA4 (row index 3, column index 25, 1 row, 2 columns)
            Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange(3, 25, 1, 2);
            mergeRange.Merge();
            Console.WriteLine("Merged cells Z4:AA4.");

            // Create a style with 45‑degree text rotation
            Style style = workbook.CreateStyle();
            style.RotationAngle = 45; // Text rotation angle

            // Apply the style to the merged range
            StyleFlag flag = new StyleFlag { All = true };
            mergeRange.ApplyStyle(style, flag);
            Console.WriteLine("Applied 45° text rotation to the merged range.");

            // Save the workbook as XLSX
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
