// Title: C# – Load an Excel workbook, merge cells C6 to E7, apply bold font, and save as XLSX with Aspose.Cells
// Common Searches: how to merge cells C6:E7 and set text bold using Aspose.Cells in C# | Aspose.Cells C# load workbook, merge a range and save as a new XLSX file | apply bold style to a merged cell range with Aspose.Cells .NET | merge a rectangular range and format font before exporting Excel using Aspose.Cells | C# Aspose.Cells example for merging cells and applying font styling
// Tags: merge cell range C6:E7 Aspose.Cells | bold font style for merged cells .NET | load workbook and export as XLSX Aspose.Cells | create and merge range C6:E7 | apply style flag all cells bold Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// Loads an existing XLSX workbook, merges the cells from C6 to E7 on the first worksheet, applies a bold font style to the merged range, and saves the modified workbook as a new XLSX file using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "merged_output.xlsx";

        // Verify the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from disk
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (or change the index/name as required)
            Worksheet worksheet = workbook.Worksheets[0];

            // Create the range C6:E7 (use fully qualified type to avoid ambiguity with System.Range)
            Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("C6", "E7");

            // Merge the cells in the range
            mergeRange.Merge();

            // Create a style with bold font
            Style boldStyle = workbook.CreateStyle();
            boldStyle.Font.IsBold = true;

            // Apply the style to the merged range (apply to all cells in the range)
            StyleFlag flag = new StyleFlag { All = true };
            mergeRange.ApplyStyle(boldStyle, flag);

            // Save the modified workbook as XLSX
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
