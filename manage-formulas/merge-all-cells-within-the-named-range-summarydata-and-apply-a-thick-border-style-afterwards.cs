// Title: Merge the "SummaryData" named range and add a thick black outline border with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge a named range and apply a thick border | How to set outline borders on a merged range using Aspose.Cells .NET | Aspose.Cells example for merging cells in a named range and styling borders | Apply thick black border to a merged range in Excel with Aspose.Cells C# | Retrieve named range and merge cells programmatically with Aspose.Cells
// Tags: merge named range Aspose.Cells C# | set outline border Aspose.Cells | thick border styling Excel Aspose.Cells | range.Merge with border formatting | Aspose.Cells named range manipulation

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, locates the named range "SummaryData", merges all cells within that range, applies a thick black outline border on all sides of the merged area, and saves the modified file as "output.xlsx", with error handling for each step.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input workbook path.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Retrieve the named range "SummaryData".
        Name summaryName = workbook.Worksheets.Names["SummaryData"];
        if (summaryName == null)
        {
            Console.WriteLine("Error: Named range \"SummaryData\" does not exist in the workbook.");
            return;
        }

        // Resolve the named range to an Aspose.Cells.Range object.
        Aspose.Cells.Range summaryRange = workbook.Worksheets.GetRangeByName("SummaryData");
        if (summaryRange == null)
        {
            Console.WriteLine("Error: Unable to resolve the range for \"SummaryData\".");
            return;
        }

        // Merge all cells inside the range.
        try
        {
            summaryRange.Merge();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error merging cells: {ex.Message}");
            return;
        }

        // Apply a thick black border around the merged area.
        try
        {
            summaryRange.SetOutlineBorder(BorderType.LeftBorder,   CellBorderType.Thick, Color.Black);
            summaryRange.SetOutlineBorder(BorderType.RightBorder,  CellBorderType.Thick, Color.Black);
            summaryRange.SetOutlineBorder(BorderType.TopBorder,    CellBorderType.Thick, Color.Black);
            summaryRange.SetOutlineBorder(BorderType.BottomBorder, CellBorderType.Thick, Color.Black);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error applying borders: {ex.Message}");
            return;
        }

        // Save the modified workbook.
        string outputPath = "output.xlsx";
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Success: Merged range and applied thick borders. File saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
