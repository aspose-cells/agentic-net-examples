// Title: C# example: Merge cells B2:C3 on every worksheet and set a light‑gray fill using Aspose.Cells
// Common Searches: Aspose.Cells C# merge a specific range on all worksheets | How to apply a solid light gray background to merged cells with Aspose.Cells | Iterate through each sheet in a workbook and style a merged range in C# | Set background color for B2:C3 after merging across multiple worksheets using Aspose.Cells | C# code to merge cells and apply style in every worksheet of an Excel file
// Tags: merge range B2:C3 across all worksheets Aspose.Cells | solid fill style for merged range Aspose.Cells | iterate workbook worksheets C# Aspose.Cells | light gray background style Aspose.Cells | StyleFlag All property Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The program loads an Excel workbook, creates a solid light‑gray fill style, loops through every worksheet, merges the range B2:C3, applies the style to the merged range, and saves the modified workbook to the specified output file.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length >= 1 ? args[0] : "input.xlsx";
        string outputPath = args.Length >= 2 ? args[1] : "output.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Input file not found: '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Create a style with light gray background
            Style grayStyle = workbook.CreateStyle();
            grayStyle.ForegroundColor = Color.LightGray;
            grayStyle.Pattern = BackgroundType.Solid;

            // Prepare a StyleFlag to apply all style attributes
            StyleFlag flag = new StyleFlag { All = true };

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Create the range B2:C3
                Aspose.Cells.Range range = sheet.Cells.CreateRange("B2", "C3");

                // Merge the cells in the range
                range.Merge();

                // Apply the gray background style to the merged range
                range.ApplyStyle(grayStyle, flag);
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully processed '{inputPath}' and saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
