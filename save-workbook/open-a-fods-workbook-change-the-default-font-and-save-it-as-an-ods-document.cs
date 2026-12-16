// Title: Load a FODS spreadsheet, set the workbook’s default font to Calibri, and save it as an ODS file with Aspose.Cells for .NET
// Common Searches: C# how to load a .fods file with Aspose.Cells and change the default font | Aspose.Cells convert FODS to ODS while applying a new default style in .NET | set workbook default font for all cells using Aspose.Cells C# | apply Calibri font to existing cells in an OpenDocument spreadsheet with Aspose.Cells | save modified OpenDocument Spreadsheet as .ods using Aspose.Cells .NET
// Tags: load FODS workbook Aspose.Cells | set workbook default font Aspose.Cells | apply default style to all cells C# | save as ODS format Aspose.Cells | convert OpenDocument spreadsheet .NET

using System;
using System.IO;
using Aspose.Cells;

// The example demonstrates loading a FODS workbook with Aspose.Cells, updating the workbook's default font to Calibri, optionally applying that font to all existing cells, and then saving the result as an ODS file, including error handling for missing files and runtime exceptions.
class Program
{
    static void Main()
    {
        // Define input and output file paths
        string inputPath = "input.fods";
        string outputPath = "output.ods";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the FODS workbook
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Fods);
            Workbook workbook = new Workbook(inputPath, loadOptions);

            // Change the default font for the workbook
            // This sets the font used by the default style (applied to cells without an explicit style)
            workbook.DefaultStyle.Font.Name = "Calibri";

            // Optionally apply the new default font to all existing cells
            Style defaultStyle = workbook.CreateStyle();
            defaultStyle.Font.Name = "Calibri";
            StyleFlag flag = new StyleFlag { Font = true };
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.Cells.ApplyStyle(defaultStyle, flag);
            }

            // Save the workbook as an ODS file
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"Workbook successfully converted and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
