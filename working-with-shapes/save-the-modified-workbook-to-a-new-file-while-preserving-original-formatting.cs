// Title: Save a modified Excel workbook to a new .xlsx file while preserving original formatting using Aspose.Cells for .NET (C#)
// Common Searches: how to save an edited Excel workbook without losing cell styles using Aspose.Cells in C# | Aspose.Cells preserve original formatting when writing a modified workbook to a new file | C# code to change a cell value and keep existing formatting on save with Aspose.Cells | save workbook to a different file name while retaining fonts and colors using Aspose.Cells .NET | Aspose.Cells .NET example for updating a cell and exporting the workbook with unchanged formatting
// Tags: Aspose.Cells workbook.Save with style retention | export modified Excel preserving cell appearance .NET | C# save workbook to new file without style loss | write updated workbook to .xlsx maintaining formatting | Aspose.Cells SaveFormat.Xlsx retain original styles

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// Loads an existing Excel file (or creates a sample one), updates the value of a cell without altering its style, and saves the workbook to a new .xlsx file, ensuring all original formatting such as fonts, colors, and patterns remains unchanged.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output_modified.xlsx";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a new workbook with some formatting to demonstrate preservation
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Header cell with bold font and background color
                cells["A1"].PutValue("Header");
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightBlue;
                headerStyle.Pattern = BackgroundType.Solid;
                cells["A1"].SetStyle(headerStyle);

                // Data cell
                cells["A2"].PutValue("Original Data");

                // Save the sample workbook so we have an input file for subsequent runs
                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook at \"{inputPath}\".");
            }

            // Perform a modification – change a cell value without altering its style
            Worksheet sheet = workbook.Worksheets[0];
            // Ensure the target cell exists; if not, create it
            if (sheet.Cells["B2"].GetStyle() == null)
            {
                // Optionally copy style from another cell if needed
                sheet.Cells["B2"].PutValue("Modified");
            }
            else
            {
                sheet.Cells["B2"].PutValue("Modified");
            }

            // Save the modified workbook to a new file while preserving all original formatting
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to \"{outputPath}\" with original formatting preserved.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
