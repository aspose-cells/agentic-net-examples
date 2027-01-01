// Title: Save a modified workbook to XLSX while preserving existing formatting with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells save workbook to XLSX without losing cell styles | How to keep original Excel formatting when using OoxmlSaveOptions in .NET | Add a new row and export updated Excel file while preserving formatting with Aspose.Cells | Saving modified workbook with Aspose.Cells while retaining header colors | Using SaveFormat.Xlsx and OoxmlSaveOptions to preserve styles in C#
// Tags: Aspose.Cells OoxmlSaveOptions usage | XLSX save with original styles Aspose.Cells | C# add row to Excel workbook Aspose.Cells | Workbook.Save with CreateDirectory option | Retain header formatting Aspose.Cells export

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The example loads an existing XLSX file (or creates a sample workbook), adds a new data row, and saves the workbook to a new XLSX file using OoxmlSaveOptions, ensuring that all original cell styles and formatting are retained.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output_modified.xlsx";

        // Ensure the Aspose.Cells license is set if you have one.
        // License license = new License();
        // license.SetLicense("Aspose.Cells.lic");

        Workbook workbook = null;

        // Load existing workbook or create a new one
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            try
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";
                ws.Cells["A1"].PutValue("Name");
                ws.Cells["B1"].PutValue("Score");
                ws.Cells["A2"].PutValue("Alice");
                ws.Cells["B2"].PutValue(85);
                ws.Cells["A3"].PutValue("Bob");
                ws.Cells["B3"].PutValue(92);

                // Apply header formatting
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                ws.Cells["A1"].SetStyle(headerStyle);
                ws.Cells["B1"].SetStyle(headerStyle);

                Console.WriteLine("Created a sample workbook because the input file was not found.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                return;
            }
        }

        // Modify the workbook – add a new row with data
        try
        {
            Worksheet sheet = workbook.Worksheets[0];
            int newRow = sheet.Cells.MaxDataRow + 1;
            sheet.Cells[newRow, 0].PutValue("Charlie");
            sheet.Cells[newRow, 1].PutValue(78);
            Console.WriteLine($"Added a new row at index {newRow}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error modifying workbook: {ex.Message}");
            workbook?.Dispose();
            return;
        }

        // Prepare save options that preserve original formatting (default behavior)
        OoxmlSaveOptions saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx)
        {
            CreateDirectory = true
        };

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with original formatting preserved.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
        finally
        {
            workbook?.Dispose();
        }
    }
}
