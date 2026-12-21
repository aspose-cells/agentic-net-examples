// Title: Dynamically adjust Excel row height to fit the tallest cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells AutoFitRow each row based on longest cell text | How to set Excel row height programmatically with Aspose.Cells .NET | Measure cell text size in points and auto‑fit rows using Aspose.Cells C# | Iterate worksheet rows and apply dynamic row height in an existing workbook with Aspose.Cells | Adjust Excel row height to content after loading a workbook via Aspose.Cells
// Tags: Aspose.Cells AutoFitRow C# | dynamic Excel row height .NET | row height based on cell content Aspose | programmatic row height adjustment Excel C# | iterate worksheet rows Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an existing workbook (or creates one), applies varied fonts, determines the last used row, and loops through each row calling worksheet.AutoFitRow to automatically set the row height according to the tallest cell content. It logs the calculated height in points and saves the workbook with the updated dynamic row heights.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output_dynamic_row_height.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook or create a sample one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sample";

                ws.Cells["A1"].PutValue("Short");
                ws.Cells["B1"].PutValue("A bit longer text");
                ws.Cells["C1"].PutValue("This is a considerably longer piece of text that should increase the row height.");

                ws.Cells["A2"].PutValue("Another short");
                ws.Cells["B2"].PutValue("Medium length text for testing");
                ws.Cells["C2"].PutValue("Very very long text that will definitely need more vertical space than the other cells in this row.");

                ws.Cells["A3"].PutValue("Tiny");
                ws.Cells["B3"].PutValue("Medium");
                ws.Cells["C3"].PutValue("Long text");

                // Apply different fonts to demonstrate measurement
                Style styleC1 = ws.Cells["C1"].GetStyle();
                styleC1.Font.Name = "Arial";
                styleC1.Font.Size = 12;
                ws.Cells["C1"].SetStyle(styleC1);

                Style styleC2 = ws.Cells["C2"].GetStyle();
                styleC2.Font.Name = "Times New Roman";
                styleC2.Font.Size = 14;
                ws.Cells["C2"].SetStyle(styleC2);

                Style styleC3 = ws.Cells["C3"].GetStyle();
                styleC3.Font.Name = "Calibri";
                styleC3.Font.Size = 10;
                ws.Cells["C3"].SetStyle(styleC3);

                Console.WriteLine("Created a sample workbook because the input file was not found.");
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the last used row
            int maxRow = worksheet.Cells.MaxDataRow;

            // Auto‑fit each row based on its content
            for (int row = 0; row <= maxRow; row++)
            {
                try
                {
                    worksheet.AutoFitRow(row);
                    double height = worksheet.Cells.Rows[row].Height;
                    Console.WriteLine($"Row {row + 1}: auto‑fitted height = {height:F2} points.");
                }
                catch (Exception exRow)
                {
                    Console.WriteLine($"Failed to auto‑fit row {row + 1}: {exRow.Message}");
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with dynamic row heights to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
