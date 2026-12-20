// Title: Inherit alternating row background colors from a template using Aspose.Cells CopyStyle in C#
// Common Searches: aspocells copystyle copy background color from template rows c# | c# generate rows with same shading as template using Aspose.Cells | apply alternating row colors when populating Excel with Aspose.Cells C# | copy cell style from one range to another Aspose.Cells example | preserve template row formatting while adding data with Aspose.Cells
// Tags: copystyle range background shading c# | aspocells alternating row style inheritance | excel template row formatting aspocells | c# copy cell style between ranges | aspocells range style copying example | preserve template shading when adding rows

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CopyStyleDemo
{
    // The example loads a template workbook, defines even and odd row style ranges, writes a list of items starting at row 5, and uses Range.CopyStyle to transfer the appropriate background color to each generated row, then auto‑fits columns and saves the result.
    class Program
    {
        static void Main(string[] args)
        {
            const string templatePath = "Template.xlsx";
            const string outputPath = "Result.xlsx";

            // Verify that the template file exists.
            if (!File.Exists(templatePath))
            {
                Console.Error.WriteLine($"ERROR: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // Load the template workbook.
                Workbook workbook = new Workbook(templatePath);
                Worksheet sheet = workbook.Worksheets[0]; // assume data is on the first sheet.
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Identify the style source ranges in the template.
                // ------------------------------------------------------------
                // Row 2 (A2:D2) – light gray background (even rows)
                // Row 3 (A3:D3) – white background (odd rows)
                Aspose.Cells.Range evenStyleRange = cells.CreateRange("A2:D2");
                Aspose.Cells.Range oddStyleRange = cells.CreateRange("A3:D3");

                // ------------------------------------------------------------
                // 2. Prepare data that will be written to the sheet.
                // ------------------------------------------------------------
                var data = new List<(string Item, double Price, int Qty)>
                {
                    ("Apple",  1.20, 10),
                    ("Banana", 0.80, 15),
                    ("Cherry", 2.50, 7),
                    ("Date",   3.00, 5),
                    ("Elder",  1.75, 12)
                };

                // Starting row for generated data (row 4 in this example).
                int startRow = 4; // Excel rows are 0‑based in the API, so row 4 = Excel row 5.

                // ------------------------------------------------------------
                // 3. Write data rows and copy the appropriate style.
                // ------------------------------------------------------------
                for (int i = 0; i < data.Count; i++)
                {
                    int currentRow = startRow + i;

                    // Write the values.
                    cells[currentRow, 0].PutValue(data[i].Item);   // Column A
                    cells[currentRow, 1].PutValue(data[i].Price); // Column B
                    cells[currentRow, 2].PutValue(data[i].Qty);   // Column C
                    cells[currentRow, 3].PutValue(data[i].Price * data[i].Qty); // Column D (total)

                    // Choose source style based on row index (alternating shading).
                    Aspose.Cells.Range sourceRange = (i % 2 == 0) ? evenStyleRange : oddStyleRange;

                    // Destination range covering the same columns.
                    string destAddress = $"A{currentRow + 1}:D{currentRow + 1}";
                    Aspose.Cells.Range destRange = cells.CreateRange(destAddress);

                    // Copy style from the source range to the destination range.
                    destRange.CopyStyle(sourceRange);
                }

                // ------------------------------------------------------------
                // 4. Auto‑fit columns for better appearance.
                // ------------------------------------------------------------
                sheet.AutoFitColumns();

                // ------------------------------------------------------------
                // 5. Save the result.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
