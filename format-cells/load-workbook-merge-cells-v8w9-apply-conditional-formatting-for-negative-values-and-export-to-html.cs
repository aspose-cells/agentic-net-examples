using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsMergeConditionalHtml
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet wsNew = workbook.Worksheets[0];
                    wsNew.Name = "SampleData";

                    // Sample numeric data for conditional formatting demo
                    wsNew.Cells["V8"].PutValue(10);
                    wsNew.Cells["V9"].PutValue(-5);
                    wsNew.Cells["W8"].PutValue(15);
                    wsNew.Cells["W9"].PutValue(-12);

                    Console.WriteLine("Created a new workbook with sample data because the input file was not found.");
                }

                // -------------------------------------------------
                // 1. Merge cells V8:W9
                // -------------------------------------------------
                // Row index is zero‑based (row 8 -> 7), column V -> 21
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Cells.Merge(7, 21, 2, 2); // Merge rows 8‑9 and columns V‑W
                Console.WriteLine("Merged cells V8:W9.");

                // -------------------------------------------------
                // 2. Apply conditional formatting for negative values
                // -------------------------------------------------
                // Define the range for the formatting
                string rangeAddress = "V8:W9";

                // Add a new conditional formatting collection
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

                // Add a condition: cell value less than 0
                int conditionIndex = cfCollection.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.LessThan,
                    "0",
                    null); // formula2 not required for this condition

                // Retrieve the created condition
                FormatCondition condition = cfCollection[conditionIndex];

                // Style to apply when the condition is true
                Style negativeStyle = workbook.CreateStyle();
                negativeStyle.Font.Color = Color.Red;
                negativeStyle.Font.IsBold = true;
                condition.Style = negativeStyle;

                // Apply the conditional formatting to the desired range
                // Build CellArea manually (zero‑based indices)
                CellArea area = new CellArea
                {
                    StartRow = 7,   // V8 row
                    StartColumn = 21, // V column
                    EndRow = 8,     // V9 row
                    EndColumn = 22   // W column
                };
                cfCollection.AddArea(area);
                Console.WriteLine("Added conditional formatting for negative values in range V8:W9.");

                // -------------------------------------------------
                // 3. Export the workbook to HTML
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully saved as HTML to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}