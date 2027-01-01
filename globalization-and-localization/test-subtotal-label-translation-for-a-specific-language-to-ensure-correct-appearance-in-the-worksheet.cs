// Title: Translate Excel subtotal label to Russian with Aspose.Cells SettableGlobalizationSettings in C#
// Common Searches: C# Aspose.Cells change subtotal total name to Russian | how to set custom subtotal label for sum function using Aspose.Cells | verify translated subtotal label in generated Excel file with Aspose.Cells | globalization settings for subtotal rows in Aspose.Cells C# example | Aspose.Cells Subtotal method label localization tutorial
// Tags: settableglobalizationsettings subtotal label localization | custom total name for sum function Aspose.Cells | excel subtotal row language customization C# | globalization settings for Excel subtotals Aspose.Cells | verify subtotal label translation programmatically | Aspose.Cells Subtotal API with custom label

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot; // For ConsolidationFunction enum

namespace SubtotalLabelTranslationDemo
{
    // The example creates a workbook, fills it with category and amount data, uses SettableGlobalizationSettings to replace the default "Total" label for the Sum function with the Russian word "СУММА", adds a subtotal row grouped by category, scans the worksheet to confirm the translated label appears, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                // Column A – Category, Column B – Amount
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);

                cells["A3"].PutValue("Apple");
                cells["B3"].PutValue(80);

                cells["A4"].PutValue("Orange");
                cells["B4"].PutValue(150);

                cells["A5"].PutValue("Orange");
                cells["B5"].PutValue(70);

                // ------------------------------------------------------------
                // 1. Create custom globalization settings for subtotal label
                // ------------------------------------------------------------
                // The default label for a subtotal row is "Total". We replace it
                // with a Russian translation "СУММА" for the Sum function.
                SettableGlobalizationSettings globalization = new SettableGlobalizationSettings();

                // Set custom total name for the Sum function (used for subtotals)
                globalization.SetTotalName(ConsolidationFunction.Sum, "СУММА");

                // Apply the custom settings to the workbook
                workbook.Settings.GlobalizationSettings = globalization;

                // ------------------------------------------------------------
                // 2. Add a subtotal row (group by column A, sum column B)
                // ------------------------------------------------------------
                // Define the data range for the subtotal operation
                CellArea dataArea = new CellArea
                {
                    StartRow = 1,   // Row 2 (zero‑based)
                    EndRow = 5,     // Row 6 (zero‑based, last data row)
                    StartColumn = 0,
                    EndColumn = 1   // Include both Category and Amount columns
                };

                // Columns to subtotal (column B, index 1)
                int[] totalColumns = new int[] { 1 };

                // Add subtotal: group by column 0 (Category), sum column B
                // Parameters: data area, group column, function, columns to total,
                // replace existing subtotals, insert page breaks, place summary below data
                sheet.Cells.Subtotal(dataArea, 0, ConsolidationFunction.Sum, totalColumns, true, false, true);

                // Recalculate any formulas (not strictly required for this demo)
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 3. Verify that the subtotal label appears in the expected language
                // ------------------------------------------------------------
                string expectedLabel = "СУММА";
                bool labelFound = false;

                for (int row = 0; row <= sheet.Cells.MaxDataRow; row++)
                {
                    string cellValue = sheet.Cells[row, 0].StringValue;
                    if (cellValue == expectedLabel)
                    {
                        Console.WriteLine($"Subtotal label correctly translated at cell A{row + 1}: \"{cellValue}\"");
                        labelFound = true;
                        break;
                    }
                }

                if (!labelFound)
                {
                    Console.WriteLine("Failed to locate the translated subtotal label in the worksheet.");
                }

                // Save the workbook for visual inspection
                string outputPath = "SubtotalTranslationDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
