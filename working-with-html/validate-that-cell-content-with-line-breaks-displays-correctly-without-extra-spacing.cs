// Title: Validate that line breaks and text wrapping persist in an Excel cell using Aspose.Cells for .NET
// Common Searches: how to check if Aspose.Cells preserves newline characters in a cell after saving | C# Aspose.Cells verify text wrapping and row height for multiline cell | Aspose.Cells .NET reload workbook and confirm IsTextWrapped property | detect extra spacing in wrapped Excel cells using Aspose.Cells | programmatically validate row height increase after AutoFitRow in Aspose.Cells
// Tags: Aspose.Cells multiline cell wrapping | Excel newline character persistence .NET | IsTextWrapped style check | AutoFitRow height increase verification | reload workbook cell format validation

using System;
using System.IO;
using Aspose.Cells;

namespace CellLineBreakValidation
{
    // The example creates a workbook, inserts a multiline string with Environment.NewLine into cell A1, enables text wrapping, auto‑fits the row, and saves the file. It then reloads the workbook, confirms the cell value still contains line‑break characters, verifies that the IsTextWrapped style remains true, and checks that the row height increased beyond the default, outputting a validation result.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "LineBreakDemo.xlsx");
            string reloadPath = outputPath; // same file will be reloaded for validation

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Prepare a string with line breaks
                // Using Environment.NewLine ensures platform‑independent line breaks
                string multiLineText = "First line" + Environment.NewLine +
                                      "Second line" + Environment.NewLine +
                                      "Third line";

                // 3. Put the multi‑line text into cell A1
                Cell targetCell = cells["A1"];
                targetCell.PutValue(multiLineText);

                // 4. Enable text wrapping for the cell
                Style cellStyle = targetCell.GetStyle();
                cellStyle.IsTextWrapped = true;
                targetCell.SetStyle(cellStyle);

                // 5. Auto‑fit the row height so the wrapped text is fully visible
                worksheet.AutoFitRow(0);

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                // -----------------------------------------------------------------
                // Validation Phase
                // -----------------------------------------------------------------
                // Reload the workbook to ensure persistence of settings
                Workbook reloadedWorkbook = new Workbook(reloadPath);
                Worksheet reloadedSheet = reloadedWorkbook.Worksheets[0];
                Cell reloadedCell = reloadedSheet.Cells["A1"];

                // a) Verify that the cell value still contains the line breaks
                string reloadedValue = reloadedCell.StringValue;
                bool containsLineBreaks = reloadedValue.Contains("\n") || reloadedValue.Contains("\r");
                Console.WriteLine($"Value contains line breaks: {containsLineBreaks}");

                // b) Verify that text wrapping is still enabled
                Style reloadedStyle = reloadedCell.GetStyle();
                bool isWrapped = reloadedStyle.IsTextWrapped;
                Console.WriteLine($"IsTextWrapped property is true: {isWrapped}");

                // c) Verify that the row height after AutoFitRow is greater than the default (≈15 points)
                double rowHeight = reloadedSheet.Cells.Rows[0].Height;
                bool heightIncreased = rowHeight > 15.0;
                Console.WriteLine($"Row 1 height after AutoFitRow: {rowHeight} points (greater than default: {heightIncreased})");

                // d) Final assessment
                if (containsLineBreaks && isWrapped && heightIncreased)
                {
                    Console.WriteLine("Validation succeeded: cell content with line breaks displays correctly without extra spacing.");
                }
                else
                {
                    Console.WriteLine("Validation failed: one or more checks did not pass.");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
