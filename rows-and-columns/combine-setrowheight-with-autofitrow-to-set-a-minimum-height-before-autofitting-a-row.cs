// Title: How to set a minimum row height and then AutoFit a wrapped row using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set minimum row height before AutoFitRow | C# AutoFitRow wrapped text keep row height minimum Aspose.Cells | prevent AutoFitRow from reducing row height in Aspose.Cells .NET | example of SetRowHeight followed by AutoFitRow with text wrapping Aspose.Cells | ensure row height stays at least 30 points after AutoFitRow in C#
// Tags: SetRowHeight API Aspose.Cells .NET | AutoFitRow API Aspose.Cells .NET | row height minimum constraint Aspose.Cells | wrapped text row auto‑fit Aspose.Cells | XLSX row height adjustment Aspose.Cells

using System;
using Aspose.Cells;

namespace SetRowHeightAndAutoFitDemo
{
    // The example creates a new workbook, writes a long wrapped text into cell A1, enables text wrapping, sets a minimum row height with SetRowHeight, captures the height, auto‑fits the row using AutoFitRow, verifies the final height does not fall below the defined minimum, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "SetRowHeightAndAutoFitDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate a cell with long text that requires wrapping
                const int targetRow = 0; // zero‑based index (first row)
                const string longText = "This is a very long piece of text that will demonstrate how AutoFitRow works when the row contains wrapped content. " +
                                        "The text is intentionally verbose to force the row to expand.";
                worksheet.Cells["A1"].PutValue(longText);

                // 3. Enable text wrapping for the cell
                Style style = worksheet.Cells["A1"].GetStyle();
                style.IsTextWrapped = true;
                worksheet.Cells["A1"].SetStyle(style);

                // 4. Define a minimum row height (in points). For example, 30 points.
                const double minimumHeight = 30.0;

                // 5. Apply the minimum height using SetRowHeight (exact signature)
                //    This method belongs to the Cells collection.
                worksheet.Cells.SetRowHeight(targetRow, minimumHeight);
                Console.WriteLine($"Row {targetRow + 1} height set to minimum of {minimumHeight} points.");

                // 6. Capture the height after setting the minimum (before autofit)
                double heightBeforeAutoFit = worksheet.Cells.GetRowHeight(targetRow);
                Console.WriteLine($"Height before AutoFitRow: {heightBeforeAutoFit} points.");

                // 7. Auto‑fit the row. This will increase the height if the wrapped text needs more space.
                worksheet.AutoFitRow(targetRow);
                Console.WriteLine($"AutoFitRow executed for row {targetRow + 1}.");

                // 8. Retrieve the final height after autofit
                double finalHeight = worksheet.Cells.GetRowHeight(targetRow);
                Console.WriteLine($"Height after AutoFitRow: {finalHeight} points.");

                // 9. Ensure the final height is not less than the defined minimum.
                //    (AutoFitRow may reduce the height if the content is smaller than the minimum.)
                if (finalHeight < minimumHeight)
                {
                    worksheet.Cells.SetRowHeight(targetRow, minimumHeight);
                    finalHeight = minimumHeight;
                    Console.WriteLine($"Final height was below minimum; reset to {minimumHeight} points.");
                }

                // 10. Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
