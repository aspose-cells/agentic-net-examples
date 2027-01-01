// Title: Copy currency number format between worksheets using CopyStyle in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells copy style with currency number format from one sheet to another | How to preserve built‑in number format when using Range.CopyStyle in Aspose.Cells .NET | Example of transferring cell style and number format with CopyStyle in Excel using Aspose.Cells C# | CopyStyle method to retain currency formatting across worksheets in an XLSX file | Aspose.Cells copy style including number format for Excel workbooks in C#
// Tags: Range.CopyStyle currency format .NET | transfer cell style between worksheets Aspose.Cells | preserve built‑in number format Excel C# | apply currency style to destination range Aspose.Cells | copy style with number format XLSX C#

using System;
using System.Drawing;
using Aspose.Cells;

namespace CopyStyleNumberFormatDemo
{
    // The sample creates a workbook with a source sheet where a currency style (built‑in number format 5) is applied to cells B2:B4. It then adds a destination sheet with identical data, copies the style from the source range to the destination range using destRange.CopyStyle(srcRange), verifies that the Number property remains 5 for each destination cell, and saves the workbook as an XLSX file, demonstrating how to retain currency formatting when copying styles between worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------
                // 1. Prepare source worksheet
                // ------------------------------
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Populate some data in the source range
                srcSheet.Cells["A1"].PutValue("Item");
                srcSheet.Cells["B1"].PutValue("Price");
                srcSheet.Cells["A2"].PutValue("Apple");
                srcSheet.Cells["B2"].PutValue(1.25);
                srcSheet.Cells["A3"].PutValue("Banana");
                srcSheet.Cells["B3"].PutValue(0.75);
                srcSheet.Cells["A4"].PutValue("Cherry");
                srcSheet.Cells["B4"].PutValue(2.10);

                // Create a style that uses a currency number format (built‑in format 5 = "$#,##0_);($#,##0)")
                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Number = 5;               // Currency format with symbol
                currencyStyle.Font.Name = "Calibri";
                currencyStyle.Font.Size = 11;
                currencyStyle.ForegroundColor = Color.LightYellow;
                currencyStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the source range B2:B4 (the price column)
                Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange("B2:B4");
                srcRange.SetStyle(currencyStyle);

                // ------------------------------
                // 2. Prepare destination worksheet
                // ------------------------------
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "Destination";

                // Populate the same structure (without any formatting)
                destSheet.Cells["A1"].PutValue("Item");
                destSheet.Cells["B1"].PutValue("Price");
                destSheet.Cells["A2"].PutValue("Apple");
                destSheet.Cells["B2"].PutValue(1.25);
                destSheet.Cells["A3"].PutValue("Banana");
                destSheet.Cells["B3"].PutValue(0.75);
                destSheet.Cells["A4"].PutValue("Cherry");
                destSheet.Cells["B4"].PutValue(2.10);

                // Create the destination range that will receive the style
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange("B2:B4");

                // ------------------------------
                // 3. Copy style (including number format) from source to destination
                // ------------------------------
                destRange.CopyStyle(srcRange);

                // ------------------------------
                // 4. Verify that the number format (currency) was copied
                // ------------------------------
                Console.WriteLine("Verifying copied number formats:");
                for (int row = 2; row <= 4; row++)
                {
                    // Column B has index 1
                    Cell destCell = destSheet.Cells[row, 1];
                    Style destStyle = destCell.GetStyle();

                    // The Number property should be 5 (currency) after copying
                    Console.WriteLine($"Cell {destCell.Name}: Value = {destCell.Value}, NumberFormat = {destStyle.Number} (expected 5)");
                }

                // ------------------------------
                // 5. Save the workbook
                // ------------------------------
                string outputPath = "CopyStyleNumberFormatDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'. Open it to see the currency formatting applied to the destination sheet.");
            }
            catch (Exception ex)
            {
                // Report any errors clearly
                Console.Error.WriteLine("An error occurred while executing the CopyStyle demo:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
