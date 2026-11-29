// Title: Copy a range with data, formulas, and formatting to another worksheet using PasteOptions in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range with formulas and style to a different worksheet | How to duplicate a styled Excel range to another sheet using PasteOptions in .NET | Copy range A1:C4 preserving formulas and cell formatting with Aspose.Cells | Using PasteOptions.PasteType.All to replicate a range in a new worksheet in C# | Duplicate Excel range including borders and background color with Aspose.Cells API
// Tags: Aspose.Cells range copy using PasteOptions | preserve formulas and formatting during range duplication | copy styled range to another worksheet in C# | full range copy with PasteType.All | duplicate Excel range with borders and background color

using System;
using Aspose.Cells;
using System.Drawing;

namespace DuplicateRangeDemo
{
    // Demonstrates how to duplicate a cell range that includes values, formulas, and applied styles from one worksheet to another worksheet using Aspose.Cells for .NET, employing PasteOptions with PasteType.All and recalculating formulas before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------- Source Worksheet --------------------
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Populate source range with data, formulas and style
                srcSheet.Cells["A1"].PutValue("Item");
                srcSheet.Cells["B1"].PutValue("Quantity");
                srcSheet.Cells["C1"].PutValue("Total");

                srcSheet.Cells["A2"].PutValue("Apple");
                srcSheet.Cells["B2"].PutValue(10);
                srcSheet.Cells["C2"].Formula = "=B2*1.5";

                srcSheet.Cells["A3"].PutValue("Banana");
                srcSheet.Cells["B3"].PutValue(5);
                srcSheet.Cells["C3"].Formula = "=B3*0.8";

                srcSheet.Cells["A4"].PutValue("Orange");
                srcSheet.Cells["B4"].PutValue(8);
                srcSheet.Cells["C4"].Formula = "=B4*1.2";

                // Apply a style to the whole source range (A1:C4)
                Style style = workbook.CreateStyle();
                style.Font.Name = "Calibri";
                style.Font.Size = 12;
                style.Font.IsBold = true;
                style.ForegroundColor = Color.LightYellow;
                style.Pattern = BackgroundType.Solid;
                style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange("A1:C4");
                srcRange.ApplyStyle(style, new StyleFlag { All = true });

                // -------------------- Destination Worksheet --------------------
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "Destination";

                // Destination range starting at E1 (size matches source range)
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange("E1:G4");

                // Configure paste options – only PasteType is required for full copy
                PasteOptions pasteOptions = new PasteOptions
                {
                    PasteType = PasteType.All
                };

                // Copy source range to destination range using the paste options
                destRange.Copy(srcRange, pasteOptions);

                // Recalculate formulas in the workbook
                workbook.CalculateFormula();

                // Save the workbook
                string outputPath = "DuplicateRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Range duplicated successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while duplicating the range:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
