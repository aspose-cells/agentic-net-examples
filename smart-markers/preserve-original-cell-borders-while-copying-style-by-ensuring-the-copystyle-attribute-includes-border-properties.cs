// Title: Preserve cell borders while copying style with Aspose.Cells Range.CopyStyle in C#
// Common Searches: Aspose.Cells C# copy style including borders between worksheets | How to keep cell border formatting when using Range.CopyStyle in .NET | Copy cell formatting with borders using Aspose.Cells Range.CopyStyle method | Preserve original border styles while transferring range style in C# Aspose.Cells
// Tags: range copystyle with borders Aspose.Cells | preserve cell border formatting .NET | Aspose.Cells style transfer between worksheets | copy cell formatting including borders C# | Aspose.Cells Range.CopyStyle example

using System;
using System.Drawing;
using Aspose.Cells;

namespace PreserveBordersDemo
{
    // The example creates a source worksheet with a styled range that includes background color, font settings, and thin black borders, then uses Range.CopyStyle to duplicate the full style to a matching range on a destination worksheet, verifies that the borders are retained, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // -------------------- Source Worksheet --------------------
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Populate source range (A1:C3) with sample data
                Cells srcCells = srcSheet.Cells;
                srcCells["A1"].PutValue("Item");
                srcCells["B1"].PutValue("Qty");
                srcCells["C1"].PutValue("Price");
                srcCells["A2"].PutValue("Apple");
                srcCells["B2"].PutValue(10);
                srcCells["C2"].PutValue(1.5);
                srcCells["A3"].PutValue("Banana");
                srcCells["B3"].PutValue(20);
                srcCells["C3"].PutValue(0.9);

                // Create a style that includes background, font, and borders
                Style srcStyle = workbook.CreateStyle();
                srcStyle.Pattern = BackgroundType.Solid;
                srcStyle.ForegroundColor = Color.LightYellow;
                srcStyle.Font.Name = "Calibri";
                srcStyle.Font.Size = 12;
                srcStyle.Font.IsBold = true;

                // Define thin black borders on all sides
                srcStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                srcStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                srcStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                srcStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                srcStyle.Borders[BorderType.TopBorder].Color = Color.Black;
                srcStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
                srcStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
                srcStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // Apply the style to the source range
                Aspose.Cells.Range srcRange = srcCells.CreateRange("A1:C3");
                srcRange.SetStyle(srcStyle);

                // -------------------- Destination Worksheet --------------------
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "Destination";

                // Create an empty destination range of the same size
                Cells destCells = destSheet.Cells;
                Aspose.Cells.Range destRange = destCells.CreateRange("A1:C3");

                // -------------------- Copy Style --------------------
                // CopyStyle copies all style attributes, including borders.
                destRange.CopyStyle(srcRange);

                // Verify that borders are present by checking one cell's border style
                Cell testCell = destCells["A1"];
                Style testStyle = testCell.GetStyle();

                Console.WriteLine("Destination cell A1 border top style: " + testStyle.Borders[BorderType.TopBorder].LineStyle);
                Console.WriteLine("Destination cell A1 border top color: " + testStyle.Borders[BorderType.TopBorder].Color.Name);

                // -------------------- Save Workbook --------------------
                string outputPath = "PreserveBordersDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
