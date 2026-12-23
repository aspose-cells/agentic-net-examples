// Title: Move a rectangle shape to the back layer and align its top‑left corner with a header cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape to back layer and set absolute position | Align a rectangle shape with a header cell using pixel offsets in Aspose.Cells | Convert row height from points to pixels for shape placement in Aspose.Cells | Set TopToCorner and LeftToCorner properties of a shape in Aspose.Cells .NET | Send a shape behind other objects in an Excel worksheet with Aspose.Cells
// Tags: back layer shape positioning Aspose.Cells | absolute shape coordinates Aspose.Cells | header cell alignment shape Aspose.Cells | row height to pixel conversion Aspose.Cells | rectangle shape addition worksheet Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, formats cell A1 as a header, adds a rectangle shape, moves the shape to the back layer, calculates pixel offsets from the header row height and column width, sets the shape's TopToCorner and LeftToCorner to align it with the header cell, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        const string outputPath = "ShapeBackLayerAligned.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Add a header cell (A1) with styling
            sheet.Cells[0, 0].PutValue("Report Header");
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 14;
            headerStyle.Font.Color = Color.White;
            headerStyle.ForegroundColor = Color.DarkBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            sheet.Cells[0, 0].SetStyle(headerStyle);
            sheet.Cells.SetRowHeight(0, 30); // height in points

            // 3. Add a rectangle shape elsewhere on the sheet
            // Parameters: upper left row, upper left column, top offset, left offset, height, width (pixels)
            Shape shape = sheet.Shapes.AddRectangle(5, 2, 0, 0, 100, 200);
            shape.Name = "DemoShape";
            shape.Fill.FillType = FillType.Solid;
            shape.Fill.SolidFill.Color = Color.LightCoral;
            shape.Line.DashStyle = MsoLineDashStyle.Solid;
            shape.Line.Weight = 2;
            // Note: Line color property may not be available in some versions; omitted for compatibility

            // 4. Send the shape to the back layer
            shape.ToFrontOrBack(-1000);

            // 5. Align the shape's top‑left corner with the header cell (A1)

            // Convert row height from points to pixels (1 point ≈ 1.3333 pixels)
            double rowHeightPoints = sheet.Cells.GetRowHeight(0);
            int headerTopPixels = (int)Math.Round(rowHeightPoints * 1.3333);

            // Get column width of column A in pixels
            int headerLeftPixels = sheet.Cells.GetColumnWidthPixel(0);

            shape.TopToCorner = headerTopPixels;
            shape.LeftToCorner = headerLeftPixels;

            // 6. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex);
        }
    }
}
