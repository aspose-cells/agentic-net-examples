using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Create a new style
            Style style = workbook.CreateStyle();

            // Set a thick bottom border and its color
            // Note: In some Aspose.Cells versions the enum member is BottomBorder
            style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
            style.Borders[BorderType.BottomBorder].Color = Color.Black; // optional: set border color

            // Set light yellow fill color
            style.ForegroundColor = Color.LightYellow;
            style.Pattern = BackgroundType.Solid; // solid fill

            // Apply the style to a specific cell (e.g., A1)
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Styled Cell");
            cell.SetStyle(style);

            // Save the workbook
            string outputPath = "StyledWorkbook.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}