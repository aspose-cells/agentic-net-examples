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
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Create a new style object
            Style style = workbook.CreateStyle();

            // ---------- Configure the left border ----------
            // Set the left border line style to Thick and a dark blue color
            style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
            style.Borders[BorderType.LeftBorder].Color = Color.DarkBlue;

            // ---------- Configure the background fill ----------
            // Use a solid fill pattern with a light blue foreground color
            style.Pattern = BackgroundType.Solid;
            style.ForegroundColor = Color.LightBlue;

            // ---------- Define which parts of the style should be applied ----------
            // Apply border settings and cell shading (background) settings
            StyleFlag flag = new StyleFlag
            {
                Borders = true,
                CellShading = true
            };

            // Apply the style to cell A1
            Cell targetCell = cells["A1"];
            targetCell.PutValue("Styled Cell");
            targetCell.SetStyle(style, flag);

            // Save the workbook
            string outputPath = "StyledCell.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}