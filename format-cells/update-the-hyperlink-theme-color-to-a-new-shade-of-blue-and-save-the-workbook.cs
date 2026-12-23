using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Define the new shade of blue for hyperlinks (RGB 0,112,192)
            Color newHyperlinkBlue = Color.FromArgb(0, 112, 192);

            // Update the global Hyperlink theme color
            workbook.SetThemeColor(ThemeColorType.Hyperlink, newHyperlinkBlue);

            // OPTIONAL: Add a sample hyperlink to demonstrate the new color
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Click here to open Aspose website");

            // Add hyperlink to cell A1 via the worksheet's Hyperlink collection
            sheet.Hyperlinks.Add("A1", 0, 0, "https://www.aspose.com");

            // Apply the built‑in Hyperlink style (uses the theme color)
            Style hyperlinkStyle = workbook.CreateStyle();
            hyperlinkStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Hyperlink, 0);
            hyperlinkStyle.Font.Underline = FontUnderlineType.Single;
            cell.SetStyle(hyperlinkStyle);

            // Save the workbook
            string outputPath = "UpdatedHyperlinkTheme.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully with updated hyperlink theme color at '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}