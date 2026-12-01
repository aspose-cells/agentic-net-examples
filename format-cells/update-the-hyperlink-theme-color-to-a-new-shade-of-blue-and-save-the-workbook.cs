// Title: Set a custom blue hyperlink theme color and save the Excel workbook with Aspose.Cells for .NET
// Common Searches: how to change the hyperlink theme color to blue using Aspose.Cells in C# | C# example for setting a custom hyperlink theme color with Aspose.Cells SetThemeColor | saving an Excel file after updating the global hyperlink theme color in Aspose.Cells | retrieve the current hyperlink theme color from a workbook using Aspose.Cells .NET | apply a new shade of blue to all hyperlinks in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells SetThemeColor method | modify workbook theme colors programmatically | global hyperlink appearance update Aspose | save workbook as Xlsx with Aspose.Cells | C# Excel theme customization using Aspose

using System;
using System.Drawing;
using Aspose.Cells;

namespace HyperlinkThemeColorUpdater
{
    // The C# program creates a new workbook, adds a hyperlink in cell A1, defines a custom blue shade, updates the workbook's hyperlink theme color via SetThemeColor, verifies the change with GetThemeColor, and saves the file as HyperlinkThemeColorUpdated.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Add a sample hyperlink in cell A1
                Cell hyperlinkCell = cells["A1"];
                hyperlinkCell.PutValue("Visit Aspose");
                // Add hyperlink to the cell (A1)
                worksheet.Hyperlinks.Add(0, 0, 1, 1, "https://www.aspose.com");

                // Define a new shade of blue for the hyperlink theme color
                Color newBlueShade = Color.FromArgb(0, 112, 192);

                // Update the Hyperlink theme color globally in the workbook
                workbook.SetThemeColor(ThemeColorType.Hyperlink, newBlueShade);

                // Verify that the theme color was set correctly
                Color retrievedColor = workbook.GetThemeColor(ThemeColorType.Hyperlink);
                Console.WriteLine($"Hyperlink theme color set to: {retrievedColor}");

                // Save the workbook with the updated hyperlink theme color
                string outputPath = "HyperlinkThemeColorUpdated.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
