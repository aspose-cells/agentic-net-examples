using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddTooltipToShape
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                string outputPath = "InfoBoxWithTooltip.xlsx";

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add a rectangle shape that will act as the InfoBox
                // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
                int topRow = 2;      // Row index (0‑based)
                int top = 0;         // Pixels offset from the top of the row
                int leftColumn = 2;  // Column index (0‑based)
                int left = 0;        // Pixels offset from the left of the column
                int height = 80;     // Height in pixels
                int width = 200;     // Width in pixels

                Shape infoBox = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, topRow, top, leftColumn, left, height, width);
                infoBox.Name = "InfoBox";
                infoBox.Text = "Hover over me for help";

                // Set the tooltip (alternative text) that appears when the user hovers over the shape in Excel
                string customHelpText = "This is a custom help tooltip for the InfoBox shape. It provides additional information to the user.";
                infoBox.AlternativeText = customHelpText;

                // Optional visual formatting (commented out because not supported in all Aspose.Cells versions)
                //infoBox.Line.Weight = 1.5;
                //infoBox.Line.Color = System.Drawing.Color.DarkBlue;
                //infoBox.FillColor = System.Drawing.Color.LightYellow;
                //infoBox.Font.Color = System.Drawing.Color.Black;
                //infoBox.Font.Size = 10;
                //infoBox.Font.IsBold = true;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel and hover over the shape named 'InfoBox' to see the tooltip.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}