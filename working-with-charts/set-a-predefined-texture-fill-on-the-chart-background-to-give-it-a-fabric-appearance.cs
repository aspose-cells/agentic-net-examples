using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the texture image that will be used as a fabric background.
        // Ensure that this file exists in the same folder as the executable or provide a full path.
        string texturePath = "fabric.png";

        if (!File.Exists(texturePath))
        {
            Console.WriteLine($"Error: Texture image file \"{texturePath}\" not found.");
            return;
        }

        try
        {
            // Load the texture image bytes.
            byte[] textureBytes = File.ReadAllBytes(texturePath);

            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data for the chart.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["B4"].PutValue(180);

            // Add a column chart.
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart.
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // -----------------------------------------------------------------
            // Apply a predefined texture fill (fabric) to the chart background.
            // -----------------------------------------------------------------
            // The chart background is represented by ChartArea.Area.
            // Set the FillType to Texture and assign the image data.
            chart.ChartArea.Area.FillFormat.FillType = FillType.Texture;
            chart.ChartArea.Area.FillFormat.TextureFill.ImageData = textureBytes;

            // Optionally, adjust the texture scaling (0.0 to 1.0). 1.0 means original size.
            chart.ChartArea.Area.FillFormat.TextureFill.Scale = 1.0;

            // Save the workbook.
            string outputPath = "ChartWithFabricBackground.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the chart with texture fill:");
            Console.WriteLine(ex.Message);
        }
    }
}