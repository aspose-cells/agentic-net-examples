using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Add a TextBox shape at cell B2 (row 1, column 1) with size 200x100 points
            // Worksheet.TextBoxes.Add returns the index of the newly added TextBox
            int textBoxIndex = sheet.TextBoxes.Add(1, 1, 100, 200);
            TextBox textBox = sheet.TextBoxes[textBoxIndex];
            if (textBox == null)
                throw new InvalidOperationException("Failed to create TextBox shape.");

            textBox.Text = "Aspose.Cells TextBox Export Demo";
            textBox.Font.Name = "Arial";
            textBox.Font.Size = 14;
            textBox.Font.IsBold = true;

            // Optional: set fill and line appearance (commented out to avoid compatibility issues)
            // textBox.Fill.FillType = FillType.Solid;
            // textBox.Fill.SolidFillColor = Color.LightYellow;
            // textBox.Line.Weight = 1.0;
            // textBox.Line.Color = Color.DarkGray;

            // 3. Define the print area so that only the region containing the TextBox is rendered
            sheet.PageSetup.PrintArea = "B2:D4";

            // 4. Configure image rendering options: PNG format, transparent background, 300 DPI
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,
                Transparent = true,
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // 5. Render the worksheet (the defined page) to a PNG file
            SheetRender renderer = new SheetRender(sheet, imgOptions);
            string outputPath = "TextboxExport.png";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            renderer.ToImage(0, outputPath);

            Console.WriteLine($"TextBox exported successfully to '{outputPath}' with a transparent background.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}