using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextboxFillDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Expected arguments:
                // 1. Input Excel file path
                // 2. Output Excel file path
                // 3. Background color (hex, e.g. #FF00FF or FF00FF)
                // 4. (Optional) Transparency value between 0 (opaque) and 1 (fully transparent)

                if (args.Length < 3)
                {
                    Console.WriteLine("Usage: AsposeCellsTextboxFillDemo <input.xlsx> <output.xlsx> <colorHex> [transparency]");
                    Console.WriteLine("Example: AsposeCellsTextboxFillDemo input.xlsx output.xlsx #FF0000 0.25");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                string colorHex = args[2];
                double transparency = 0.0; // default opaque

                if (args.Length >= 4)
                {
                    if (!double.TryParse(args[3], out transparency) || transparency < 0.0 || transparency > 1.0)
                    {
                        Console.WriteLine("Invalid transparency value. It must be a number between 0 and 1.");
                        return;
                    }
                }

                // Load the workbook (or create a new one if the file does not exist)
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Define textbox position (rows/columns are zero‑based)
                int upperRow = 2;
                int upperColumn = 2;
                int lowerRow = 6;
                int lowerColumn = 6;
                int upperRowOffset = 0;
                int lowerColumnOffset = 0;

                // Add a TextBox shape
                Shape textBox = sheet.Shapes.AddTextBox(
                    upperRow, upperColumn, upperRowOffset,
                    lowerRow, lowerColumn, lowerColumnOffset);

                // Optional sample text
                textBox.Text = "Sample TextBox";

                // Parse the color string
                Color fillColor;
                try
                {
                    if (!colorHex.StartsWith("#"))
                    {
                        colorHex = "#" + colorHex;
                    }
                    fillColor = ColorTranslator.FromHtml(colorHex);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to parse color \"{colorHex}\": {ex.Message}");
                    return;
                }

                // Apply solid fill color and optional transparency using the modern Fill API
                try
                {
                    textBox.Fill.FillType = FillType.Solid;
                    textBox.Fill.SolidFill.Color = fillColor;
                    textBox.Fill.Transparency = transparency;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to apply fill settings: {ex.Message}");
                    return;
                }

                // Save the workbook
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}