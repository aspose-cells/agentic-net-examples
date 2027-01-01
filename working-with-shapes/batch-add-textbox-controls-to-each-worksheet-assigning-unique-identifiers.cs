using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace BatchAddTextBoxes
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string? inputPath = null;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
                Console.WriteLine($"Loading workbook from: {inputPath}");
            }
            else
            {
                Console.WriteLine("No valid input file supplied. Creating a new workbook with sample worksheets.");
            }

            Workbook workbook;
            try
            {
                if (!string.IsNullOrEmpty(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    // Add a few extra worksheets for demonstration
                    workbook.Worksheets.Add("Sheet2");
                    workbook.Worksheets.Add("Sheet3");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load or create workbook: {ex.Message}");
                return;
            }

            // Iterate through each worksheet and add a TextBox
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                try
                {
                    // Add a TextBox at row 2, column 2 with width 200 and height 100 (pixel units)
                    int textboxIndex = ws.TextBoxes.Add(2, 2, 100, 200);
                    TextBox tb = ws.TextBoxes[textboxIndex];

                    // Assign a unique identifier using a GUID and a readable name
                    tb.CreateId = Guid.NewGuid();
                    tb.Name = $"TextBox_{i + 1}";
                    tb.Text = $"This is TextBox #{i + 1} on worksheet \"{ws.Name}\"";

                    // Optional formatting
                    tb.Font.Name = "Arial";
                    tb.Font.Size = 12;
                    tb.Font.IsBold = true;
                    tb.Font.Color = Color.DarkBlue;
                    tb.Fill.SolidFill.Color = Color.LightYellow;
                    tb.Placement = PlacementType.FreeFloating;

                    Console.WriteLine($"Added TextBox to worksheet \"{ws.Name}\" with ID {tb.CreateId} and Name \"{tb.Name}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error adding TextBox to worksheet \"{ws.Name}\": {ex.Message}");
                }
            }

            // Determine output path
            string outputPath;
            if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
            {
                string dir = Path.GetDirectoryName(inputPath) ?? string.Empty;
                string nameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                outputPath = Path.Combine(dir, $"{nameWithoutExt}_WithTextBoxes.xlsx");
            }
            else
            {
                outputPath = "Workbook_With_TextBoxes.xlsx";
            }

            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}