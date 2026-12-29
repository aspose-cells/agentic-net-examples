using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPartialTextColor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a textbox shape to the worksheet
                // Parameters: upper left row, upper left column, row offset (px), column offset (px), width (px), height (px)
                Shape textBox = sheet.Shapes.AddTextBox(2, 1, 0, 0, 300, 100);
                textBox.Text = "Aspose Cells";

                // Change the font color of the word "Aspose" (characters 0-5) to orange
                FontSetting asposeFragment = textBox.Characters(0, 6); // "Aspose"
                asposeFragment.Font.Color = Color.FromArgb(255, 165, 0); // Orange

                // Change the font color of the word "Cells" (characters 7-11) to teal
                FontSetting cellsFragment = textBox.Characters(7, 5); // "Cells"
                cellsFragment.Font.Color = Color.FromArgb(0, 128, 128); // Teal

                // Optionally, set the overall font size for consistency
                textBox.Font.Size = 14;

                // Save the workbook to a file
                string outputPath = "PartialTextColorDemo.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}