using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ApplyCustomCellStyle
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths for input and output workbooks
            string dataDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data");
            string inputPath = Path.Combine(dataDir, "input.xlsx");
            string outputPath = Path.Combine(dataDir, "styled_output.xlsx");

            try
            {
                // Ensure the data directory exists
                if (!Directory.Exists(dataDir))
                {
                    Directory.CreateDirectory(dataDir);
                }

                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Choose a cell to style (e.g., A1)
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue("Italic with Thin Top Border");

                // Create a new style
                Style customStyle = workbook.CreateStyle();

                // Set italic font
                customStyle.Font.IsItalic = true;

                // Set thin top border (black color)
                customStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                customStyle.Borders[BorderType.TopBorder].Color = Color.Black;

                // Define which style elements should be applied
                StyleFlag styleFlag = new StyleFlag
                {
                    Font = true,
                    Borders = true
                };

                // Apply the style to the target cell
                targetCell.SetStyle(customStyle, styleFlag);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with styled cell to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the custom style:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}