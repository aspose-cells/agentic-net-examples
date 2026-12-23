using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the shape by name
                Shape smartArtShape = null;
                try
                {
                    smartArtShape = worksheet.Shapes["SmartArt1"];
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error retrieving shape: {ex.Message}");
                }

                if (smartArtShape != null)
                {
                    Console.WriteLine($"Shape '{smartArtShape.Name}' found. Type: {smartArtShape.Type}");
                    // Adjustments are not supported for SmartArt in the current Aspose.Cells version.
                }
                else
                {
                    Console.WriteLine("SmartArt shape not found.");
                }

                // Save the updated workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}