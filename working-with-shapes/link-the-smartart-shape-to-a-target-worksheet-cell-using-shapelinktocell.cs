using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtLinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook that already contains a SmartArt shape.
            // Ensure that the file exists in the same folder as the executable.
            const string inputFile = "SmartArtSample.xlsx";
            const string outputFile = "SmartArtLinked.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputFile}\": {ex.Message}");
                return;
            }

            // Work with the first worksheet (adjust index if needed).
            Worksheet worksheet = workbook.Worksheets[0];

            bool smartArtFound = false;

            // Iterate through all shapes on the worksheet.
            foreach (Shape shape in worksheet.Shapes)
            {
                // Identify SmartArt shapes.
                if (shape.IsSmartArt)
                {
                    smartArtFound = true;

                    // Link the SmartArt shape to a target cell (e.g., B2).
                    // The LinkedCell property accepts an A1‑style address.
                    try
                    {
                        shape.LinkedCell = "B2";
                        Console.WriteLine($"SmartArt shape (ID={shape.CreateId}) linked to cell B2.");
                    }
                    catch (Exception linkEx)
                    {
                        Console.WriteLine($"Failed to link SmartArt shape (ID={shape.CreateId}): {linkEx.Message}");
                    }
                }
            }

            if (!smartArtFound)
            {
                Console.WriteLine("No SmartArt shapes were found in the worksheet.");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }
        }
    }
}