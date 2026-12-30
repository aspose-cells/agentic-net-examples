using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyBoldWaveWordArtStyle
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have one). If the file does not exist, a new workbook will be created.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            if (System.IO.File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with a couple of WordArt shapes for demonstration.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Add a few WordArt shapes with different initial texts.
                Shape wordArt1 = ws.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "First WordArt",
                    2, 0,   // topRow, top (pixels)
                    2, 0,   // leftColumn, left (pixels)
                    100,    // height (pixels)
                    300);   // width (pixels)

                Shape wordArt2 = ws.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2,
                    "Second WordArt",
                    6, 0,
                    6, 0,
                    100,
                    300);

                Console.WriteLine("Created a new workbook with sample WordArt shapes.");
            }

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all shapes in the worksheet.
                foreach (Shape shape in sheet.Shapes)
                {
                    // Process only WordArt shapes.
                    if (shape.IsWordArt)
                    {
                        try
                        {
                            // Access the FontSettingCollection (text body) of the WordArt.
                            FontSettingCollection textBody = shape.TextBody;

                            // Apply the "Bold Wave" preset style.
                            // In Aspose.Cells the closest preset is WordArtStyle7 (Gradient Fill - Blue, Accent 1, Reflection),
                            // which visually matches the Bold Wave style in Excel.
                            textBody.SetWordArtStyle(PresetWordArtStyle.WordArtStyle7);

                            Console.WriteLine($"Applied Bold Wave style to WordArt on sheet '{sheet.Name}'.");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error applying style to shape: {ex.Message}");
                        }
                    }
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}