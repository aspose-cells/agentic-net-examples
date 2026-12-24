using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// Alias to avoid conflict with System.Range introduced in newer .NET versions
using AsposeRange = Aspose.Cells.Range;

namespace ApplyStyleToNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Name of the defined range to style
            const string namedRange = "MyRange";

            try
            {
                // Verify that the input file exists to prevent FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the range by its defined name.
                // In recent Aspose.Cells versions the method is GetRangeByName.
                AsposeRange range = workbook.Worksheets.GetRangeByName(namedRange);
                if (range == null)
                {
                    Console.WriteLine($"Named range \"{namedRange}\" was not found in the workbook.");
                    return;
                }

                // -------------------------------------------------------------
                // Create a custom style to be applied to every cell in the range.
                // -------------------------------------------------------------
                Style customStyle = workbook.CreateStyle();

                // Font settings
                customStyle.Font.Name = "Calibri";
                customStyle.Font.Size = 11;
                customStyle.Font.Color = Color.DarkBlue;
                customStyle.Font.IsBold = false;

                // Fill (background) settings
                customStyle.ForegroundColor = Color.LightYellow;
                customStyle.Pattern = BackgroundType.Solid;

                // Alignment settings
                customStyle.HorizontalAlignment = TextAlignmentType.Center;
                customStyle.VerticalAlignment = TextAlignmentType.Center;
                customStyle.IsTextWrapped = true;

                // Border settings – thin black border on all sides
                customStyle.SetBorder(BorderType.LeftBorder, CellBorderType.Thin, Color.Black);
                customStyle.SetBorder(BorderType.RightBorder, CellBorderType.Thin, Color.Black);
                customStyle.SetBorder(BorderType.TopBorder, CellBorderType.Thin, Color.Black);
                customStyle.SetBorder(BorderType.BottomBorder, CellBorderType.Thin, Color.Black);

                // -------------------------------------------------------------
                // Define which parts of the style should be applied.
                // Setting All = true applies every modified attribute.
                // -------------------------------------------------------------
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the style to the entire named range.
                range.ApplyStyle(customStyle, flag);

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Style applied successfully to named range \"{namedRange}\".");
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}