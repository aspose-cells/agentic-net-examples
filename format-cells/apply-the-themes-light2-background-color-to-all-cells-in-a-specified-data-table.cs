using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ApplyThemeLight2Background
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 1. Retrieve the theme's Light2 (mapped to Background2) background color.
                // ------------------------------------------------------------
                // Use GetThemeColor to obtain the Background2 color from the workbook theme.
                Color light2Color = workbook.GetThemeColor(ThemeColorType.Background2);

                // ------------------------------------------------------------
                // 2. Locate the data table (ListObject) to which the color will be applied.
                // ------------------------------------------------------------
                // For this example we assume the first worksheet contains the table.
                Worksheet worksheet = workbook.Worksheets[0];

                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables (ListObjects) found in the first worksheet.");
                    return;
                }

                // Take the first ListObject found.
                ListObject table = worksheet.ListObjects[0];

                // Use the DataRange (includes header if present) as the target range.
                Aspose.Cells.Range tableRange = table.DataRange;

                // ------------------------------------------------------------
                // 3. Create a style that uses the Light2 color as a solid fill.
                // ------------------------------------------------------------
                Style light2Style = workbook.CreateStyle();
                light2Style.Pattern = BackgroundType.Solid;
                light2Style.ForegroundColor = light2Color;

                // The StyleFlag tells Aspose.Cells which parts of the style to apply.
                // Setting All = true applies every attribute (font, border, fill, etc.).
                StyleFlag flag = new StyleFlag { All = true };

                // ------------------------------------------------------------
                // 4. Apply the style to the entire table range.
                // ------------------------------------------------------------
                tableRange.ApplyStyle(light2Style, flag);

                // ------------------------------------------------------------
                // 5. Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully applied Light2 background to table \"{table.DisplayName}\".");
                Console.WriteLine($"Saved workbook as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}