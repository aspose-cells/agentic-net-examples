using System;
using System.Drawing;
using Aspose.Cells;

namespace WorksheetBackgroundColorDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (or load an existing one if you have a file)
                // If you have an existing file, replace the line below with:
                // Workbook workbook = new Workbook("input.xlsx");
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // 3. Define a light‑gray color (RGB 211,211,211)
                Color lightGray = Color.LightGray; // Equivalent to RGB(211,211,211)

                // 4. Create a style that uses the light‑gray color as a solid fill
                Style grayStyle = workbook.CreateStyle();
                grayStyle.ForegroundColor = lightGray;
                grayStyle.Pattern = BackgroundType.Solid;

                // 5. Apply the style to a large range (A1:Z100) to ensure background appears when printed
                string targetRange = "A1:Z100";
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(targetRange);
                range.ApplyStyle(grayStyle, new StyleFlag { All = true });

                // 6. Add some sample data for visual contrast
                worksheet.Cells["A1"].PutValue("Header");
                worksheet.Cells["A2"].PutValue("Sample data 1");
                worksheet.Cells["B2"].PutValue(123);
                worksheet.Cells["A3"].PutValue("Sample data 2");
                worksheet.Cells["B3"].PutValue(456);

                // 7. Save the workbook
                string outputPath = "WorksheetWithLightGrayBackground.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine("The worksheet background color has been set to light gray.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while setting the worksheet background color:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}