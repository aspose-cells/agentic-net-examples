using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelWithSvg
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input HTML and output Excel files.
            // Ensure the input file exists and contains embedded SVG graphics.
            string inputHtmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.html");
            string outputExcelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Validate input file.
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Configure HTML load options. In recent versions, SVG conversion is handled automatically.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                // Load the HTML file into a workbook using the configured options.
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Count all shapes (including those derived from SVG) for verification.
                int totalSvgShapes = 0;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Aspose.Cells.Drawing.Shape shape in sheet.Shapes)
                    {
                        totalSvgShapes++;
                    }
                }

                Console.WriteLine($"HTML loaded successfully. Detected {totalSvgShapes} shape(s) (including SVG).");

                // Save the workbook as an Excel file (XLSX) preserving vector shapes.
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Excel file saved successfully at '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}