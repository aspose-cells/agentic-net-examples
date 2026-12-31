using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        static void Main(string[] args)
        {
            // Define input HTML file and output Excel file paths.
            // Adjust these paths as needed; they are relative to the executable's working directory.
            string inputHtmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.html");
            string outputExcelPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            try
            {
                // Validate that the input HTML file exists.
                if (!File.Exists(inputHtmlPath))
                {
                    Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
                    return;
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Configure HtmlLoadOptions to convert numeric strings to numbers.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions
                {
                    ConvertNumericData = true
                };

                // Load the HTML file into a Workbook using the configured options.
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Optional: Verify that numeric cells have been recognized correctly.
                // This loop prints the first 10 cells that contain numeric values.
                Console.WriteLine("Sample of detected numeric cells after HTML import:");
                int printed = 0;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    for (int r = 0; r <= cells.MaxDataRow && printed < 10; r++)
                    {
                        for (int c = 0; c <= cells.MaxDataColumn && printed < 10; c++)
                        {
                            Cell cell = cells[r, c];
                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                // Retrieve the custom number format string, if any.
                                string numberFormat = cell.GetStyle().Custom;
                                Console.WriteLine($"Sheet: {sheet.Name}, Cell: {cell.Name}, Value: {cell.Value}, Style NumberFormat: {numberFormat}");
                                printed++;
                            }
                        }
                    }
                }

                // Save the workbook as an Excel file (XLSX format).
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully converted HTML to Excel. Output saved at '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display detailed information.
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}