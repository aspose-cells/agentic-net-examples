using Aspose.Cells;
using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace Example
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string inputPath = "input.xlsx";

                // Ensure the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Apply Indian locale for number formatting
                workbook.Settings.CultureInfo = new CultureInfo("en-IN");

                // Define Indian numbering format (e.g., 1,23,45,678.90)
                Style indianStyle = workbook.CreateStyle();
                indianStyle.Custom = "#,##,##0.00";

                // Apply the style to all numeric cells in the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                foreach (Cell cell in sheet.Cells)
                {
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        cell.SetStyle(indianStyle);
                    }
                }

                // Save the workbook as CSV with UTF‑8 encoding
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.CSV)
                {
                    Encoding = Encoding.UTF8
                };

                string outputPath = "output.csv";
                workbook.Save(outputPath, csvOptions);
                Console.WriteLine($"Workbook saved as CSV to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}