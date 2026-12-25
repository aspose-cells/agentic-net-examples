using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomNumberFormatCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a blank workbook
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate some data
                // -----------------------------------------------------------------
                // Example numeric values that will be affected by the custom format
                cells["A1"].PutValue(1234.567);
                cells["A2"].PutValue(-987.654);
                cells["A3"].PutValue(0);

                // -----------------------------------------------------------------
                // 3. Apply a custom number format to the range A1:A3
                // -----------------------------------------------------------------
                // Create a style with a custom number format.
                // This format shows positive numbers with two decimals,
                // negative numbers in red with two decimals, and zero as a dash.
                Style customStyle = workbook.CreateStyle();
                customStyle.Custom = "#,##0.00;[Red]-#,##0.00;\"-\"";

                // Apply the style to the desired cells.
                for (int row = 0; row < 3; row++)
                {
                    cells[row, 0].SetStyle(customStyle);
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook as a CSV file using a TAB delimiter
                // -----------------------------------------------------------------
                // TxtSaveOptions is used for text based formats (CSV, TSV, etc.).
                // Set the separator to a TAB character.
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = '\t',          // Single character separator
                    SeparatorString = "\t"     // String representation (optional but explicit)
                };

                string outputPath = "output_tab_delimited.csv";

                // Ensure the output directory exists to avoid FileNotFoundException
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}' with a TAB delimiter.");
            }
            catch (Exception ex)
            {
                // Any unexpected error is reported to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}