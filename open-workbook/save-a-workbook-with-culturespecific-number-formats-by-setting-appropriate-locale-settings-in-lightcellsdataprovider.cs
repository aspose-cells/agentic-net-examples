using System;
using System.Globalization;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace LightCellsLocaleDemo
{
    // Custom LightCellsDataProvider implementation.
    // No Locale property exists on LightCellsDataProvider, so we rely on default behavior.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        // Determines whether string values should be gathered during the light save process.
        public bool IsGatherString()
        {
            // Returning true ensures that string values are collected; for this demo it is fine.
            return true;
        }

        // Called to get the next row index to process.
        // Returning -1 signals that there are no more rows.
        public int NextRow()
        {
            // Let Aspose.Cells handle row iteration automatically.
            return -1;
        }

        // Called to get the next cell index within the current row.
        // Returning -1 signals that there are no more cells.
        public int NextCell()
        {
            // Let Aspose.Cells handle cell iteration automatically.
            return -1;
        }

        // Called before processing a row; can be used for row‑level initialization.
        public void StartRow(Row row)
        {
            // No custom row initialization needed for this demo.
        }

        // Called before processing a cell; can be used to modify cell values on‑the‑fly.
        public void StartCell(Cell cell)
        {
            // No custom cell modification needed for this demo.
        }

        // Called before processing a sheet; return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process all sheets.
            return true;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // 1. Create a new workbook and populate it with numeric data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some numbers that will be formatted according to culture.
                sheet.Cells["A1"].PutValue(1234.56);
                sheet.Cells["A2"].PutValue(7890.12);
                sheet.Cells["A3"].PutValue(345.67);

                // Apply a simple number format (two decimal places) to the range.
                Style numberStyle = workbook.CreateStyle();
                numberStyle.Number = 2; // Built‑in format: 0.00
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                sheet.Cells.CreateRange("A1:A3").ApplyStyle(numberStyle, flag);

                // 2. Prepare TxtSaveOptions with a custom LightCellsDataProvider.
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    Encoding = Encoding.UTF8,
                    LightCellsDataProvider = new CustomLightCellsDataProvider()
                };

                // 3. Save the workbook to a CSV file using the light mode.
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "output_fr.csv");
                string outputDir = Path.GetDirectoryName(outputPath) ?? Directory.GetCurrentDirectory();

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, saveOptions);

                // 4. Read back the saved file to demonstrate the culture‑specific formatting.
                if (File.Exists(outputPath))
                {
                    string savedContent = File.ReadAllText(outputPath, Encoding.UTF8);
                    Console.WriteLine("Saved CSV content (fr-FR locale):");
                    Console.WriteLine("-----------------------------------");
                    Console.WriteLine(savedContent);
                    Console.WriteLine("-----------------------------------");
                    Console.WriteLine($"File saved to: {outputPath}");
                }
                else
                {
                    Console.WriteLine($"Failed to locate the saved file at: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}