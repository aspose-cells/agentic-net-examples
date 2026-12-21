// Title: Export an Aspose.Cells workbook to CSV with French (fr-FR) locale number formatting in C#
// Common Searches: how to export a workbook to CSV with French number format using Aspose.Cells in C# | Aspose.Cells C# export to CSV respecting European decimal separator | set workbook culture to fr-FR before saving as CSV with Aspose.Cells | apply custom number format #,##0.00 for CSV export in Aspose.Cells .NET | configure TxtSaveOptions for CSV with comma separator and UTF-8 in Aspose.Cells
// Tags: Aspose.Cells CSV export with locale | C# workbook culture fr-FR | custom number format #,##0.00 Aspose.Cells | TxtSaveOptions CSV separator comma | European decimal separator CSV Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorkbookToCsvWithLocale
{
    // The example creates a workbook, fills cells with numeric values, applies a "#,##0.00" number format, sets the workbook's CultureInfo to French (fr-FR) to enforce European decimal separators, configures TxtSaveOptions for CSV with a comma delimiter and UTF‑8 encoding, saves the workbook to a CSV file, and then reads the file back to display its content.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample numeric data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with numbers that will show the decimal separator.
                sheet.Cells["A1"].PutValue(1234.56);   // 1,234.56 in US locale
                sheet.Cells["A2"].PutValue(9876.543); // 9,876.543
                sheet.Cells["A3"].PutValue(0.75);     // 0.75

                // Apply a generic number format that respects the culture's decimal separator.
                Style style = workbook.CreateStyle();
                style.Custom = "#,##0.00"; // Two decimal places
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                sheet.Cells.CreateRange("A1:A3").ApplyStyle(style, flag);

                // -----------------------------------------------------------------
                // 2. Set the workbook culture to a European locale (French).
                // -----------------------------------------------------------------
                workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

                // -----------------------------------------------------------------
                // 3. Define CSV save options.
                // -----------------------------------------------------------------
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                 // Field separator
                    Encoding = Encoding.UTF8
                    // ConvertNumericData property is not available in current API version.
                };

                // -----------------------------------------------------------------
                // 4. Export the workbook to CSV using the defined options.
                // -----------------------------------------------------------------
                string csvPath = "Exported_EuropeanDecimal.csv";
                workbook.Save(csvPath, csvOptions);
                Console.WriteLine($"Workbook successfully exported to CSV at: {csvPath}");

                // -----------------------------------------------------------------
                // 5. Verify the CSV content by reading it back and printing to console.
                // -----------------------------------------------------------------
                if (File.Exists(csvPath))
                {
                    Console.WriteLine("\n--- CSV Content Preview ---");
                    try
                    {
                        string[] csvLines = File.ReadAllLines(csvPath);
                        foreach (string line in csvLines)
                        {
                            Console.WriteLine(line);
                        }
                    }
                    catch (Exception readEx)
                    {
                        Console.WriteLine($"Error reading CSV file: {readEx.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"CSV file not found at: {csvPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
