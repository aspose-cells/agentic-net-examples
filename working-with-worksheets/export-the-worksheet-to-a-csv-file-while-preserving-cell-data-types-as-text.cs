using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorksheetToCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with various data types
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // String values
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");

                // Numeric values
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["B2"].PutValue(150);          // integer
                sheet.Cells["B3"].PutValue(75.5);         // double

                // DateTime values
                sheet.Cells["C1"].PutValue("ReleaseDate");
                sheet.Cells["C2"].PutValue(new DateTime(2023, 5, 1));
                sheet.Cells["C3"].PutValue(new DateTime(2023, 6, 15));

                // Boolean values
                sheet.Cells["D1"].PutValue("InStock");
                sheet.Cells["D2"].PutValue(true);
                sheet.Cells["D3"].PutValue(false);

                // Apply a simple style to demonstrate that formatting is kept when exporting as text
                Style style = workbook.CreateStyle();
                style.Number = 14; // "m/d/yyyy" for dates
                sheet.Cells["C2"].SetStyle(style);
                sheet.Cells["C3"].SetStyle(style);

                // -----------------------------------------------------------------
                // 2. Configure TxtSaveOptions to export everything as text
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as CSV separator
                    Separator = ',',
                    // Ensure UTF-8 encoding (covers most characters)
                    Encoding = Encoding.UTF8,
                    // Export the displayed text of each cell (preserves formatting)
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle,
                    // Export only the active sheet (behaviour similar to Excel)
                    ExportAllSheets = false,
                    // Quote each field so that numbers and dates remain as text in the CSV
                    QuoteType = TxtValueQuoteType.Always,
                    // Keep the quote prefix (single quote) if it exists in a cell
                    ExportQuotePrefix = true,
                    // Automatically create the directory if it does not exist
                    CreateDirectory = true
                };

                // -----------------------------------------------------------------
                // 3. Save the active worksheet as CSV
                // -----------------------------------------------------------------
                string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "WorksheetExport.csv");

                try
                {
                    workbook.Save(outputCsvPath, saveOptions);
                    Console.WriteLine($"Worksheet successfully exported to CSV at: {outputCsvPath}");
                }
                catch (Exception saveEx)
                {
                    Console.Error.WriteLine("Failed to save the CSV file:");
                    Console.Error.WriteLine(saveEx.Message);
                    return;
                }

                Console.WriteLine("CSV content preview:");
                Console.WriteLine("----------------------------------------");

                // Safely read the generated file if it exists
                if (File.Exists(outputCsvPath))
                {
                    try
                    {
                        Console.WriteLine(File.ReadAllText(outputCsvPath));
                    }
                    catch (Exception readEx)
                    {
                        Console.Error.WriteLine("Failed to read the generated CSV file:");
                        Console.Error.WriteLine(readEx.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine("CSV file was not created.");
                }

                Console.WriteLine("----------------------------------------");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}