// Title: Save an Aspose.Cells workbook to CSV in C# without quoting numeric values
// Common Searches: C# Aspose.Cells export workbook to CSV without quoting numbers | How to configure TxtSaveOptions to avoid quotes around numeric cells in CSV | Aspose.Cells CSV save options to keep integers and decimals unquoted | Export Excel worksheet to CSV using Aspose.Cells with QuoteType.Normal | Save workbook as UTF-8 CSV in C# while preserving numeric formatting
// Tags: Aspose.Cells CSV export options | TxtSaveOptions QuoteType Normal | AlwaysQuoted false Aspose.Cells | CSV numeric quoting control | UTF-8 CSV save Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvExport
{
    // Creates a workbook, fills it with product data and formulas, calculates the formulas, and saves the workbook as a UTF‑8 CSV file using TxtSaveOptions with a comma separator, AlwaysQuoted set to false, and QuoteType.Normal so numeric values are written without surrounding quotes.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output CSV file path
            string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "output.csv");

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate the worksheet with mixed data
                // Header row
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Quantity");
                worksheet.Cells["C1"].PutValue("Price");
                worksheet.Cells["D1"].PutValue("Total");

                // Data rows
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(10);          // integer
                worksheet.Cells["C2"].PutValue(0.75);        // decimal
                worksheet.Cells["D2"].Formula = "=B2*C2";    // formula

                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue(5);
                worksheet.Cells["C3"].PutValue(0.50);
                worksheet.Cells["D3"].Formula = "=B3*C3";

                worksheet.Cells["A4"].PutValue("Cherry");
                worksheet.Cells["B4"].PutValue(20);
                worksheet.Cells["C4"].PutValue(1.20);
                worksheet.Cells["D4"].Formula = "=B4*C4";

                // Calculate formulas so that numeric results are stored in cells
                workbook.CalculateFormula();

                // Configure CSV save options
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                     // Use comma as delimiter
                    SeparatorString = ",",
                    Encoding = Encoding.UTF8,            // UTF-8 encoding
                    // Ensure values are quoted only when necessary
                    // AlwaysQuoted is obsolete; set to false for clarity
                    AlwaysQuoted = false,
                    // Use Normal quoting behavior (quote only when needed)
                    QuoteType = TxtValueQuoteType.Normal,
                    // Export only the active sheet (default behavior)
                    ExportAllSheets = false
                };

                // Save the workbook as CSV
                workbook.Save(outputCsvPath, csvOptions);

                Console.WriteLine($"Workbook successfully saved to CSV at: {outputCsvPath}");
                Console.WriteLine("CSV content preview:");
                Console.WriteLine("-----------------------------------");
                // Show first few lines of the generated CSV
                using (var reader = new StreamReader(outputCsvPath))
                {
                    for (int i = 0; i < 5 && !reader.EndOfStream; i++)
                    {
                        Console.WriteLine(reader.ReadLine());
                    }
                }
                Console.WriteLine("-----------------------------------");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the CSV file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
