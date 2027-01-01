// Title: Save an Aspose.Cells workbook to CSV in C# without quoting numeric values
// Common Searches: Aspose.Cells C# save workbook to CSV without quoting numbers | Configure TxtSaveOptions in Aspose.Cells to keep numeric fields unquoted | Export Excel data to CSV using Aspose.Cells with minimal quoting | C# Aspose.Cells CSV export custom separator and quote settings | Set QuoteType.Normal and AlwaysQuoted false for CSV output in Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions CSV numeric unquoted | C# Aspose.Cells export workbook to CSV with custom separator | QuoteType.Normal usage Aspose.Cells CSV | AlwaysQuoted false configuration Aspose.Cells CSV | UTF-8 encoding for CSV output Aspose.Cells | Workbook to CSV conversion Aspose.Cells C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvExport
{
    // The example creates a Workbook, adds product data with string and numeric values, configures TxtSaveOptions to use a comma separator, UTF-8 encoding, QuoteType.Normal, and disables AlwaysQuoted, then saves the workbook as a CSV file. After saving, it reads the CSV to confirm that numeric values like 10 and 0.75 are not surrounded by quotes.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output CSV file
            string outputCsvPath = "ExportedData.csv";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and populate it with data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                // Data rows (mix of strings and numeric values)
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);          // integer
                cells["C2"].PutValue(0.75);        // double

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(5);
                cells["C3"].PutValue(0.55);

                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(20);
                cells["C4"].PutValue(1.20);

                // -------------------------------------------------
                // 2. Configure TxtSaveOptions for CSV output
                // -------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as the CSV separator
                    Separator = ',',
                    // Ensure values are quoted only when required (e.g., when they contain the separator or line breaks)
                    // QuoteType.Normal follows the same rule; numeric values will not be quoted.
                    QuoteType = TxtValueQuoteType.Normal,
                    // Explicitly set AlwaysQuoted to false (obsolete but kept for backward compatibility)
                    AlwaysQuoted = false,
                    // Use UTF-8 encoding for broad character support
                    Encoding = Encoding.UTF8
                };

                // -------------------------------------------------
                // 3. Save the workbook as CSV using the configured options
                // -------------------------------------------------
                workbook.Save(outputCsvPath, saveOptions);
                Console.WriteLine($"Workbook successfully saved to CSV at: {Path.GetFullPath(outputCsvPath)}");

                // -------------------------------------------------
                // 4. Verify the CSV content (numeric values should not be quoted)
                // -------------------------------------------------
                Console.WriteLine("\n--- CSV File Content ---");
                string csvContent = File.ReadAllText(outputCsvPath, Encoding.UTF8);
                Console.WriteLine(csvContent);
                Console.WriteLine("--- End of CSV ---");

                // Simple check: look for quoted numeric values
                if (csvContent.Contains("\"10\"") || csvContent.Contains("\"0.75\""))
                {
                    Console.WriteLine("\nWarning: Numeric values appear quoted. Check TxtSaveOptions configuration.");
                }
                else
                {
                    Console.WriteLine("\nSuccess: Numeric values are not quoted.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
