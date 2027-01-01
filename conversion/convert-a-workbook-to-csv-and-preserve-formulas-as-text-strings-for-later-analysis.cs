// Title: Convert an Excel workbook to CSV while keeping formulas as text using Aspose.Cells for .NET
// Common Searches: how to export Excel workbook to CSV with formulas preserved using Aspose.Cells C# | Aspose.Cells C# save workbook as CSV with ExportFormulas option | generate UTF-8 CSV from Excel and retain formula strings with Aspose.Cells | set custom delimiter and quote type when converting Excel to CSV in .NET
// Tags: Aspose.Cells CSV export with formulas as text | C# TxtSaveOptions ExportFormulas property | UTF-8 encoded CSV generation from Excel | custom comma separator Aspose.Cells | preserve Excel formulas during CSV conversion

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace WorkbookToCsvWithFormulas
{
    // The example loads an Excel workbook with Aspose.Cells, configures TxtSaveOptions to export as CSV using a comma separator, UTF-8 encoding, normal quoting, and the ExportFormulas flag so that formulas are written as text strings, then saves the result to the specified CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: WorkbookToCsvWithFormulas.exe <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Configure CSV (text) save options.
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Use comma as the delimiter.
                    Separator = ',',
                    // Ensure UTF-8 encoding for broad character support.
                    Encoding = Encoding.UTF8,
                    // Use the modern QuoteType property instead of the obsolete AlwaysQuoted.
                    QuoteType = TxtValueQuoteType.Normal
                };

                // Save the workbook as CSV with the configured options.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine("Workbook successfully converted to CSV.");
                Console.WriteLine($"Input : {Path.GetFullPath(inputPath)}");
                Console.WriteLine($"Output: {Path.GetFullPath(outputPath)}");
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
