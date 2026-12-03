// Title: Convert a comma‑separated CSV file to XLSX using TxtLoadOptions in Aspose.Cells for .NET
// Common Searches: how to use TxtLoadOptions to import a comma delimited CSV in Aspose.Cells C# | Aspose.Cells C# convert CSV file to XLSX with custom separator and text qualifier | load CSV with UTF-8 encoding and save as Excel workbook using Aspose.Cells .NET | sample code for converting CSV to XLSX using Aspose.Cells TxtLoadOptions | command line CSV to XLSX conversion example with Aspose.Cells in C#
// Tags: TxtLoadOptions CSV import Aspose.Cells | CSV to XLSX conversion Aspose.Cells .NET | custom separator and text qualifier Aspose.Cells | UTF-8 encoding CSV load Aspose.Cells | temporary CSV file handling C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace CsvToXlsxConverter
{
    // The example reads a comma‑delimited CSV (provided via command line or generated temporarily), configures TxtLoadOptions with comma separator, double‑quote qualifier, UTF‑8 encoding, and automatic numeric/date conversion, loads it into an Aspose.Cells Workbook, saves the workbook as an XLSX file, and cleans up any temporary CSV file.
    class Program
    {
        static int Main(string[] args)
        {
            string csvPath = null;
            string xlsxPath = "output.xlsx";

            // Determine CSV input path
            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                csvPath = args[0];
                if (!File.Exists(csvPath))
                {
                    Console.Error.WriteLine($"Error: CSV file \"{csvPath}\" does not exist.");
                    return 1;
                }
            }
            else
            {
                // No argument supplied – create a temporary CSV file with sample data
                try
                {
                    csvPath = Path.GetTempFileName();
                    string sampleCsv = "Name,Age,JoinDate\nAlice,30,2022-01-15\nBob,25,2023-03-22";
                    File.WriteAllText(csvPath, sampleCsv, Encoding.UTF8);
                    Console.WriteLine($"No CSV path supplied. Created temporary CSV at \"{csvPath}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create temporary CSV file: {ex.Message}");
                    return 1;
                }
            }

            try
            {
                // Configure TxtLoadOptions for CSV loading
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = ',',               // Column delimiter
                    SeparatorString = ",",         // Same as Separator but string form
                    HasTextQualifier = true,       // Respect quoted fields
                    TextQualifier = '\"',          // Double quote as text qualifier
                    ConvertNumericData = true,     // Convert numbers automatically
                    ConvertDateTimeData = true,    // Convert dates automatically
                    Encoding = Encoding.UTF8       // Ensure UTF‑8 encoding
                };

                // Load the CSV into a Workbook using the specified options
                Workbook workbook = new Workbook(csvPath, loadOptions);

                // Save the workbook as XLSX
                workbook.Save(xlsxPath, SaveFormat.Xlsx);

                Console.WriteLine($"CSV file \"{csvPath}\" successfully converted to \"{xlsxPath}\".");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred during conversion: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
            finally
            {
                // Clean up temporary CSV if we created one
                if (args.Length == 0 && File.Exists(csvPath))
                {
                    try
                    {
                        File.Delete(csvPath);
                        Console.WriteLine($"Temporary CSV file \"{csvPath}\" deleted.");
                    }
                    catch
                    {
                        // Suppress any cleanup errors
                    }
                }
            }
        }
    }
}
