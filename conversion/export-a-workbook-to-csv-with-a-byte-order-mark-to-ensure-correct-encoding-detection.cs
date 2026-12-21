// Title: Export an Aspose.Cells workbook to a CSV file with a UTF‑8 Byte Order Mark using C#
// Common Searches: C# how to save an Aspose.Cells workbook as CSV with UTF‑8 BOM | Aspose.Cells export to CSV with byte order mark in .NET | Generate CSV from Excel using Aspose.Cells and include UTF‑8 BOM | Set TxtSaveOptions to emit BOM when saving CSV with Aspose.Cells C# | Write CSV file with UTF‑8 BOM from a workbook using Aspose.Cells library
// Tags: Aspose.Cells TxtSaveOptions CSV BOM | C# save workbook as CSV with UTF-8 BOM | UTF8Encoding emit BOM Aspose.Cells | Aspose.Cells CSV encoding configuration | export Excel to CSV using Aspose.Cells C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvExport
{
    // The example creates a workbook, populates it with sample data, configures TxtSaveOptions to use a comma separator and UTF‑8 encoding that emits a Byte Order Mark, and then saves the workbook as a .csv file. It demonstrates the exact steps needed to generate a CSV with a BOM using Aspose.Cells in C# while handling potential exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Header row
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");

                // Sample data rows
                worksheet.Cells["A2"].PutValue("John");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["A3"].PutValue("Alice");
                worksheet.Cells["B3"].PutValue(25);
                worksheet.Cells["A4"].PutValue("Bob");
                worksheet.Cells["B4"].PutValue(40);

                // -----------------------------------------------------------------
                // 2. Configure TxtSaveOptions to produce CSV with a UTF‑8 BOM.
                // -----------------------------------------------------------------
                TxtSaveOptions csvOptions = new TxtSaveOptions
                {
                    // Use comma as the delimiter (standard CSV)
                    Separator = ',',
                    // UTF8Encoding(true) forces the writer to emit a BOM.
                    Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true)
                };

                // -----------------------------------------------------------------
                // 3. Determine output path and save the workbook as CSV.
                // -----------------------------------------------------------------
                string outputFileName = "output.csv";
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), outputFileName);

                // Ensure the directory exists (it will, but guard against future changes)
                Directory.CreateDirectory(Path.GetDirectoryName(outputPath) ?? string.Empty);

                // Save using the configured options. The .csv extension tells Aspose.Cells to use CSV format.
                workbook.Save(outputPath, csvOptions);

                // -----------------------------------------------------------------
                // 4. Inform the user.
                // -----------------------------------------------------------------
                Console.WriteLine($"Workbook successfully exported to CSV with BOM at:");
                Console.WriteLine(outputPath);
            }
            catch (Exception ex)
            {
                // Any exception should be reported – we never hide failures.
                Console.Error.WriteLine("An error occurred while exporting the workbook to CSV:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
