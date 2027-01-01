// Title: Export a large Excel workbook to CSV with UTF‑32 encoding using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to CSV with UTF-32 encoding | how to set TxtSaveOptions encoding to UTF-32 for CSV in .NET | saving large dataset to CSV using Aspose.Cells TxtSaveOptions | C# generate CSV file with UTF-32 BOM using Aspose.Cells | export only active sheet to CSV with custom delimiter in Aspose.Cells
// Tags: Aspose.Cells CSV export UTF-32 | TxtSaveOptions custom encoding .NET | large workbook to CSV Aspose.Cells | C# CSV generation UTF-32 BOM | export active worksheet as CSV Aspose

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvUtf32Example
{
    // The example creates a workbook, populates it with 10,000 rows and 10 columns of data, configures TxtSaveOptions to use a comma separator and UTF‑32 encoding, saves the active sheet as a CSV file, and prints the first four bytes to show the UTF‑32 BOM.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output CSV file path
            string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "LargeDatasetOutput.csv");

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Populate the workbook with a large dataset (e.g., 10,000 rows × 10 columns)
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Add header row
                for (int col = 0; col < 10; col++)
                {
                    cells[0, col].PutValue($"Header{col + 1}");
                }

                // Fill data rows
                for (int row = 1; row <= 10000; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        // Example data: combine row and column indices
                        cells[row, col].PutValue($"R{row}C{col + 1}");
                    }
                }

                // Configure TxtSaveOptions for CSV with UTF-32 encoding
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',               // Use comma as delimiter
                    Encoding = Encoding.UTF32,     // Specify UTF-32 encoding
                    ExportAllSheets = false       // Export only the active sheet (default behavior)
                };

                // Save the workbook as CSV using the custom options
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved as CSV with UTF-32 encoding at:");
                Console.WriteLine(outputCsvPath);

                // Verify by reading a few bytes from the file (optional)
                using (FileStream fs = new FileStream(outputCsvPath, FileMode.Open, FileAccess.Read))
                {
                    // UTF-32 BOM is 0xFF,0xFE,0x00,0x00 (little endian) or 0x00,0x00,0xFE,0xFF (big endian)
                    byte[] bom = new byte[4];
                    int read = fs.Read(bom, 0, 4);
                    Console.WriteLine($"First {read} bytes of the file (BOM): {BitConverter.ToString(bom)}");
                }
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
