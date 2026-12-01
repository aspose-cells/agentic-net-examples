// Title: Export rows 1‑50 and columns A‑D from an Excel worksheet to a CSV string using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export rows 1‑50 and columns A‑D to CSV in C# | How to save a specific Excel range as a CSV string with Aspose.Cells .NET | C# copy a worksheet range to a new workbook and get CSV output using Aspose.Cells | Generate CSV from selected rows and columns of an Excel file with Aspose.Cells | Export Excel range to CSV memory stream without creating a file using Aspose.Cells
// Tags: Aspose.Cells create range rows 1-50 columns A-D | Aspose.Cells copy range to new workbook C# | Aspose.Cells save workbook as CSV memory stream | Aspose.Cells read CSV from MemoryStream UTF-8 | C# export Excel range to CSV string

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportRowsColumnsToCsv
{
    // The example loads an Excel workbook, defines a range covering rows 1‑50 and columns A‑D on the first worksheet, copies that range into a new workbook, saves the new workbook to a MemoryStream in CSV format, reads the stream as a UTF‑8 string, and prints the CSV content.
    class Program
    {
        static void Main(string[] args)
        {
            const string sourceFilePath = "input.xlsx";

            // Verify that the source Excel file exists before attempting to load it.
            if (!File.Exists(sourceFilePath))
            {
                Console.Error.WriteLine($"Error: The file '{sourceFilePath}' does not exist.");
                return;
            }

            try
            {
                // Load the source workbook.
                using (Workbook sourceWorkbook = new Workbook(sourceFilePath))
                {
                    // Access the first worksheet (index 0).
                    Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];

                    // Create the range for rows 1‑50 (0‑49) and columns A‑D (0‑3).
                    Aspose.Cells.Range exportRange = sourceWorksheet.Cells.CreateRange(0, 0, 50, 4);

                    // Create a new workbook to hold the exported range.
                    using (Workbook exportWorkbook = new Workbook())
                    {
                        Worksheet exportWorksheet = exportWorkbook.Worksheets[0];

                        // Create a destination range in the new worksheet and copy the source range into it.
                        Aspose.Cells.Range destRange = exportWorksheet.Cells.CreateRange(
                            0,
                            0,
                            exportRange.RowCount,
                            exportRange.ColumnCount);
                        exportRange.Copy(destRange);

                        // Save the new workbook to a memory stream in CSV format.
                        using (MemoryStream csvStream = new MemoryStream())
                        {
                            exportWorkbook.Save(csvStream, SaveFormat.Csv);
                            csvStream.Position = 0; // Reset stream position for reading.

                            // Read the CSV content as a UTF‑8 string.
                            string csvContent;
                            using (StreamReader reader = new StreamReader(csvStream, Encoding.UTF8))
                            {
                                csvContent = reader.ReadToEnd();
                            }

                            Console.WriteLine("=== Exported CSV Content ===");
                            Console.WriteLine(csvContent);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred during export: {ex.Message}");
            }
        }
    }
}
