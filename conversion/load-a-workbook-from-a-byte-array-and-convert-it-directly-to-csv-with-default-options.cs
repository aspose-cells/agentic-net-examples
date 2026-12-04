// Title: Convert an Excel workbook loaded from a byte array to CSV using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert workbook from MemoryStream to CSV | How to save Excel data from a byte[] as CSV with default settings in .NET | Aspose.Cells load Excel file from byte array and export to CSV file | Saving workbook to CSV directly from a byte array using Aspose.Cells | Example of converting in‑memory Excel to CSV with Aspose.Cells C#
// Tags: load workbook from byte array Aspose.Cells | save workbook as CSV Aspose.Cells | C# memory stream Excel CSV conversion | default SaveFormat.Csv Aspose.Cells | byte array Excel conversion .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCsvConversion
{
    // The example reads an Excel file into a byte array, creates a MemoryStream, loads it with Aspose.Cells, and saves the workbook directly to a CSV file using the default SaveFormat.Csv settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (any format supported by Aspose.Cells)
            const string inputFilePath = "input.xlsx";

            // Path for the generated CSV file
            const string outputCsvPath = "output.csv";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputFilePath))
                {
                    Console.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                    return;
                }

                // Load the entire workbook into a byte array
                byte[] workbookBytes = File.ReadAllBytes(inputFilePath);
                Console.WriteLine($"Loaded {workbookBytes.Length} bytes from \"{inputFilePath}\".");

                // Create a memory stream from the byte array
                using (MemoryStream ms = new MemoryStream(workbookBytes))
                {
                    // Initialize the Workbook from the stream
                    Workbook workbook = new Workbook(ms);
                    Console.WriteLine("Workbook successfully loaded from byte array.");

                    // Save the workbook directly to CSV using default options
                    // SaveFormat.Csv uses default comma separator and UTF-8 encoding
                    workbook.Save(outputCsvPath, SaveFormat.Csv);
                    Console.WriteLine($"Workbook converted to CSV and saved as \"{outputCsvPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
