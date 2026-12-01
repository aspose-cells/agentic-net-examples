// Title: Load an Excel workbook from a MemoryStream and determine its file format using Aspose.Cells for .NET
// Common Searches: how to load an Excel workbook from a byte array using Aspose.Cells in C# | detect the Excel file format after loading a workbook from a MemoryStream with Aspose.Cells | Aspose.Cells C# read Excel file from memory and get FileFormat property | C# program to read Excel bytes into Aspose.Cells workbook and output detected format | using Aspose.Cells to open an in‑memory Excel file and identify its format
// Tags: in‑memory workbook initialization Aspose.Cells | file format detection Aspose.Cells C# | read Excel bytes into Aspose.Cells workbook | auto detect Excel format with Aspose.Cells | handling Excel data from byte array Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMemoryLoadDemo
{
    // The example reads an Excel file into a byte array, creates a MemoryStream from the bytes, loads the workbook with Aspose.Cells (which automatically detects the file format), retrieves the FileFormat property, and writes the detected format to the console while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Adjust as needed.
            const string sourceFilePath = "sample.xlsx";

            // Verify that the source file exists before attempting to read it.
            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"Error: File \"{sourceFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Read the entire file into a byte array.
                byte[] fileBytes = File.ReadAllBytes(sourceFilePath);

                // Load the workbook from a memory stream.
                using (MemoryStream memoryStream = new MemoryStream(fileBytes))
                {
                    // The constructor automatically detects the file format.
                    Workbook workbook = new Workbook(memoryStream);

                    // Retrieve the detected file format.
                    FileFormatType detectedFormat = workbook.FileFormat;

                    // Output the results.
                    Console.WriteLine("Workbook loaded from memory stream successfully.");
                    Console.WriteLine($"Detected file format: {detectedFormat}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
