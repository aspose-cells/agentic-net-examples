// Title: Detect Excel workbook format from a read‑only stream and log the result using Aspose.Cells for .NET
// Common Searches: how to use Aspose.Cells FileFormatUtil to detect Excel file type from a stream in C# | C# console application to identify workbook format (xls, xlsx, csv) with Aspose.Cells | log detected Excel workbook format using Aspose.Cells .NET library | detect and display Excel file format from a file path using Aspose.Cells FileFormatUtil | handle unsupported or corrupted Excel files when detecting format with Aspose.Cells
// Tags: Aspose.Cells FileFormatUtil format detection | C# read‑only stream Excel format identification | log workbook file format .NET console | exception handling Aspose.Cells format detection | detect xls xlsx csv using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookFormatDetector
{
    // A C# console program that validates a workbook path, opens the file as a read‑only stream, uses Aspose.Cells.FileFormatUtil.DetectFileFormat to determine the Excel file format (e.g., XLS, XLSX, CSV), and writes the file name and detected format to the console while providing robust exception handling for corrupted or unsupported files.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookFormatDetector <path-to-workbook>");
                return;
            }

            string filePath = args[0];

            // Ensure the file exists before attempting to open it
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found – \"{filePath}\"");
                return;
            }

            try
            {
                // Open the file as a read‑only stream
                using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    // Detect the file format using Aspose.Cells utility
                    FileFormatInfo formatInfo = FileFormatUtil.DetectFileFormat(stream);

                    // Log the detected format
                    Console.WriteLine($"File: {Path.GetFileName(filePath)}");
                    Console.WriteLine($"Detected Format Type : {formatInfo.FileFormatType}");

                    // Additional format details can be derived from FileFormatType if needed
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors (e.g., corrupted file, unsupported format)
                Console.WriteLine($"An error occurred while detecting the file format: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
