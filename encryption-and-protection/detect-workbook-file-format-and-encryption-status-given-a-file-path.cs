// Title: Detect Excel file format and password‑protection status using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells detect Excel file type without opening the workbook | How to check if an Excel workbook is password protected with Aspose.Cells .NET | Determine spreadsheet format and encryption using Aspose.Cells FileFormatUtil | Identify encrypted Excel files programmatically in C# using Aspose.Cells | Get file format and encryption flag of a workbook path with Aspose.Cells
// Tags: Aspose.Cells file format detection C# | Aspose.Cells workbook encryption check | FileFormatUtil detect spreadsheet type | Check Excel password protection Aspose.Cells | Load workbook without password exception handling

using System;
using System.IO;
using Aspose.Cells;

// A C# console program that validates a workbook path, uses Aspose.Cells.FileFormatUtil.DetectFileFormat to identify the Excel file format, attempts to load the workbook without a password to infer encryption (catching CellsException), and prints the file name, full path, detected format, and encryption status.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Program <workbook-file-path>");
                return;
            }

            string filePath = args[0];

            // Ensure the file exists before attempting to load it
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - {filePath}");
                return;
            }

            // Detect file format using FileFormatUtil
            FileFormatType format;
            try
            {
                var info = FileFormatUtil.DetectFileFormat(filePath);
                format = info.FileFormatType;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to determine file format: {ex.Message}");
                return;
            }

            // Detect encryption status by attempting to load without a password
            bool isEncrypted = false;
            try
            {
                using (var wb = new Workbook(filePath))
                {
                    // If loading succeeds, the workbook is not encrypted
                    isEncrypted = false;
                }
            }
            catch (CellsException)
            {
                // Loading failed with CellsException – likely encrypted
                isEncrypted = true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error while checking encryption: {ex.Message}");
                return;
            }

            // Output results
            Console.WriteLine($"File: {Path.GetFileName(filePath)}");
            Console.WriteLine($"Full Path: {Path.GetFullPath(filePath)}");
            Console.WriteLine($"Detected Format: {format}");
            Console.WriteLine($"Is Encrypted: {isEncrypted}");
        }
        catch (Exception ex)
        {
            // Catch-all for any unforeseen runtime errors
            Console.WriteLine($"Fatal error: {ex.Message}");
        }
    }
}
