// Title: Detect if an Excel workbook loaded from a MemoryStream is encrypted using Aspose.Cells for .NET
// Common Searches: how to determine if an Excel file in a MemoryStream is password protected with Aspose.Cells | using FileFormatUtil to check encryption status of a workbook in C# | load encrypted XLSX from stream with password using Aspose.Cells LoadOptions | detect encrypted Excel workbook before opening with Aspose.Cells .NET | check IsEncrypted property after DetectFileFormat in Aspose.Cells
// Tags: FileFormatUtil DetectFileFormat encryption detection | LoadOptions password handling for encrypted XLSX | MemoryStream based workbook loading Aspose.Cells | IsEncrypted flag evaluation in Aspose.Cells | pre‑load encryption check for Excel files

using System;
using System.IO;
using Aspose.Cells;

namespace DetectWorkbookEncryption
{
    // The example reads an Excel file into a MemoryStream, uses Aspose.Cells.FileFormatUtil.DetectFileFormat to obtain a FileFormatInfo object, reads its IsEncrypted flag, reports the format and encryption status, then loads the workbook either with a password via LoadOptions when encrypted or normally when not, and finally accesses cell A1.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (can be encrypted or plain)
            // Replace with an actual file path on your system for testing.
            string sourceFilePath = "sample.xlsx";

            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"Error: File not found at '{sourceFilePath}'.");
                return;
            }

            try
            {
                // Load the file into a memory stream
                byte[] fileBytes = File.ReadAllBytes(sourceFilePath);
                using (MemoryStream memoryStream = new MemoryStream(fileBytes))
                {
                    // Detect file format and encryption status using FileFormatUtil
                    FileFormatInfo formatInfo = FileFormatUtil.DetectFileFormat(memoryStream);
                    bool isEncrypted = formatInfo.IsEncrypted;

                    Console.WriteLine($"Detected file format: {formatInfo.FileFormatType}");
                    Console.WriteLine($"Workbook encrypted: {isEncrypted}");

                    // Reset stream position before any further processing
                    memoryStream.Position = 0;

                    Workbook workbook = null;

                    if (isEncrypted)
                    {
                        // If encrypted, you need to provide a password via LoadOptions.
                        // Replace with the actual password for the encrypted workbook.
                        string password = "your_password_here";

                        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                        {
                            Password = password
                        };

                        try
                        {
                            workbook = new Workbook(memoryStream, loadOptions);
                            Console.WriteLine("Workbook loaded successfully with the provided password.");
                        }
                        catch (Exception loadEx)
                        {
                            Console.WriteLine($"Failed to load encrypted workbook: {loadEx.Message}");
                        }
                    }
                    else
                    {
                        // Not encrypted – load normally.
                        workbook = new Workbook(memoryStream);
                        Console.WriteLine("Workbook loaded successfully (no encryption).");
                    }

                    // Optional: demonstrate accessing a cell if the workbook was loaded.
                    if (workbook != null)
                    {
                        Worksheet sheet = workbook.Worksheets[0];
                        string firstCellValue = sheet.Cells["A1"].StringValue;
                        Console.WriteLine($"First cell (A1) value: {firstCellValue}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
