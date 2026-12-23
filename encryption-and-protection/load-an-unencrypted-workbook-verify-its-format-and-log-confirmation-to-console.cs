// Title: Load an unencrypted Excel workbook, verify its format, and output details to the console using Aspose.Cells for .NET
// Common Searches: how to load an unencrypted .xlsx file with Aspose.Cells in C# and check the file format | c# console application using Aspose.Cells to read a workbook and print the detected format | asp.net load workbook with Aspose.Cells and display worksheet count after loading | handling missing Excel file error when opening a workbook with Aspose.Cells in .NET
// Tags: load unencrypted workbook Aspose.Cells | detect workbook file format Aspose.Cells | verify worksheet count Aspose.Cells | log workbook details to console Aspose.Cells | missing file error handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadVerify
{
    // The sample determines the workbook path from command‑line arguments or a default file, validates its existence, loads the workbook with Aspose.Cells (which auto‑detects the format), reads the FileFormat property, logs the successful load, detected format, and worksheet count to the console, and reports errors such as missing or corrupted files.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Fallback to a sample file in the same directory as the executable.
                workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");
            }

            // Validate that the file exists.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook. The constructor automatically detects the format.
                Workbook workbook = new Workbook(workbookPath);

                // Verify the format using the FileFormat property.
                // The property returns a FileFormatType enum value.
                FileFormatType format = workbook.FileFormat;

                // Log confirmation to the console.
                Console.WriteLine($"Workbook loaded successfully from \"{workbookPath}\".");
                Console.WriteLine($"Detected format: {format}");

                // Additional sanity check: ensure the workbook actually contains at least one worksheet.
                if (workbook.Worksheets.Count > 0)
                {
                    Console.WriteLine($"Worksheet count: {workbook.Worksheets.Count}");
                }
                else
                {
                    Console.WriteLine("Warning: The workbook contains no worksheets.");
                }
            }
            catch (Exception ex)
            {
                // Catch any errors (e.g., corrupted file, unsupported format) and report them.
                Console.Error.WriteLine($"Failed to load workbook: {ex.Message}");
            }
        }
    }
}
