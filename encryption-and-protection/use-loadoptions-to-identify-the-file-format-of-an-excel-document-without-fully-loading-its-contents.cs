// Title: Identify Excel file format with Aspose.Cells LoadOptions without loading the workbook (C#)
// Common Searches: C# how to get Excel file type using Aspose.Cells LoadOptions without opening the workbook | Identify whether an .xlsx or .xls file using Aspose.Cells stream and LoadFormat.Auto | Determine Excel document format in .NET with minimal memory using Aspose.Cells | Use LoadOptions to read only header of Excel file for format detection in C#
// Tags: LoadOptions header‑based format identification Aspose.Cells | Workbook.FileFormat property usage | LoadFormat.Auto automatic Excel type identification | MemorySetting.MemoryPreference lightweight workbook init | stream‑based workbook creation without full load

using System;
using System.IO;
using Aspose.Cells;

namespace IdentifyExcelFormat
{
    // The example creates a LoadOptions object with LoadFormat.Auto and MemorySetting.MemoryPreference, opens the Excel file as a read‑only stream, and instantiates a Workbook. Aspose.Cells reads only the file header, sets the Workbook.FileFormat property, and prints the detected format while keeping the workbook content largely unloaded.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: IdentifyExcelFormat <path-to-excel-file>");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - {filePath}");
                return;
            }

            try
            {
                // Create LoadOptions with Auto detection.
                // LoadFormat.Auto tells Aspose.Cells to determine the format based on the file header.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);

                // Optional: reduce memory consumption when only format detection is required.
                // Setting MemorySetting to MemoryPreference tells the library to use the most
                // efficient memory handling strategy for the given file type.
                loadOptions.MemorySetting = MemorySetting.MemoryPreference;

                // Open the file stream (read‑only) – this avoids loading the entire file into memory.
                using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    // Initialise a Workbook with the stream and the LoadOptions.
                    // The constructor will parse only the necessary header information to
                    // determine the file format, not the full workbook data.
                    Workbook workbook = new Workbook(stream, loadOptions);

                    // After construction, the FileFormat property reflects the detected format.
                    FileFormatType detectedFormat = workbook.FileFormat;

                    Console.WriteLine($"File: {Path.GetFileName(filePath)}");
                    Console.WriteLine($"Detected format: {detectedFormat}");

                    // No further processing is performed, so the workbook's content remains
                    // largely unloaded, satisfying the "without fully loading its contents" requirement.
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while detecting the file format: {ex.Message}");
            }
        }
    }
}
