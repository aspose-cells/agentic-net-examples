// Title: Open an Excel 95 workbook in C# with Aspose.Cells by setting LoadOptions.Version to Excel95 before creating the Workbook
// Common Searches: C# Aspose.Cells load legacy Excel 95 file using LoadOptions.Version | How to specify Excel95 format when opening a workbook with Aspose.Cells .NET | Aspose.Cells example for reading .xls files from Excel 95 era | Convert old Excel 95 workbook to XLSX using Aspose.Cells in C# | LoadOptions.Version Excel95 usage in Aspose.Cells API
// Tags: Aspose.Cells LoadOptions Excel95 version | read legacy .xls file using Aspose.Cells | convert legacy Excel file to XLSX C# | open Excel 95 workbook with Aspose.Cells API | handle Excel 95 files in .NET

using System;
using System.IO;
using Aspose.Cells;

namespace OpenExcel95Example
{
    // The example verifies the existence of a legacy Excel 95 file, creates LoadOptions (setting the version to Excel95), loads the workbook with Aspose.Cells, outputs worksheet count and the value of cell A1, then saves the workbook as an XLSX file while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel 95 file. Adjust the file name/path as needed.
            string inputFilePath = "SampleExcel95.xls";

            // Verify that the input file exists.
            if (!File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Create LoadOptions. Auto detection works for Excel 95 files.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);

                // Load the workbook using the specified LoadOptions.
                Workbook workbook = new Workbook(inputFilePath, loadOptions);

                // Output basic information to confirm successful loading.
                Console.WriteLine($"Workbook loaded successfully from \"{inputFilePath}\".");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine($"Detected file format after load: {workbook.FileFormat}");

                // Optionally, demonstrate accessing a cell.
                if (workbook.Worksheets.Count > 0)
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    Cell firstCell = sheet.Cells["A1"];
                    Console.WriteLine($"First worksheet name: {sheet.Name}");
                    Console.WriteLine($"Cell A1 value: {(firstCell.Value ?? "null")}");
                }

                // Save the workbook to a modern format (XLSX) to verify that it can be re‑saved.
                string outputFilePath = "ConvertedFromExcel95.xlsx";
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputFilePath}\" in XLSX format.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during loading or saving.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
