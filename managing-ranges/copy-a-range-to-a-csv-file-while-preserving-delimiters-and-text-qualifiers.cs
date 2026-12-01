// Title: Copy a specific Excel range to a CSV file with a custom delimiter and preserved text qualifiers using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export only range A1:C5 to CSV with custom separator | How to set text qualifier when saving an Excel range as CSV using Aspose.Cells | C# save selected worksheet area to CSV with comma delimiter using TxtSaveOptions | Export Excel range to CSV preserving quotes Aspose.Cells .NET example | Save part of an Excel workbook as CSV file with a specific delimiter in C#
// Tags: Aspose.Cells TxtSaveOptions CSV export | Excel CellArea selection C# | custom CSV separator Aspose.Cells | normal text quoting Aspose.Cells | partial workbook export to CSV .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace CopyRangeToCsv
{
    // The example loads an Excel workbook, converts a user‑defined range (e.g., "A1:C5") into a CellArea, configures TxtSaveOptions with a custom delimiter, UTF‑8 encoding, and normal text quoting, then saves only that range to a CSV file, creating the output folder if needed and optionally displaying the generated CSV content.
    class Program
    {
        static void Main(string[] args)
        {
            // -------------------- Configuration --------------------
            // Path to the source Excel file (must exist)
            string sourceExcelPath = "input.xlsx";

            // The range to copy – can be any valid Excel range (e.g., "A1:C5")
            string rangeAddress = "A1:C5";

            // Path for the resulting CSV file
            string outputCsvPath = "output.csv";

            // Delimiter to use in the CSV file (comma is standard)
            char csvSeparator = ',';
            // -------------------------------------------------------

            try
            {
                // Validate source file existence
                if (!File.Exists(sourceExcelPath))
                {
                    Console.WriteLine($"Error: Source file \"{sourceExcelPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(sourceExcelPath);

                // Get the first worksheet (or modify to select a specific one)
                Worksheet worksheet = workbook.Worksheets[0];

                // Parse the range address into a CellArea (Aspose.Cells requires start and end cells)
                CellArea exportArea;
                if (rangeAddress.Contains(":"))
                {
                    string[] parts = rangeAddress.Split(':');
                    exportArea = CellArea.CreateCellArea(parts[0], parts[1]);
                }
                else
                {
                    // Single cell range
                    exportArea = CellArea.CreateCellArea(rangeAddress, rangeAddress);
                }

                // Configure TxtSaveOptions for CSV export
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    Separator = csvSeparator,
                    SeparatorString = csvSeparator.ToString(),
                    Encoding = Encoding.UTF8,
                    ExportArea = exportArea,
                    ExportAllSheets = false,
                    QuoteType = TxtValueQuoteType.Normal
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputCsvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the selected range as a CSV file
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Range \"{rangeAddress}\" has been successfully copied to \"{outputCsvPath}\".");

                // Preview the CSV content (optional)
                try
                {
                    Console.WriteLine("CSV content preview:");
                    Console.WriteLine(File.ReadAllText(outputCsvPath));
                }
                catch (Exception previewEx)
                {
                    Console.WriteLine("Unable to read the generated CSV file:");
                    Console.WriteLine(previewEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying the range to CSV:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
