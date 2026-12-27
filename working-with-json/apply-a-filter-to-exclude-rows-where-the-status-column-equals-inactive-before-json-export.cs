using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Json;

namespace AsposeCellsJsonExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputJsonPath = "output.json";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Locate the column that contains the header "Status"
                // ------------------------------------------------------------
                int statusColumnIndex = -1;
                int maxColumn = worksheet.Cells.MaxColumn; // zero‑based index of the last column
                for (int col = 0; col <= maxColumn; col++)
                {
                    string header = worksheet.Cells[0, col].StringValue?.Trim();
                    if (string.Equals(header, "Status", StringComparison.OrdinalIgnoreCase))
                    {
                        statusColumnIndex = col;
                        break;
                    }
                }

                if (statusColumnIndex == -1)
                {
                    Console.Error.WriteLine("Error: Could not find a column with header \"Status\" in the first row.");
                    return;
                }

                // ------------------------------------------------------------
                // 2. Apply an AutoFilter that excludes rows where Status = "Inactive"
                // ------------------------------------------------------------
                // Define the range for the AutoFilter – use the worksheet's used range
                var usedRange = worksheet.Cells.MaxDisplayRange;
                string usedRangeAddress = usedRange?.Address ?? "A1";

                worksheet.AutoFilter.Range = usedRangeAddress;

                // Apply a custom filter: "<>Inactive" means NOT equal to "Inactive"
                worksheet.AutoFilter.Filter(statusColumnIndex, "<>Inactive");
                worksheet.AutoFilter.Refresh();

                // ------------------------------------------------------------
                // 3. Export the filtered data to JSON
                // ------------------------------------------------------------
                // Use the same range that was used for the AutoFilter
                Aspose.Cells.Range exportRange = usedRange;

                // Configure JSON export options
                JsonSaveOptions jsonOptions = new JsonSaveOptions
                {
                    // Optional: make the output a JSON object rather than an array
                    AlwaysExportAsJsonObject = false,

                    // Keep the Excel‑style structure (rows/columns)
                    ToExcelStruct = true
                };

                // Convert the range to JSON string (only visible rows are exported)
                string json = exportRange.ToJson(jsonOptions);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputJsonPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write JSON to file
                File.WriteAllText(outputJsonPath, json);
                Console.WriteLine($"JSON export completed successfully. File saved to \"{outputJsonPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}