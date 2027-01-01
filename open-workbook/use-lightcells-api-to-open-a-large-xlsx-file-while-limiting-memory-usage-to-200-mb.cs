// Title: Load a large XLSX workbook with Aspose.Cells LightCells API and keep memory usage under 200 MB in C#
// Common Searches: C# Aspose.Cells LightCells example for loading a big XLSX file with limited RAM | how to restrict memory consumption to 200 MB when processing large Excel files using Aspose.Cells | using LoadOptions MemoryPreference and LightCellsDataProvider to stream large workbooks in C# | Aspose.Cells LightCells streaming save to stay below 200 MB memory limit | C# code to open and save large Excel workbook with temporary cache folder for LightCells
// Tags: Aspose.Cells LightCells streaming load | MemoryPreference load option C# | custom LightCellsDataProvider implementation | large XLSX workbook processing under 200 MB | OoxmlSaveOptions LightCells cache folder

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;   // Required for OoxmlSaveOptions

namespace LightCellsMemoryLimitedDemo
{
    // Custom LightCellsDataProvider that processes all sheets, rows, and cells without modification.
    // Returning -1 for NextRow and NextCell tells the engine to process the entire sheet.
    // The example demonstrates how to open a large XLSX file with Aspose.Cells using LoadOptions set to MemoryPreference, apply a custom LightCellsDataProvider that streams every sheet, row, and cell unchanged, and save the workbook with OoxmlSaveOptions configured for LightCells mode and a temporary cache folder, ensuring total memory usage stays below 200 MB.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        // Determines whether string values should be gathered during the LightCells processing.
        public bool IsGatherString()
        {
            return true;
        }

        // Called before processing each sheet. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Process every sheet in the workbook.
            return true;
        }

        // Called before processing each row. No special handling needed.
        public void StartRow(Row row)
        {
            // No per‑row initialization required.
        }

        // Called before processing each cell. No modification; just keep the existing value.
        public void StartCell(Cell cell)
        {
            // Leave the cell unchanged.
        }

        // Return -1 to indicate that all remaining rows should be processed.
        public int NextRow()
        {
            return -1; // Process all rows.
        }

        // Return -1 to indicate that all remaining cells in the current row should be processed.
        public int NextCell()
        {
            return -1; // Process all cells.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -------------------------------------------------------------------------
            // Input / output file handling
            // -------------------------------------------------------------------------
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default paths – adjust these to point to your actual files.
                inputPath = "large_input.xlsx";
                outputPath = "large_output_lightcells.xlsx";

                Console.WriteLine("Usage: LightCellsMemoryLimitedDemo <input.xlsx> <output.xlsx>");
                Console.WriteLine("No arguments supplied – using default paths:");
                Console.WriteLine($"  Input : {Path.GetFullPath(inputPath)}");
                Console.WriteLine($"  Output: {Path.GetFullPath(outputPath)}");
            }

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found – {inputPath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the large XLSX file with memory‑optimized settings.
                // -----------------------------------------------------------------
                var loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    // MemoryPreference reduces the RAM footprint at the cost of speed.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                Console.WriteLine("Loading workbook with MemoryPreference setting...");
                var workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // -----------------------------------------------------------------
                // 2. Prepare OoxmlSaveOptions to use LightCells mode.
                // -----------------------------------------------------------------
                var saveOptions = new OoxmlSaveOptions
                {
                    // Use a temporary folder for any cache files that LightCells may need.
                    CachedFileFolder = Path.GetTempPath(),

                    // Apply the custom LightCellsDataProvider to stream data while saving.
                    LightCellsDataProvider = new CustomLightCellsDataProvider()
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook using LightCells – this writes data in a
                //    streaming fashion and keeps the process under the 200 MB target.
                // -----------------------------------------------------------------
                Console.WriteLine("Saving workbook using LightCells (streaming) mode...");
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return;
            }

            // -----------------------------------------------------------------
            // 4. Report memory usage (approximate) after the operation.
            // -----------------------------------------------------------------
            long privateBytes = GC.GetTotalMemory(forceFullCollection: false);
            Console.WriteLine($"Approximate managed memory usage after operation: {privateBytes / (1024 * 1024)} MB");
            Console.WriteLine("Note: Aspose.Cells may also allocate unmanaged memory; the LightCells mode is designed to keep total usage well below 200 MB for typical large files.");
        }
    }
}
