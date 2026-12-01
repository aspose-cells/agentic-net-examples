// Title: Load a large XLSX workbook with Aspose.Cells LightCells API while restricting memory usage to 200 MB in C#
// Common Searches: C# Aspose.Cells LightCells load large XLSX with memory limit 200 MB | How to configure MemorySetting.MemoryPreference for low‑memory Excel processing in Aspose.Cells | Open big Excel file using LightCells and keep process memory under 200 MB in .NET | Aspose.Cells example saving workbook as XLSB to reduce memory consumption | Measure memory usage after loading and saving a large XLSX with LightCells in C#
// Tags: Aspose.Cells LightCells low‑memory loading | C# MemorySetting.MemoryPreference XLSX | LightCellsDataProvider pass‑through implementation | Save workbook as XLSB using LightCells | large Excel file processing with limited memory

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsMemoryLimitDemo
{
    // The C# program validates input, sets LoadOptions.MemorySetting to MemoryPreference for low‑memory LightCells mode, loads a large XLSX workbook, reports memory usage, and saves it as an XLSB file using XlsbSaveOptions with a PassThroughLightCellsDataProvider, keeping overall memory consumption around 200 MB.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: LightCellsMemoryLimitDemo <input-xlsx-path> [output-path]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : "output_lightcells.xlsb";

            try
            {
                // -------------------------------------------------------------
                // 1. Configure LoadOptions for low‑memory (LightCells) mode
                // -------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    // Use memory‑saving mode; Aspose.Cells will cache data to temporary files.
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // -------------------------------------------------------------
                // 2. Load the workbook with the configured options
                // -------------------------------------------------------------
                Console.WriteLine("Loading workbook in low‑memory mode...");
                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine($"Workbook loaded. Worksheet count: {workbook.Worksheets.Count}");

                long memoryAfterLoad = GC.GetTotalMemory(forceFullCollection: true);
                Console.WriteLine($"Approx. memory used after load: {memoryAfterLoad / (1024 * 1024)} MB");

                // -------------------------------------------------------------
                // 3. Save the workbook using LightCells mode (XLSB format)
                // -------------------------------------------------------------
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    LightCellsDataProvider = new PassThroughLightCellsDataProvider()
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                Console.WriteLine("Saving workbook with LightCells to keep memory usage low...");
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                long memoryAfterSave = GC.GetTotalMemory(forceFullCollection: true);
                Console.WriteLine($"Approx. memory used after save: {memoryAfterSave / (1024 * 1024)} MB");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }

    // -------------------------------------------------------------------------
    // Custom LightCellsDataProvider that processes every cell unchanged.
    // Returning -1 from NextRow/NextCell tells the engine to iterate over all
    // rows and cells automatically.
    // -------------------------------------------------------------------------
    public class PassThroughLightCellsDataProvider : LightCellsDataProvider
    {
        // Gather string values to ensure they are written correctly.
        public bool IsGatherString()
        {
            return true;
        }

        // -1 means process all rows in the current sheet.
        public int NextRow()
        {
            return -1;
        }

        // -1 means process all cells in the current row.
        public int NextCell()
        {
            return -1;
        }

        // Return true to indicate that the sheet should be processed.
        public bool StartSheet(int sheetIndex)
        {
            return true;
        }

        // No special per‑row handling required.
        public void StartRow(Row row)
        {
        }

        // No modification; simply keep the existing cell value.
        public void StartCell(Cell cell)
        {
        }
    }
}
