using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace CsvToJsonStreaming
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects two command‑line arguments:
        /// 1. Path to the source CSV file (large file).
        /// 2. Path where the resulting JSON file will be written.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: CsvToJsonStreaming <inputCsvPath> <outputJsonPath>");
                return;
            }

            string csvPath = args[0];
            string jsonPath = args[1];

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the CSV file using streaming (LoadOptions with a FileStream)
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                using (FileStream csvStream = new FileStream(csvPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    // Load workbook from the CSV stream.
                    Workbook workbook = new Workbook(csvStream, loadOptions);

                    // -----------------------------------------------------------------
                    // 2. Prepare JSON save options (no LightCells for JSON in this version)
                    // -----------------------------------------------------------------
                    JsonSaveOptions jsonSaveOptions = new JsonSaveOptions();

                    // -----------------------------------------------------------------
                    // 3. Save the workbook as JSON
                    // -----------------------------------------------------------------
                    // Ensure the output directory exists.
                    string outputDir = Path.GetDirectoryName(jsonPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    workbook.Save(jsonPath, jsonSaveOptions);
                }

                Console.WriteLine($"CSV file '{csvPath}' has been successfully converted to JSON at '{jsonPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// A minimal LightCellsDataProvider implementation that enables LightCells mode
        /// without altering the workbook data. All methods simply return defaults that
        /// tell the engine to process the existing cells.
        /// </summary>
        private class PassThroughLightCellsProvider : LightCellsDataProvider
        {
            public bool IsGatherString() => false;
            public bool StartSheet(int sheetIndex) => true;
            public void StartRow(Row row) { }
            public void StartCell(Cell cell) { }
            public int NextRow() => 1;
            public int NextCell() => 1;
        }
    }
}