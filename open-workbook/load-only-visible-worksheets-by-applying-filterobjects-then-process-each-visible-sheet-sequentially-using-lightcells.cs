using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Rendering;

namespace AsposeCellsLightCellsDemo
{
    // Custom LightCellsDataProvider that writes each cell's address and value to the console.
    class ConsoleLightCellsDataProvider : LightCellsDataProvider
    {
        private readonly int _targetSheetIndex;

        public ConsoleLightCellsDataProvider(int targetSheetIndex)
        {
            _targetSheetIndex = targetSheetIndex;
        }

        // Called for each sheet. Return true only for the sheet we want to process.
        public bool StartSheet(int sheetIndex)
        {
            return sheetIndex == _targetSheetIndex;
        }

        // Called when a new row starts. No special handling needed.
        public void StartRow(Row row) { }

        // Continue to the next row.
        public int NextRow()
        {
            return 1;
        }

        // Called when a new cell starts. Write its address and value to the console.
        public void StartCell(Cell cell)
        {
            string address = cell.Name; // A1 style address.
            string value = cell.Value?.ToString() ?? string.Empty;
            Console.WriteLine($"Sheet[{_targetSheetIndex}] {address} = {value}");
        }

        // Continue to the next cell.
        public int NextCell()
        {
            return 1;
        }

        // Gather string values.
        public bool IsGatherString()
        {
            return true;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(inputPath, loadOptions);

                Console.WriteLine($"Workbook loaded successfully. Total worksheets: {workbook.Worksheets.Count}");

                // Process each visible worksheet.
                for (int sheetIdx = 0; sheetIdx < workbook.Worksheets.Count; sheetIdx++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIdx];

                    if (!sheet.IsVisible)
                    {
                        Console.WriteLine($"Skipping hidden worksheet: '{sheet.Name}'.");
                        continue;
                    }

                    Console.WriteLine($"\n--- Processing visible worksheet: '{sheet.Name}' ---");

                    // Apply a simple filter to any ListObject (table) on the sheet.
                    if (sheet.ListObjects.Count > 0)
                    {
                        foreach (ListObject listObj in sheet.ListObjects)
                        {
                            try
                            {
#pragma warning disable CS0618 // Suppress obsolete warning for Filter()
                                AutoFilter autoFilter = listObj.Filter();
#pragma warning restore CS0618

                                // Example: show rows where the first column value > 0.
                                autoFilter.Custom(0, FilterOperatorType.GreaterThan, 0);
                                string tableName = listObj.DisplayName ?? $"Table_{sheetIdx}";
                                Console.WriteLine($"Applied filter on ListObject '{tableName}' (first column > 0).");
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to apply filter on a ListObject: {ex.Message}");
                            }
                        }
                    }

                    // Set up LightCells processing using TxtSaveOptions.
                    TxtSaveOptions txtOptions = new TxtSaveOptions
                    {
                        Encoding = Encoding.UTF8,
                        LightCellsDataProvider = new ConsoleLightCellsDataProvider(sheetIdx)
                    };

                    // Save to a memory stream; the provider handles the output.
                    using (MemoryStream ms = new MemoryStream())
                    {
                        workbook.Save(ms, txtOptions);
                    }

                    Console.WriteLine($"Finished processing worksheet: '{sheet.Name}'.");
                }

                Console.WriteLine("\nAll visible worksheets have been processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}