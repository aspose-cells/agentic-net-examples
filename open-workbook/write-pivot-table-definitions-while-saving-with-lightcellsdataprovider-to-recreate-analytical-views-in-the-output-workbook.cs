using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace LightCellsPivotDemo
{
    // Custom LightCellsDataProvider that simply passes through cells without modification.
    public class SimpleLightCellsDataProvider : LightCellsDataProvider
    {
        // Indicates whether string values should be gathered during saving.
        public bool IsGatherString()
        {
            return true;
        }

        // Return -1 to let Aspose.Cells handle cell iteration automatically.
        public int NextCell()
        {
            return -1;
        }

        // Return -1 to let Aspose.Cells handle row iteration automatically.
        public int NextRow()
        {
            return -1;
        }

        // Called before a cell is written. No custom processing needed.
        public void StartCell(Cell cell)
        {
            // No custom logic; let the default cell value be saved.
        }

        // Called before a row is processed. No custom processing needed.
        public void StartRow(Row row)
        {
            // No custom logic.
        }

        // Called before a sheet is processed. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            return true;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and populate it with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample data rows
                string[,] data = new string[,]
                {
                    { "Laptop", "Electronics", "2020", "1500" },
                    { "Phone",  "Electronics", "2020", "1200" },
                    { "Shirt",  "Clothing",    "2020", "800"  },
                    { "Laptop", "Electronics", "2021", "1700" },
                    { "Phone",  "Electronics", "2021", "1300" },
                    { "Shirt",  "Clothing",    "2021", "900"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        cells[i + 1, j].PutValue(data[i, j]);
                    }
                }

                // 2. Add a pivot table that summarizes sales by Product and Year.
                string sourceRange = "A1:D7"; // Includes header row.
                string destCell = "F3";

                // Create pivot table (using overload that accepts range strings).
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destCell, "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table.
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Product
                pivot.AddFieldToArea(PivotFieldType.Column, 2);   // Year
                pivot.AddFieldToArea(PivotFieldType.Data, 3);     // Sales

                // Optional: set a number format for the data field.
                pivot.DataFields[0].NumberFormat = "#,##0";

                // Refresh the pivot cache (replaces obsolete RefreshData).
                pivot.PivotCache.Refresh();

                // Calculate the pivot data.
                pivot.CalculateData();

                // 3. Save the workbook using LightCellsDataProvider to ensure the pivot definition
                //    is persisted in a lightweight manner.
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
                {
                    LightCellsDataProvider = new SimpleLightCellsDataProvider()
                };

                using (MemoryStream ms = new MemoryStream())
                {
                    // Save the workbook to the memory stream.
                    workbook.Save(ms, saveOptions);

                    // Reset stream position for reading.
                    ms.Seek(0, SeekOrigin.Begin);

                    // Load the workbook back from the stream to verify the pivot table.
                    Workbook loadedWorkbook = new Workbook(ms);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                    Console.WriteLine("Workbook saved and reloaded successfully.");
                    Console.WriteLine($"Number of pivot tables in the loaded sheet: {loadedSheet.PivotTables.Count}");

                    if (loadedSheet.PivotTables.Count > 0)
                    {
                        PivotTable loadedPivot = loadedSheet.PivotTables[0];
                        CellArea dataArea = loadedPivot.DataBodyRange;
                        Console.WriteLine($"Pivot data range: {dataArea.StartRow},{dataArea.StartColumn} to {dataArea.EndRow},{dataArea.EndColumn}");
                    }

                    // Optionally, save to a physical file for manual inspection.
                    string outputPath = "PivotWithLightCells.xlsx";

                    // Ensure the directory exists (if any).
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    loadedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook written to {Path.GetFullPath(outputPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}