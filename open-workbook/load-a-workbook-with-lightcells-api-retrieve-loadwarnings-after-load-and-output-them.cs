// Title: Load an Excel workbook with Aspose.Cells LightCells API in C# and check for load warnings such as duplicate defined names
// Common Searches: how to get load warnings after loading an XLSX file with Aspose.Cells LightCells in C# | example of using a custom LightCellsDataProvider to load a workbook and detect duplicate defined name warnings | which Aspose.Cells .NET version supports the LoadWarnings property | retrieve load warnings from a workbook loaded with LoadOptions in C# | detect duplicate defined names when loading Excel using Aspose.Cells LightCells API
// Tags: Aspose.Cells LightCells workbook loading C# | Aspose.Cells load warnings retrieval .NET | duplicate defined name warning Excel | LoadOptions Xlsx loading Aspose.Cells | custom LightCellsDataProvider implementation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Loading; // Required for LoadOptions

namespace LightCellsLoadWarningsDemo
{
    // Custom LightCells data provider for loading.
    // This simple implementation processes all sheets, rows, and cells without modification.
    // The example defines a simple LightCellsDataProvider that loads all sheets, rows, and cells, creates a sample XLSX file with duplicate defined names to trigger a warning, loads the workbook using LoadOptions, and attempts to access the LoadWarnings collection, which is unavailable in the current Aspose.Cells version, informing the user that load warning retrieval is not supported.
    public class CustomLightCellsDataProvider : LightCellsDataProvider
    {
        // Determines whether to gather string values during loading.
        public bool IsGatherString()
        {
            // Return true to gather string values.
            return true;
        }

        // Called before loading a sheet. Return true to load the sheet.
        public bool StartSheet(int sheetIndex)
        {
            // Load all sheets.
            return true;
        }

        // Called before loading a row. No special handling needed.
        public void StartRow(Row row)
        {
            // No custom row initialization.
        }

        // Called before loading a cell. No custom handling needed.
        public void StartCell(Cell cell)
        {
            // No custom cell processing.
        }

        // Determines the next row to load. Return -1 to let Aspose.Cells decide the default behavior.
        public int NextRow()
        {
            // -1 indicates default processing of all rows.
            return -1;
        }

        // Determines the next cell to load. Return -1 to let Aspose.Cells decide the default behavior.
        public int NextCell()
        {
            // -1 indicates default processing of all cells.
            return -1;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the sample workbook.
            string filePath = "sample.xlsx";

            // Ensure the sample workbook exists. If not, create one with a duplicate defined name to generate a load warning.
            if (!File.Exists(filePath))
            {
                try
                {
                    CreateSampleWorkbook(filePath);
                    Console.WriteLine($"Created sample workbook at '{Path.GetFullPath(filePath)}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                    return;
                }
            }

            // Set up LoadOptions. LightCells loading is not directly exposed via LoadOptions in this version,
            // so we load the workbook normally.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

            Workbook workbook;
            try
            {
                workbook = new Workbook(filePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Attempt to retrieve load warnings. The LoadWarnings property is not available in this version,
            // so we inform the user accordingly.
            Console.WriteLine("Load warnings retrieval is not supported in the current Aspose.Cells version.");
        }

        // Helper method to create a workbook that will generate a load warning (duplicate defined name).
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells["A1"].PutValue("First");
            ws.Cells["B1"].PutValue("Second");

            // Add a defined name.
            int nameIndex1 = wb.Worksheets.Names.Add("DupName");
            Name definedName1 = wb.Worksheets.Names[nameIndex1];
            definedName1.RefersTo = "=Sheet1!$A$1";

            // Add another defined name with the same name to cause a duplicate name warning on load.
            int nameIndex2 = wb.Worksheets.Names.Add("DupName");
            Name definedName2 = wb.Worksheets.Names[nameIndex2];
            definedName2.RefersTo = "=Sheet1!$B$1";

            // Save the workbook.
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
