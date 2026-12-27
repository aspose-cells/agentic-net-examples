using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotLoadDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the workbook file path.
            //    If a path is supplied as a command‑line argument it is used,
            //    otherwise a default file name in the executable folder is tried.
            // ------------------------------------------------------------
            string filePath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";

            if (!System.IO.File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Create LoadOptions and enable parsing of pivot cached records.
                //    This ensures that any cached pivot data inside the file is
                //    read correctly when the workbook is loaded.
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.ParsingPivotCachedRecords = true;   // <-- exact property name

                // ------------------------------------------------------------
                // 3. Load the workbook using the configured LoadOptions.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(filePath, loadOptions);
                Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                // ------------------------------------------------------------
                // 4. Enumerate worksheets and report any pivot tables present.
                //    This step is optional but demonstrates that the workbook is
                //    ready for further pivot‑table operations.
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    if (pivots != null && pivots.Count > 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {pivots.Count} pivot table(s):");
                        foreach (PivotTable pivot in pivots)
                        {
                            Console.WriteLine($"  - PivotTable Name: {pivot.Name}");
                            Console.WriteLine($"    IsExcel2003Compatible: {pivot.IsExcel2003Compatible}");
                            // Example of accessing the underlying cache (read‑only)
                            PivotCache cache = pivot.PivotCache;
                            Console.WriteLine($"    Cache Source Type: {cache.SourceType}");
                        }
                    }
                }

                // ------------------------------------------------------------
                // 5. (Optional) Save a copy to verify that the workbook can be
                //    written after loading. This also proves that no hidden
                //    failures occurred during the load phase.
                // ------------------------------------------------------------
                string outputPath = "LoadedCopy.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"A copy of the loaded workbook has been saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // ------------------------------------------------------------
                // 6. Report any exception that occurs during loading.
                // ------------------------------------------------------------
                Console.WriteLine("An error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}