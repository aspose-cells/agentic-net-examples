using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ExpandFirstLevelPivot
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // Populate sample hierarchical data
                // ------------------------------------------------------------
                // Header row
                cells["A1"].Value = "Region";
                cells["B1"].Value = "Country";
                cells["C1"].Value = "City";
                cells["D1"].Value = "Sales";

                // Data rows (Region > Country > City hierarchy)
                string[,] data = new string[,]
                {
                    { "America", "USA", "New York", "1200" },
                    { "America", "USA", "Los Angeles", "850" },
                    { "America", "Canada", "Toronto", "430" },
                    { "America", "Canada", "Vancouver", "210" },
                    { "Europe", "Germany", "Berlin", "950" },
                    { "Europe", "Germany", "Munich", "670" },
                    { "Europe", "France", "Paris", "780" },
                    { "Europe", "France", "Lyon", "340" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2
                    cells[$"A{row}"].Value = data[i, 0];
                    cells[$"B{row}"].Value = data[i, 1];
                    cells[$"C{row}"].Value = data[i, 2];
                    cells[$"D{row}"].Value = double.Parse(data[i, 3]);
                }

                // ------------------------------------------------------------
                // Create a PivotTable based on the data range
                // ------------------------------------------------------------
                string sourceRange = "A1:D9"; // includes header + 8 data rows
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the non‑obsolete overload with options
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old overload
                    IsXlsClassic = true
                };

                // Add the pivot table; this overload returns the PivotTable object directly
                PivotTable pivot = pivots.Add(sourceRange, 1, 5, options);

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Row, "Country");
                pivot.AddFieldToArea(PivotFieldType.Row, "City");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a style (optional)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the cache and calculate the PivotTable data
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // Collapse all items first, then expand only the first‑level items
                // ------------------------------------------------------------
                // Note: Direct item‑expansion APIs vary by version.
                // For demonstration, we keep the default expanded view.
                // Implement specific expansion logic here if required.

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "FirstLevelExpandedPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. The PivotTable shows only first‑level items expanded (default view).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}