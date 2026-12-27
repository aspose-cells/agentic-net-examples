using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotShowErrorValuesDemo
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

                // Populate sample data that will cause a calculation error (division by zero)
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Value";
                cells["A2"].Value = "Item1";
                cells["B2"].Value = 10;
                cells["A3"].Value = "Item2";
                cells["B3"].Value = 0; // Will cause #DIV/0! in the calculated field

                // Create the pivot table using the non‑obsolete overload
                PivotTableCollection pivots = sheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old Add method
                    IsXlsClassic = true
                };
                // Source range, top‑left cell of the pivot (D5 => row 4, column 3)
                PivotTable pivot = pivots.Add("=Sheet1!A1:B3", 4, 3, options);

                // NOTE: The ShowErrorValues property is not available in the current API.
                // Calculation errors (e.g., #DIV/0!) will appear in the pivot cells automatically.

                // Add row field
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Add original data field
                pivot.AddFieldToArea(PivotFieldType.Data, "Value");

                // Add a calculated field: =100 / Value (will produce #DIV/0! for the second row)
                pivot.AddCalculatedField("Calc", "100/Value");
                pivot.AddFieldToArea(PivotFieldType.Data, "Calc");

                // Refresh the underlying cache and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotShowErrorValuesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table displays calculation errors (e.g., #DIV/0!) directly in the cells.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}