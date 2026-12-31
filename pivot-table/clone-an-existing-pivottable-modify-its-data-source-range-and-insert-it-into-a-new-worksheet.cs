using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClonePivotTableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ClonedPivotDemo.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare sample data in the first worksheet
                // -------------------------------------------------
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceData";
                Cells cells = sourceSheet.Cells;

                // Header row
                cells["A1"].PutValue("fruit");
                cells["B1"].PutValue("year");
                cells["C1"].PutValue("amount");

                // Sample rows
                string[] fruits = { "grape", "blueberry", "kiwi", "cherry", "grape", "blueberry", "kiwi", "cherry" };
                int[] years =   { 2020,   2020,       2020,   2020,   2021,   2021,       2021,   2021 };
                int[] amounts = { 50,    60,         70,     80,     90,     100,        110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);    // Column B
                    cells[i + 2, 2].PutValue(amounts[i]);  // Column C
                }

                // Extra rows to be added later
                cells["A11"].PutValue("grape");
                cells["B11"].PutValue(2022);
                cells["C11"].PutValue(130);

                cells["A12"].PutValue("blueberry");
                cells["B12"].PutValue(2022);
                cells["C12"].PutValue(140);

                // -------------------------------------------------
                // 2. Create the original PivotTable
                // -------------------------------------------------
                PivotTableCollection sourcePivots = sourceSheet.PivotTables;
                // Using the obsolete overload is acceptable for this demo; it creates an XLS classic pivot.
                int originalPivotIndex = sourcePivots.Add("=SourceData!A1:C9", "E5", "OriginalPivot");
                PivotTable originalPivot = sourcePivots[originalPivotIndex];

                // Configure fields
                originalPivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                originalPivot.AddFieldToArea(PivotFieldType.Column, "year");
                originalPivot.AddFieldToArea(PivotFieldType.Data, "amount");

                // Refresh and calculate
                originalPivot.PivotCache.Refresh();
                originalPivot.CalculateData();

                // -------------------------------------------------
                // 3. Clone the PivotTable into a new worksheet (by recreating it)
                // -------------------------------------------------
                Worksheet clonedSheet = workbook.Worksheets.Add("ClonedPivotSheet");
                PivotTableCollection clonedPivots = clonedSheet.PivotTables;

                // Recreate a pivot table with the same definition on the new sheet
                int clonedPivotIndex = clonedPivots.Add("=SourceData!A1:C9", "A1", "ClonedPivot");
                PivotTable clonedPivot = clonedPivots[clonedPivotIndex];

                // Apply the same field configuration
                clonedPivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                clonedPivot.AddFieldToArea(PivotFieldType.Column, "year");
                clonedPivot.AddFieldToArea(PivotFieldType.Data, "amount");

                // -------------------------------------------------
                // 4. Modify the data source range of the cloned PivotTable
                // -------------------------------------------------
                // ChangeDataSource expects a string array for the data source range(s)
                clonedPivot.ChangeDataSource(new string[] { "=SourceData!A1:C12" });
                clonedPivot.PivotCache.Refresh();
                clonedPivot.CalculateData();

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Original PivotTable location: Sheet '{sourceSheet.Name}' cell E5");
                Console.WriteLine($"Cloned PivotTable location:   Sheet '{clonedSheet.Name}' cell A1");
                Console.WriteLine($"Cloned PivotTable now uses data source: {clonedPivot.DataSource}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}