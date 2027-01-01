using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClonePivotTableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with sample data and a pivot table.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                Cells cells = sourceSheet.Cells;

                // Populate sample data (A1:C9)
                string[,] data = new string[,]
                {
                    { "fruit", "year", "amount" },
                    { "grape", "2020", "50" },
                    { "blueberry", "2020", "60" },
                    { "kiwi", "2020", "70" },
                    { "cherry", "2020", "80" },
                    { "grape", "2021", "90" },
                    { "blueberry", "2021", "100" },
                    { "kiwi", "2021", "110" },
                    { "cherry", "2021", "120" }
                };

                for (int r = 0; r < data.GetLength(0); r++)
                {
                    for (int c = 0; c < data.GetLength(1); c++)
                    {
                        cells[r, c].PutValue(data[r, c]);
                    }
                }

                // Define the source range (no leading '=' required for the new API)
                string sourceRange = "Sheet1!A1:C9";

                // Add a pivot table on the same sheet (starting at A12)
                PivotTableCollection pivots = sourceSheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options
                PivotTable originalPivot = pivots.Add(sourceRange, 11, 0, options); // A12 => row 11, column 0
                originalPivot.Name = "OriginalPivot";

                // Configure the pivot table
                originalPivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                originalPivot.AddFieldToArea(PivotFieldType.Column, "year");
                originalPivot.AddFieldToArea(PivotFieldType.Data, "amount");

                // Apply a built‑in style
                originalPivot.PivotTableStyleName = "PivotStyleLight16";

                // Preserve formatting when the pivot is refreshed
                originalPivot.PreserveCellFormattingOnUpdate = true;

                // Refresh data so the pivot is fully built
                originalPivot.PivotCache.Refresh();
                originalPivot.CalculateData();

                // -----------------------------------------------------------------
                // 2. Clone the pivot table to a new worksheet.
                // -----------------------------------------------------------------
                // Create a new worksheet that will receive the cloned pivot.
                Worksheet destSheet = workbook.Worksheets.Add("ClonedPivotSheet");

                // Add a new pivot table on the destination sheet using the same source range.
                PivotTable clonedPivot = destSheet.PivotTables.Add(sourceRange, 0, 0, new PivotTableCreateOptions());
                clonedPivot.Name = "ClonedPivot";

                // Copy style and formatting settings.
                clonedPivot.PivotTableStyleName = originalPivot.PivotTableStyleName;
                clonedPivot.PreserveCellFormattingOnUpdate = originalPivot.PreserveCellFormattingOnUpdate;

                // Copy field layout (row, column, data, page).
                foreach (PivotField field in originalPivot.RowFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Row, field.Name);
                foreach (PivotField field in originalPivot.ColumnFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Column, field.Name);
                foreach (PivotField field in originalPivot.DataFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Data, field.Name);
                foreach (PivotField field in originalPivot.PageFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Page, field.Name);

                // Refresh the cloned pivot.
                clonedPivot.PivotCache.Refresh();
                clonedPivot.CalculateData();

                // Verify that the cloned pivot retains the same style.
                Console.WriteLine("Cloned pivot style: " + clonedPivot.PivotTableStyleName);
                Console.WriteLine("Preserve formatting flag: " + clonedPivot.PreserveCellFormattingOnUpdate);

                // -----------------------------------------------------------------
                // 3. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "ClonedPivotTable.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}