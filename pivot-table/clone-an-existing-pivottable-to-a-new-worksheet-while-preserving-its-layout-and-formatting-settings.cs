// Title: Clone an existing PivotTable to a new worksheet while preserving layout and formatting with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy PivotTable to another worksheet preserving style | duplicate a PivotTable programmatically using Aspose.Cells .NET | clone PivotTable layout and formatting in C# Aspose.Cells example | preserve PivotTable field arrangement when cloning sheet with Aspose.Cells | Aspose.Cells keep PreserveCellFormattingOnUpdate after pivot duplication
// Tags: Aspose.Cells PivotTableCollection.Add usage | copy PivotTable field layout Aspose.Cells | preserve cell formatting on pivot refresh Aspose.Cells | duplicate PivotTable style Aspose.Cells | save workbook as XLSX Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClonePivotTableDemo
{
    // The example creates a workbook, fills it with sample data, and builds an original PivotTable with row, column, and data fields. It applies a built‑in style and enables PreserveCellFormattingOnUpdate. A new worksheet is added, a second PivotTable is created using the same source range, and the field layout, style, and formatting settings are copied from the original. Both pivots are refreshed and calculated, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and fill it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                Cells cells = sourceSheet.Cells;

                // Header
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int row = 1;
                Random rnd = new Random();
                foreach (int year in years)
                {
                    foreach (string fruit in fruits)
                    {
                        cells[row, 0].PutValue(fruit);
                        cells[row, 1].PutValue(year);
                        cells[row, 2].PutValue(rnd.Next(50, 150));
                        row++;
                    }
                }

                // ------------------------------------------------------------
                // 2. Create the original PivotTable on the source sheet
                // ------------------------------------------------------------
                PivotTableCollection pivots = sourceSheet.PivotTables;
                string sourceRange = "=Sheet1!A1:C9"; // same range used for both pivots
                int pivotIndex = pivots.Add(sourceRange, "E3", "OriginalPivot");
                PivotTable originalPivot = pivots[pivotIndex];

                // Add fields to the pivot table
                originalPivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                originalPivot.AddFieldToArea(PivotFieldType.Column, "Year");
                originalPivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a built‑in style and preserve formatting on refresh
                originalPivot.PivotTableStyleName = "PivotStyleLight16";
                originalPivot.PreserveCellFormattingOnUpdate = true;

                // Refresh and calculate the original pivot
                originalPivot.RefreshData();   // correct method
                originalPivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Clone the PivotTable to a new worksheet
                // ------------------------------------------------------------
                Worksheet cloneSheet = workbook.Worksheets.Add("ClonedPivotSheet");

                // Add a new pivot table on the clone sheet using the same source range
                int clonedIndex = cloneSheet.PivotTables.Add(sourceRange, "A3", "ClonedPivot");
                PivotTable clonedPivot = cloneSheet.PivotTables[clonedIndex];

                // Copy field layout from the original pivot
                foreach (PivotField field in originalPivot.RowFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Row, field.Name);
                foreach (PivotField field in originalPivot.ColumnFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Column, field.Name);
                foreach (PivotField field in originalPivot.DataFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Data, field.Name);
                foreach (PivotField field in originalPivot.PageFields)
                    clonedPivot.AddFieldToArea(PivotFieldType.Page, field.Name);

                // Copy style and formatting settings
                clonedPivot.PivotTableStyleName = originalPivot.PivotTableStyleName;
                clonedPivot.PreserveCellFormattingOnUpdate = originalPivot.PreserveCellFormattingOnUpdate;

                // Refresh and calculate the cloned pivot
                clonedPivot.RefreshData();
                clonedPivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "ClonedPivotTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while cloning the PivotTable:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
