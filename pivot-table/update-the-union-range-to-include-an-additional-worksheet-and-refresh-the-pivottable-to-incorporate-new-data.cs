// Title: How to extend a UnionRange across worksheets and refresh a PivotTable in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add extra worksheet data to existing UnionRange and update pivot source | Refresh PivotTable after expanding UnionRange in a .NET workbook | Programmatically recreate PivotTable with new UnionRange address using Aspose.Cells | Include data from multiple sheets in a PivotTable source range with Aspose.Cells | Update pivot source range after appending rows in Aspose.Cells C#
// Tags: unionrange source range extension Aspose.Cells | pivot table refresh programmatically C# | pivot source address update Aspose.Cells | multiple worksheets pivot source Aspose.Cells | recreate pivot after unionrange change .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsUnionRangePivotUpdate
{
    // The example creates a workbook, defines a UnionRange for initial data, adds a PivotTable, copies additional rows from a second worksheet into the first, rebuilds the UnionRange to cover the expanded range, recreates and refreshes the PivotTable, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // -------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet (Data sheet)
            // -------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // -------------------------------------------------------------
            // 2. Populate initial data (rows 1‑5) that will be used for the PivotTable
            // -------------------------------------------------------------
            Cells cells = dataSheet.Cells;
            cells["A1"].Value = "Category";
            cells["B1"].Value = "Region";
            cells["C1"].Value = "Amount";

            string[,] initialData = new string[,]
            {
                { "Fruit",   "North", "120" },
                { "Fruit",   "South", "150" },
                { "Veg",     "North", "80"  },
                { "Veg",     "South", "90"  },
                { "Grain",   "North", "200" }
            };

            for (int i = 0; i < initialData.GetLength(0); i++)
            {
                cells[$"A{i + 2}"].Value = initialData[i, 0];
                cells[$"B{i + 2}"].Value = initialData[i, 1];
                cells[$"C{i + 2}"].Value = int.Parse(initialData[i, 2]);
            }

            // -------------------------------------------------------------
            // 3. Create a UnionRange that covers the initial data (A1:C6)
            // -------------------------------------------------------------
            UnionRange unionRange = workbook.Worksheets.CreateUnionRange("A1:C6", dataSheet.Index);
            // (Optional) set a value to prove the range works
            // unionRange.Value = "Initial";

            // -------------------------------------------------------------
            // 4. Add a PivotTable based on the UnionRange
            // -------------------------------------------------------------
            // Note: PivotTables.Add expects a string address. We can use the
            // RefersTo property of the UnionRange which returns the address.
            int pivotIndex = dataSheet.PivotTables.Add(unionRange.RefersTo, "E2", "SalesPivot");
            PivotTable pivot = dataSheet.PivotTables[pivotIndex];

            // Configure the PivotTable: Category -> Row, Region -> Column, Amount -> Data
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Apply a simple style
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // -------------------------------------------------------------
            // 5. Add a second worksheet with additional data
            // -------------------------------------------------------------
            int secondSheetIdx = workbook.Worksheets.Add();
            Worksheet extraSheet = workbook.Worksheets[secondSheetIdx];
            extraSheet.Name = "ExtraData";

            Cells extraCells = extraSheet.Cells;
            extraCells["A1"].Value = "Category";
            extraCells["B1"].Value = "Region";
            extraCells["C1"].Value = "Amount";

            string[,] extraData = new string[,]
            {
                { "Fruit",   "East",  "130" },
                { "Fruit",   "West",  "140" },
                { "Veg",     "East",  "70"  },
                { "Veg",     "West",  "85"  },
                { "Grain",   "East",  "210" }
            };

            for (int i = 0; i < extraData.GetLength(0); i++)
            {
                extraCells[$"A{i + 2}"].Value = extraData[i, 0];
                extraCells[$"B{i + 2}"].Value = extraData[i, 1];
                extraCells[$"C{i + 2}"].Value = int.Parse(extraData[i, 2]);
            }

            // -------------------------------------------------------------
            // 6. Bring the extra data into the original Data sheet
            //    (Append below the existing data)
            // -------------------------------------------------------------
            int startRow = cells.MaxDataRow + 2; // one empty row between blocks
            for (int row = 0; row < extraData.GetLength(0); row++)
            {
                cells[$"A{startRow + row}"].Value = extraData[row, 0];
                cells[$"B{startRow + row}"].Value = extraData[row, 1];
                cells[$"C{startRow + row}"].Value = int.Parse(extraData[row, 2]);
            }

            // -------------------------------------------------------------
            // 7. Update the UnionRange to include the newly added rows
            // -------------------------------------------------------------
            // New address now spans from A1 to C{lastRow}
            int lastRow = cells.MaxDataRow + 1; // +1 because rows are zero‑based internally
            string newAddress = $"A1:C{lastRow}";
            UnionRange updatedUnion = workbook.Worksheets.CreateUnionRange(newAddress, dataSheet.Index);

            // -------------------------------------------------------------
            // 8. Refresh the PivotTable so it reflects the expanded source range
            // -------------------------------------------------------------
            // First, change the source range of the pivot to the updated union.
            // Aspose.Cells does not provide a direct setter for the source range,
            // therefore we recreate the pivot with the new range.
            // Remove the old pivot.
            dataSheet.PivotTables.RemoveAt(pivotIndex);

            // Add a new pivot using the updated union range.
            int newPivotIdx = dataSheet.PivotTables.Add(updatedUnion.RefersTo, "E2", "SalesPivot");
            PivotTable refreshedPivot = dataSheet.PivotTables[newPivotIdx];
            refreshedPivot.AddFieldToArea(PivotFieldType.Row, "Category");
            refreshedPivot.AddFieldToArea(PivotFieldType.Column, "Region");
            refreshedPivot.AddFieldToArea(PivotFieldType.Data, "Amount");
            refreshedPivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Ensure the pivot recalculates its data.
            refreshedPivot.RefreshData();
            refreshedPivot.CalculateData();

            // -------------------------------------------------------------
            // 9. Save the workbook
            // -------------------------------------------------------------
            string outFile = "UnionRangePivotUpdated.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outFile}");
        }
    }
}
