// Title: How to add a calculated column with structured references to an Excel table and auto‑expand its range using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add calculated column using structured reference formula | Resize ListObject after inserting new rows with Aspose.Cells | Set totals row sum for columns in Aspose.Cells Excel table | Apply =[Quantity]*[Price] formula to a table column in Aspose.Cells | Automatically update table range when adding rows in Aspose.Cells .NET | Create Excel table with totals row and calculated column using Aspose.Cells
// Tags: structured reference ListObject formula Aspose.Cells | auto‑expand table range after row insertion Aspose.Cells | totals row sum calculation for ListObject Aspose.Cells | calculated column formula =[Quantity]*[Price] Aspose.Cells | C# resize ListObject to include additional rows Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

// The example creates a workbook, defines a ListObject named SalesData, adds a calculated 'Total' column using the structured reference formula =[Quantity]*[Price], enables a totals row with sum calculations for Quantity and Total, appends extra rows, resizes the table to include the new rows, recalculates formulas, and saves the file as StructuredReferenceDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // -------------------------------------------------
            // 1. Populate header and initial data
            // -------------------------------------------------
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");

            // Sample data rows
            object[,] data = {
                { "Apple",  10, 1.5 },
                { "Banana", 5,  0.8 },
                { "Cherry", 20, 2.0 }
            };

            for (int r = 0; r < data.GetLength(0); r++)
            {
                cells[r + 1, 0].PutValue(data[r, 0]);                     // Product
                cells[r + 1, 1].PutValue(Convert.ToInt32(data[r, 1]));   // Quantity
                cells[r + 1, 2].PutValue(Convert.ToDouble(data[r, 2])); // Price
            }

            // -------------------------------------------------
            // 2. Convert the range into a ListObject (Excel Table)
            // -------------------------------------------------
            int firstRow = 0;               // zero‑based index
            int firstColumn = 0;
            int lastRow = data.GetLength(0); // includes header row
            int lastColumn = 2;

            // Add the table and obtain the ListObject instance
            ListObjectCollection tables = worksheet.ListObjects;
            int tableIndex = tables.Add(firstRow, firstColumn, lastRow, lastColumn, true);
            ListObject table = tables[tableIndex];

            table.DisplayName = "SalesData";
            table.ShowTotals = true; // Enable the totals row

            // Set totals calculation for Quantity and Price columns
            table.ListColumns[1].TotalsCalculation = TotalsCalculation.Sum; // Quantity
            table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Price

            // -------------------------------------------------
            // 3. Add a calculated column using a structured reference
            // -------------------------------------------------
            // Add header for the new column
            cells[0, 3].PutValue("Total");

            // Expand the table to include the new column
            table.Resize(table.StartRow, table.StartColumn, table.EndRow, table.EndColumn + 1, true);

            // Apply a column‑wide formula that uses structured references.
            // Within a table, a formula like =[Quantity]*[Price] automatically
            // refers to the current row's Quantity and Price cells.
            table.ListColumns[3].Formula = "=[Quantity]*[Price]";

            // Also sum the Total column in the totals row
            table.ListColumns[3].TotalsCalculation = TotalsCalculation.Sum;

            // -------------------------------------------------
            // 4. Demonstrate automatic range adjustment by adding rows
            // -------------------------------------------------
            int additionalRows = 2;
            for (int i = 0; i < additionalRows; i++)
            {
                int rowIdx = lastRow + i + 1; // +1 because rows are zero‑based and header occupies row 0
                cells[rowIdx, 0].PutValue($"NewItem{i + 1}");
                cells[rowIdx, 1].PutValue(7 + i);          // Quantity
                cells[rowIdx, 2].PutValue(1.2 + i);        // Price
            }

            // Resize the table to include the newly added rows
            table.Resize(table.StartRow, table.StartColumn, lastRow + additionalRows, table.EndColumn, true);

            // Recalculate all formulas so that the new rows get their Total values
            workbook.CalculateFormula();

            // -------------------------------------------------
            // 5. Output verification information
            // -------------------------------------------------
            Console.WriteLine($"Table range: {table.DataRange.RefersTo}");

            // Totals row is placed immediately after the data range
            int totalsRowIndex = table.EndRow + 1;

            Console.WriteLine($"Sum of Quantity column (totals row): {cells[totalsRowIndex, 1].StringValue}");
            Console.WriteLine($"Sum of Total column (totals row): {cells[totalsRowIndex, 3].StringValue}");

            // -------------------------------------------------
            // 6. Save the workbook
            // -------------------------------------------------
            string outputPath = "StructuredReferenceDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
