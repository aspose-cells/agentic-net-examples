// Title: Create a manual total row with SUM aggregation for a ListObject table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to add a total row with a SUM formula to a ListObject table using Aspose.Cells C# | Aspose.Cells .NET calculate column total in an Excel table programmatically | C# example for inserting a manual total row in an Excel worksheet with Aspose.Cells | using Aspose.Cells to sum values in a column of a table and display the total row | generate Excel file with product sales and total units sold using Aspose.Cells C#
// Tags: Aspose.Cells ListObject total row | C# SUM formula Aspose.Cells | Excel table aggregation Aspose.Cells | manual total row Excel C# | calculate column sum Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for TableStyleType

// The example creates a new workbook, writes product and units‑sold data, converts the range into a ListObject table, applies a built‑in style, adds a manual total row below the data, sets a SUM formula for the Units Sold column, recalculates formulas, and saves the result as TotalUnitsSold.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Sample data: Product and Units Sold
            string[,] data = new string[,]
            {
                { "Product", "Units Sold" },
                { "Apple", "120" },
                { "Banana", "85" },
                { "Cherry", "60" },
                { "Date", "45" }
            };

            // Populate the worksheet with the sample data
            int rows = data.GetLength(0);
            int cols = data.GetLength(1);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    sheet.Cells[r, c].PutValue(data[r, c]);
                }
            }

            // Define the range that will become a table (ListObject)
            int firstRow = 0;
            int firstColumn = 0;
            int lastRow = rows - 1;
            int lastColumn = cols - 1;

            // Add a ListObject (table) to the worksheet
            int listIndex = sheet.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
            ListObject table = sheet.ListObjects[listIndex];

            // Apply a built‑in table style
            table.TableStyleType = TableStyleType.TableStyleMedium9;

            // Add a manual total row below the table
            int totalRowIndex = rows; // one row after the data
            sheet.Cells[totalRowIndex, 0].PutValue("Total Units Sold");
            // Sum formula for the "Units Sold" column (B column, 1‑based index)
            sheet.Cells[totalRowIndex, 1].Formula = $"=SUM(B2:B{rows})";

            // Recalculate formulas to compute the total
            workbook.CalculateFormula();

            // Save the workbook
            string outputPath = "TotalUnitsSold.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
