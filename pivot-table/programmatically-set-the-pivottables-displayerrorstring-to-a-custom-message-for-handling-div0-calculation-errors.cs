// Title: How to set a custom #DIV/0! error message for an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# replace #DIV/0! with custom text in a pivot table | set DisplayErrorString property on Aspose.Cells PivotTable | custom error message for division by zero errors in Aspose.Cells pivot data | Aspose.Cells pivot table error handling example in C# | C# code to show custom string instead of Excel error in PivotTable
// Tags: Aspose.Cells pivot table custom error handling | C# DisplayErrorString property usage | Aspose.Cells replace Excel error text | pivot table error string configuration | Aspose.Cells division by zero error string

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data with a formula that can generate #DIV/0! errors, builds a PivotTable that includes the calculated Ratio column, enables the DisplayErrorString flag, assigns a custom error string "Div/0 error", refreshes and calculates the pivot data, and saves the workbook as PivotErrorStringDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // 1. Populate sample data
            // ------------------------------------------------------------
            // Header row
            cells["A1"].Value = "Category";
            cells["B1"].Value = "Value1";
            cells["C1"].Value = "Value2";
            cells["D1"].Value = "Ratio";

            // Data rows (some rows will cause division by zero)
            string[,] rawData = new string[,]
            {
                { "A", "10", "2" },   // 10/2 = 5
                { "B", "5",  "0" },   // 5/0  -> #DIV/0!
                { "C", "8",  "4" },   // 8/4  = 2
                { "D", "0",  "0" }    // 0/0  -> #DIV/0!
            };

            int rows = rawData.GetLength(0);
            for (int i = 0; i < rows; i++)
            {
                int excelRow = i + 2; // Excel rows start at 1, header is row 1
                cells[excelRow, 0].Value = rawData[i, 0]; // Category
                cells[excelRow, 1].Value = int.Parse(rawData[i, 1]); // Value1
                cells[excelRow, 2].Value = int.Parse(rawData[i, 2]); // Value2
            }

            // Add a formula column that divides Value1 by Value2
            for (int i = 0; i < rows; i++)
            {
                int excelRow = i + 2;
                cells[excelRow, 3].Formula = $"=B{excelRow}/C{excelRow}";
            }

            // ------------------------------------------------------------
            // 2. Create a PivotTable that includes the Ratio column
            // ------------------------------------------------------------
            // The data range includes the header row and all data rows
            string dataRange = $"A1:D{rows + 1}";
            int pivotIndex = sheet.PivotTables.Add(dataRange, "F3", "Pivot1");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields: Category as Row field, Ratio as Data field
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Data, "Ratio");

            // ------------------------------------------------------------
            // 3. Configure custom error handling
            // ------------------------------------------------------------
            // When a cell in the pivot data contains an error (e.g., #DIV/0!),
            // display a custom string instead of the default error text.
            pivot.DisplayErrorString = true;
            pivot.ErrorString = "Div/0 error";

            // Refresh the pivot cache and calculate the data so that the
            // custom error string is applied.
            pivot.RefreshData();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "PivotErrorStringDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
