// Title: Create a hyphen‑separated concatenated calculated field in an Aspose.Cells PivotTable (C#)
// Common Searches: Aspose.Cells C# add a calculated field that combines two row fields with a hyphen | How to concatenate Category and SubCategory in a pivot table using Aspose.Cells | PivotTable calculated field string concatenation example with Aspose.Cells for .NET | C# code to add a custom calculated field to an Aspose.Cells pivot table | Using the ampersand operator in an Aspose.Cells pivot calculated field
// Tags: add calculated field to Aspose.Cells pivot table | pivot table string concatenation formula C# | hyphen separator calculated field Aspose.Cells | Aspose.Cells custom pivot field example | Excel ampersand operator in Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, fills it with Category, SubCategory, and Amount data, builds a pivot table, and adds a calculated field named "Category-SubCategory" that concatenates the two text fields with a hyphen using the Excel '&' operator. The pivot is refreshed, calculated, and saved as PivotWithCalculatedField.xlsx.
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
            // 1. Populate source data
            // -------------------------------------------------
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("SubCategory");
            cells["C1"].PutValue("Amount");

            // Sample data rows
            string[,] sourceData = new string[,]
            {
                { "Fruit",      "Apple",      "10" },
                { "Fruit",      "Orange",     "15" },
                { "Vegetable",  "Carrot",     "8"  },
                { "Vegetable",  "Potato",     "12" },
                { "Fruit",      "Banana",     "7"  }
            };

            for (int r = 0; r < sourceData.GetLength(0); r++)
            {
                cells[r + 1, 0].PutValue(sourceData[r, 0]); // Category
                cells[r + 1, 1].PutValue(sourceData[r, 1]); // SubCategory
                cells[r + 1, 2].PutValue(Convert.ToDouble(sourceData[r, 2])); // Amount (numeric)
            }

            // -------------------------------------------------
            // 2. Create a pivot table
            // -------------------------------------------------
            // Define the source range (A1:C6) and the destination top‑left cell (E3)
            int pivotIndex = worksheet.PivotTables.Add("=Sheet1!A1:C6", "E3", "MyPivotTable");
            PivotTable pivot = worksheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // -------------------------------------------------
            // 3. Add a calculated field that concatenates Category and SubCategory
            // -------------------------------------------------
            // Formula syntax for a pivot calculated field uses the field names directly.
            // The ampersand (&) operator concatenates strings in Excel formulas.
            string calcFieldName = "Category-SubCategory";
            string calcFormula = "=Category & \"-\" & SubCategory";

            // The third argument (true) drags the calculated field to the data area automatically.
            pivot.AddCalculatedField(calcFieldName, calcFormula, true);

            // -------------------------------------------------
            // 4. Refresh and calculate the pivot table
            // -------------------------------------------------
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // 5. Save the workbook
            // -------------------------------------------------
            string outputPath = "PivotWithCalculatedField.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected errors are reported to the console.
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
