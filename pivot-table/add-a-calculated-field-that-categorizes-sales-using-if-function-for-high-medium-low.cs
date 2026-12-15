// Title: Create a calculated field in an Aspose.Cells pivot table to classify sales as High, Medium, or Low using IF in C#
// Common Searches: how to add an IF calculated field to a pivot table with Aspose.Cells in C# | Aspose.Cells C# pivot table categorize sales into high medium low | using AddCalculatedField method to classify sales thresholds in Aspose.Cells | C# example for pivot table calculated field based on sales values | refresh pivot table after adding calculated field in Aspose.Cells
// Tags: Aspose.Cells calculated field API | C# pivot table IF formula | sales threshold classification Aspose.Cells | refresh pivot data Aspose.Cells | Excel IF formula in Aspose.Cells pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsCalculatedFieldDemo
{
    // The sample creates a workbook with Region and Sales data, builds a pivot table, and adds a calculated field named 'Category' that uses an IF formula to label each sale as High, Medium, or Low based on defined thresholds. After refreshing and calculating the pivot, the workbook is saved as PivotWithCategory.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet (source data)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // ---------------------------------------------------------------
                // 2. Populate sample data: Region | Sales
                // ---------------------------------------------------------------
                Cells cells = dataSheet.Cells;
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Sales");

                // Sample rows
                string[] regions = { "North", "South", "East", "West", "North", "South", "East", "West" };
                double[] sales =   { 1200, 800, 450, 300, 1500, 600, 200, 950 };

                for (int i = 0; i < regions.Length; i++)
                {
                    cells[i + 2, 0].PutValue(regions[i]);   // Column A (Region)
                    cells[i + 2, 1].PutValue(sales[i]);    // Column B (Sales)
                }

                // ---------------------------------------------------------------
                // 3. Add a new worksheet that will host the pivot table
                // ---------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // Define the source range for the pivot table (including headers)
                string sourceRange = $"='Data'!A1:B{regions.Length + 1}";

                // Add the pivot table at cell A1 of the pivot sheet
                PivotTableCollection pivots = pivotSheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, "A1", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // ---------------------------------------------------------------
                // 4. Configure the pivot table layout
                // ---------------------------------------------------------------
                // Add Region as a row field
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");

                // Add Sales as a data field (default aggregation is Sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ---------------------------------------------------------------
                // 5. Add a calculated field that categorizes sales:
                //    High   : Sales > 1000
                //    Medium : 500 < Sales <= 1000
                //    Low    : Sales <= 500
                // ---------------------------------------------------------------
                // The IF formula must be written exactly as Excel expects.
                // Note: In a pivot calculated field the field name is used directly
                // without brackets.
                string calcFieldName = "Category";
                string calcFormula = "=IF(Sales>1000,\"High\",IF(Sales>500,\"Medium\",\"Low\"))";

                // Add the calculated field and drag it to the data area immediately
                pivot.AddCalculatedField(calcFieldName, calcFormula, true);

                // ---------------------------------------------------------------
                // 6. Refresh and calculate the pivot table so that the new field is evaluated
                // ---------------------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // ---------------------------------------------------------------
                // 7. Save the workbook
                // ---------------------------------------------------------------
                string outputPath = "PivotWithCategory.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table contains a calculated field 'Category' that classifies sales as High, Medium, or Low.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no hidden failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
