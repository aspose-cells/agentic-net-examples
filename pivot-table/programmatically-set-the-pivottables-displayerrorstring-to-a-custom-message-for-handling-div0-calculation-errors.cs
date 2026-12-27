using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableErrorStringDemo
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

                // Populate sample data.
                // Columns: Category | Numerator | Denominator
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Numerator";
                cells["C1"].Value = "Denominator";

                // Row 2
                cells["A2"].Value = "A";
                cells["B2"].Value = 100;
                cells["C2"].Value = 10;   // valid

                // Row 3
                cells["A3"].Value = "A";
                cells["B3"].Value = 200;
                cells["C3"].Value = 0;    // division by zero

                // Row 4
                cells["A4"].Value = "B";
                cells["B4"].Value = 150;
                cells["C4"].Value = 15;   // valid

                // Row 5
                cells["A5"].Value = "B";
                cells["B5"].Value = 300;
                cells["C5"].Value = 0;    // division by zero

                // Add a pivot table based on the data range A1:C5
                // Destination top‑left cell is E3
                int pivotIndex = sheet.PivotTables.Add("A1:C5", "E3", "DemoPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Category
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Data fields: Numerator and Denominator (we add them just to have them in the cache)
                pivot.AddFieldToArea(PivotFieldType.Data, "Numerator");
                pivot.AddFieldToArea(PivotFieldType.Data, "Denominator");

                // Add a calculated field that divides Numerator by Denominator
                // The formula syntax follows Excel's A1 style and uses field names
                // Note: field names are case‑insensitive.
                string calcFieldName = "Ratio";
                string calcFormula = "Numerator/Denominator";
                pivot.AddCalculatedField(calcFieldName, calcFormula);

                // Add the calculated field to the data area so it appears in the pivot
                pivot.AddFieldToArea(PivotFieldType.Data, calcFieldName);

                // Enable custom error string display and set the custom message
                pivot.DisplayErrorString = true;
                pivot.ErrorString = "Division error";

                // Refresh the pivot cache and calculate the data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_ErrorString_Output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cells containing division by zero now display the custom error string.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}