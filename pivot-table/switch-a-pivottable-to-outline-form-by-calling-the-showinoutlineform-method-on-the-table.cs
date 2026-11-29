// Title: Convert a PivotTable to Outline form using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table layout to outline view | ShowInOutlineForm method example for PivotTable in .NET | How to display a pivot table in outline form with Aspose.Cells | Create and refresh a pivot table then apply outline layout using Aspose.Cells | Saving a pivot table with outline layout to XLSX in C#
// Tags: Aspose.Cells pivot table outline layout | ShowInOutlineForm API C# | PivotTable layout conversion to outline Aspose | Refresh and calculate pivot data Aspose.Cells | Export pivot table to XLSX using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook with sample data, adds a PivotTable, assigns Date, Product, and Sales fields, switches the PivotTable to Outline form via ShowInOutlineForm, refreshes and calculates the data, and saves the result as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add sample data to the first sheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Header row
            dataSheet.Cells["A1"].PutValue("Date");
            dataSheet.Cells["B1"].PutValue("Product");
            dataSheet.Cells["C1"].PutValue("Sales");

            // Sample rows
            dataSheet.Cells["A2"].PutValue(new DateTime(2023, 1, 1));
            dataSheet.Cells["B2"].PutValue("Apple");
            dataSheet.Cells["C2"].PutValue(1000);

            dataSheet.Cells["A3"].PutValue(new DateTime(2023, 1, 2));
            dataSheet.Cells["B3"].PutValue("Banana");
            dataSheet.Cells["C3"].PutValue(2000);

            dataSheet.Cells["A4"].PutValue(new DateTime(2023, 1, 3));
            dataSheet.Cells["B4"].PutValue("Apple");
            dataSheet.Cells["C4"].PutValue(1500);

            // -----------------------------------------------------------------
            // 2. Add a new worksheet that will host the PivotTable.
            // -----------------------------------------------------------------
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

            // -----------------------------------------------------------------
            // 3. Create the PivotTable.
            //    The source range is the data we just filled (A1:C4).
            //    The table will be placed starting at cell A3 on the pivot sheet.
            // -----------------------------------------------------------------
            int pivotIndex = pivotSheet.PivotTables.Add(
                "=Data!A1:C4",   // source range (note the sheet name)
                "A3",            // top‑left corner of the PivotTable
                "PivotTable1");  // name of the PivotTable

            PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

            // -----------------------------------------------------------------
            // 4. Add fields to the appropriate areas.
            // -----------------------------------------------------------------
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Date");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // -----------------------------------------------------------------
            // 5. Switch the PivotTable layout to Outline form.
            // -----------------------------------------------------------------
            pivotTable.ShowInOutlineForm();

            // -----------------------------------------------------------------
            // 6. Refresh the data source and calculate the PivotTable values.
            // -----------------------------------------------------------------
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // -----------------------------------------------------------------
            // 7. Save the workbook to disk.
            // -----------------------------------------------------------------
            string outputFile = Path.Combine(Environment.CurrentDirectory, "PivotTableOutlineForm.xlsx");
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to: {outputFile}");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
