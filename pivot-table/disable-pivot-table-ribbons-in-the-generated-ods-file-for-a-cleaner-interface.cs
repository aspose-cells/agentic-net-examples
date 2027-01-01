// Title: How to disable the PivotTable wizard ribbon when saving an ODS file with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide pivot table wizard ribbon in ODS export | disable pivot table UI ribbon in generated ODS using Aspose.Cells | remove pivot table wizard from ODS file created with Aspose.Cells .NET | C# Aspose.Cells set EnableWizard false for ODS pivot table | export ODS without pivot table ribbon using Aspose.Cells API
// Tags: disable pivot wizard Aspose.Cells | ODS export without pivot ribbon | Aspose.Cells pivot table UI suppression | C# set EnableWizard false ODS | Aspose.Cells ODS pivot configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample data, adds a PivotTable, sets the PivotTable's EnableWizard property to false to hide the wizard ribbon, and saves the workbook as an ODS file named 'PivotTable_NoRibbon.ods' using Aspose.Cells for .NET.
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

            // Populate sample data for the pivot table
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit" };
            string[] regions = { "North", "South", "North", "South", "East" };
            double[] sales = { 1200, 1500, 800, 950, 1100 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 1, 0].PutValue(categories[i]);   // Column A
                cells[i + 1, 1].PutValue(regions[i]);     // Column B
                cells[i + 1, 2].PutValue(sales[i]);       // Column C
            }

            // Define the source range (including header row) and destination cell for the pivot table
            string sourceRange = "A1:C6"; // 5 data rows + header
            string destinationCell = "E3";

            // Add the pivot table to the worksheet
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "MyPivotTable");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure pivot fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Disable the PivotTable wizard (ribbon) for a cleaner interface
            pivot.EnableWizard = false;

            // Save the workbook as an ODS file
            string outputPath = "PivotTable_NoRibbon.ods";
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"ODS file '{outputPath}' created successfully with PivotTable wizard disabled.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
