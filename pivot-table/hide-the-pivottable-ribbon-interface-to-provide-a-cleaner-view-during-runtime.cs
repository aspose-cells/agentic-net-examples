// Title: Hide PivotTable wizard ribbon at runtime using Aspose.Cells for .NET (C#)
// Common Searches: aspnet cells hide pivot table wizard ribbon c# | disable pivot table UI in Aspose.Cells workbook at runtime | remove pivot table wizard from generated Excel file using Aspose.Cells .NET | how to turn off pivot table ribbon in Excel output with Aspose.Cells | Aspose.Cells C# hide pivot table wizard for cleaner UI
// Tags: Aspose.Cells EnableWizard property | pivot ribbon suppression Aspose.Cells | runtime pivot UI conceal C# | Excel XLSX pivot UI disable | Aspose.Cells pivot table UI customization

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotTableRibbon
{
    // The example creates a workbook, adds sample data, builds a PivotTable, disables the PivotTable wizard ribbon by setting EnableWizard to false, refreshes and calculates the pivot, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Year");
                sheet.Cells["C1"].PutValue("Amount");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(2020);
                sheet.Cells["C2"].PutValue(150);

                sheet.Cells["A3"].PutValue("Apple");
                sheet.Cells["B3"].PutValue(2021);
                sheet.Cells["C3"].PutValue(200);

                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(2020);
                sheet.Cells["C4"].PutValue(120);

                sheet.Cells["A5"].PutValue("Banana");
                sheet.Cells["B5"].PutValue(2021);
                sheet.Cells["C5"].PutValue(180);

                // Add a pivot table to the worksheet
                // Source range: A1:C5, Destination top‑left cell: E3, Pivot table name: "SalesPivot"
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Hide the PivotTable wizard (ribbon) to give a cleaner UI during runtime
                pivot.EnableWizard = false;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to disk
                string outputPath = "PivotTable_HideRibbon.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. PivotTable wizard is hidden.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
