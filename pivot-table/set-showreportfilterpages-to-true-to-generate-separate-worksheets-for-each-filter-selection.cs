// Title: Using ShowReportFilterPage in Aspose.Cells for .NET (C#) to create a separate worksheet for each pivot table report filter
// Common Searches: Aspose.Cells C# create a new worksheet for each pivot table page field value | ShowReportFilterPage method example for generating separate sheets from pivot filters | How to split a pivot table report filter into multiple Excel worksheets using Aspose.Cells | C# Aspose.Cells generate worksheets per report filter selection in a pivot table | Aspose.Cells .NET pivot table ShowReportFilterPages property usage
// Tags: Aspose.Cells ShowReportFilterPage usage | C# pivot table page field separate worksheets | Aspose.Cells generate worksheets per report filter | Excel pivot filter split into multiple sheets .NET | Aspose.Cells create separate sheets from pivot page field

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowReportFilterPagesDemo
{
    // The sample creates a workbook, adds sample data, builds a pivot table with a Category page (report filter) field, and calls ShowReportFilterPage for each page field value to generate individual worksheets for each filter selection, then saves the file as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                // Columns: Category, SubCategory, Amount
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("SubCategory");
                sheet.Cells["C1"].PutValue("Amount");

                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(120);

                sheet.Cells["A3"].PutValue("Fruit");
                sheet.Cells["B3"].PutValue("Orange");
                sheet.Cells["C3"].PutValue(80);

                sheet.Cells["A4"].PutValue("Fruit");
                sheet.Cells["B4"].PutValue("Banana");
                sheet.Cells["C4"].PutValue(50);

                sheet.Cells["A5"].PutValue("Vegetable");
                sheet.Cells["B5"].PutValue("Carrot");
                sheet.Cells["C5"].PutValue(70);

                sheet.Cells["A6"].PutValue("Vegetable");
                sheet.Cells["B6"].PutValue("Broccoli");
                sheet.Cells["C6"].PutValue(60);

                sheet.Cells["A7"].PutValue("Beverage");
                sheet.Cells["B7"].PutValue("Tea");
                sheet.Cells["C7"].PutValue(30);

                sheet.Cells["A8"].PutValue("Beverage");
                sheet.Cells["B8"].PutValue("Coffee");
                sheet.Cells["C8"].PutValue(90);

                // Define the data range for the pivot table
                string dataRange = "A1:C8";

                // Add a pivot table to the worksheet at position E3
                int pivotIndex = sheet.PivotTables.Add(dataRange, "E3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: SubCategory
                pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");

                // Data field: Sum of Amount
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Page (Report Filter) field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Page, "Category");

                // Refresh and calculate the pivot table data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Generate separate worksheets for each filter selection
                // The ShowReportFilterPage method creates a new worksheet per page field value
                foreach (PivotField pageField in pivotTable.PageFields)
                {
                    pivotTable.ShowReportFilterPage(pageField);
                }

                // Save the workbook with the generated worksheets
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Separate worksheets have been created for each report filter selection.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
