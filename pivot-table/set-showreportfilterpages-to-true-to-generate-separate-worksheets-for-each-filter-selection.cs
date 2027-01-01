// Title: Create separate worksheets for each pivot table filter using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example to create a worksheet for each pivot table filter value | How to use ShowReportFilterPage in Aspose.Cells to generate filter pages | Aspose.Cells pivot table report filter pages C# code sample | Generate separate Excel sheets for each pivot filter with Aspose.Cells .NET | Aspose.Cells ShowReportFilterPages true equivalent code in C#
// Tags: Aspose.Cells pivot table report filter pages | ShowReportFilterPage method C# | generate separate worksheets per pivot filter | pivot table page field worksheets Aspose.Cells | export pivot filter pages to XLSX using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, adds sample data, builds a pivot table with a Category page field, and then calls ShowReportFilterPage for each page field to produce individual worksheets for every filter selection, finally saving the file as ReportFilterPages.xlsx.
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

            // Populate sample data for the pivot table
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Product");
            cells["C1"].PutValue("Sales");

            // Data rows
            string[,] data = new string[,]
            {
                { "Fruit", "Apple", "120" },
                { "Fruit", "Banana", "80" },
                { "Fruit", "Orange", "150" },
                { "Vegetable", "Carrot", "70" },
                { "Vegetable", "Broccoli", "60" },
                { "Vegetable", "Spinach", "90" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                cells[i + 2, 0].PutValue(data[i, 0]); // Category
                cells[i + 2, 1].PutValue(data[i, 1]); // Product
                cells[i + 2, 2].PutValue(int.Parse(data[i, 2])); // Sales
            }

            // Add a pivot table covering the data range
            // Source range: A1:C7 (including header and data)
            // Destination top-left cell: E3
            int pivotIndex = worksheet.PivotTables.Add("A1:C7", "E3", "PivotTable1");
            PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

            // Configure the pivot table:
            // - Category as a Report Filter (Page field)
            // - Product as a Row field
            // - Sales as a Data field (sum)
            pivotTable.AddFieldToArea(PivotFieldType.Page, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Refresh and calculate the pivot table data
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Generate separate worksheets for each filter selection
            // This mimics setting "ShowReportFilterPages" to true.
            foreach (PivotField pageField in pivotTable.PageFields)
            {
                pivotTable.ShowReportFilterPage(pageField);
            }

            // Save the resulting workbook
            string outputPath = "ReportFilterPages.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
