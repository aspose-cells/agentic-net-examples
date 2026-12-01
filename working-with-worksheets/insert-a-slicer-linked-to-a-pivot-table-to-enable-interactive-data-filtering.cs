// Title: Add a slicer linked to a pivot table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# example to insert a slicer for a pivot table | How to programmatically create a pivot table slicer with Aspose.Cells | C# code to connect a slicer to a pivot field using Aspose.Cells API | Insert an Excel slicer linked to a pivot table via Aspose.Cells .NET | Automate slicer addition to a pivot table in C# with Aspose.Cells
// Tags: add slicer to pivot table Aspose.Cells | pivot table slicer linking C# | Aspose.Cells create slicer for Excel workbook | programmatic slicer insertion .NET | Excel pivot slicer automation Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

// The example creates a workbook, fills it with sample data, builds a pivot table, adds a slicer for the "Category" field that is automatically linked to the pivot table, and saves the result as PivotWithSlicer.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet for source data
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate sample data
            Cells cells = dataSheet.Cells;
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Product");
            cells["C1"].PutValue("Sales");

            string[,] sampleData = new string[,]
            {
                { "Fruit", "Apple", "120" },
                { "Fruit", "Banana", "80" },
                { "Vegetable", "Carrot", "150" },
                { "Vegetable", "Broccoli", "90" },
                { "Fruit", "Orange", "110" },
                { "Vegetable", "Spinach", "70" }
            };

            for (int i = 0; i < sampleData.GetLength(0); i++)
            {
                cells[i + 2, 0].PutValue(sampleData[i, 0]); // Category
                cells[i + 2, 1].PutValue(sampleData[i, 1]); // Product
                cells[i + 2, 2].PutValue(Convert.ToDouble(sampleData[i, 2])); // Sales
            }

            // Add a new worksheet for the pivot table
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

            // Define the source range for the pivot table (including headers)
            string sourceRange = $"{dataSheet.Name}!A1:C{sampleData.GetLength(0) + 1}";

            // Create the pivot table
            PivotTableCollection pivotTables = pivotSheet.PivotTables;
            int pivotIndex = pivotTables.Add(sourceRange, "A3", "SalesPivot");
            PivotTable pivotTable = pivotTables[pivotIndex];

            // Configure pivot fields
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");
            // Format the data field as currency
            pivotTable.DataFields[0].NumberFormat = "$#,##0";

            // Refresh and calculate the pivot table data
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Add a slicer linked to the pivot table for the "Category" field
            // Place the slicer at cell E3 (row index 2, column index 4) and give it a name
            int slicerIndex = pivotSheet.Slicers.Add(pivotTable, 2, 4, "CategorySlicer");
            Slicer slicer = pivotSheet.Slicers[slicerIndex];

            // Ensure the slicer is connected to the pivot table (usually automatic)
            slicer.AddPivotConnection(pivotTable);

            // Save the workbook
            string outputPath = "PivotWithSlicer.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
