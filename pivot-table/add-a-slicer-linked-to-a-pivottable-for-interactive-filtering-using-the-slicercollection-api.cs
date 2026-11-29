// Title: Add a slicer linked to a PivotTable in C# with Aspose.Cells SlicerCollection API
// Common Searches: Aspose.Cells C# add slicer to pivot table example | how to link a slicer to a pivot field using Aspose.Cells for .NET | C# code for creating a slicer for the fruit field in a pivot table | using SlicerCollection.Add to filter pivot data in Aspose.Cells | customize slicer caption and style in an Aspose.Cells workbook
// Tags: add slicer to pivot table Aspose.Cells C# | Aspose.Cells SlicerCollection Add method | link slicer to pivot field C# | customize slicer style Aspose.Cells | save workbook with slicer Aspose.Cells | create pivot table from range Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerLinkedToPivotDemo
{
    // The example creates a workbook, populates it with fruit, year, and amount data, builds a PivotTable on that range, adds a slicer linked to the 'fruit' field using the SlicerCollection API, customizes the slicer's caption and style, and saves the file as SlicerLinkedToPivot.xlsx.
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

                // Populate worksheet with sample data
                // Header row
                cells["A1"].Value = "fruit";
                cells["B1"].Value = "year";
                cells["C1"].Value = "amount";

                // Data rows
                string[] fruits = { "grape", "blueberry", "kiwi", "cherry", "grape", "blueberry", "kiwi", "cherry" };
                int[] years = { 2020, 2020, 2020, 2020, 2021, 2021, 2021, 2021 };
                int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].Value = fruits[i];   // Column A
                    cells[i + 2, 1].Value = years[i];   // Column B
                    cells[i + 2, 2].Value = amounts[i]; // Column C
                }

                // Add a PivotTable based on the data range A1:C9
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C9", "A12", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure the PivotTable fields
                pivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "year");
                pivot.AddFieldToArea(PivotFieldType.Data, "amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh and calculate the PivotTable data
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a slicer linked to the PivotTable for the "fruit" field
                // The overload Add(PivotTable pivotTable, string topLeftCell, string fieldName) is used
                int slicerIndex = sheet.Slicers.Add(pivot, "E2", "fruit");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Optional: customize slicer appearance
                slicer.Caption = "Fruit Slicer";
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;

                // Save the workbook
                string outputPath = "SlicerLinkedToPivot.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
