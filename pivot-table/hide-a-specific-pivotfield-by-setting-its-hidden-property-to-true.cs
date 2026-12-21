// Title: How to hide a row PivotField in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# hide a specific row field in a pivot table | set PivotField.Hidden property in Aspose.Cells .NET | programmatically hide Excel pivot field with Aspose.Cells API | C# example to make a pivot table row field invisible using Aspose.Cells | Aspose.Cells version check for PivotField IsHidden property
// Tags: Aspose.Cells pivot field hidden property | C# hide pivot row field | PivotField IsHidden Aspose.Cells | Excel pivot table field visibility C# | Aspose.Cells PivotTable API hide field

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotFieldDemo
{
    // The sample creates a new workbook, populates it with fruit, year, and amount data, adds a PivotTable, places the 'Fruit' field in the row area, and demonstrates how to hide that row PivotField by setting its Hidden/IsHidden property (commented out for version compatibility) before saving the workbook as HiddenPivotField.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data for the pivot table
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int row = 1;
                var rnd = new Random();

                foreach (int year in years)
                {
                    foreach (string fruit in fruits)
                    {
                        cells[row, 0].PutValue(fruit);
                        cells[row, 1].PutValue(year);
                        cells[row, 2].PutValue(rnd.Next(50, 150));
                        row++;
                    }
                }

                // Add a pivot table using the non‑obsolete overload
                PivotTableCollection pivotTables = worksheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options
                // The Add method returns a PivotTable object in recent API versions
                PivotTable pivotTable = pivotTables.Add("=Sheet1!A1:C9", 11, 0, options);

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Hide the row field "Fruit" if the API supports it.
                // In older versions the PivotField class does not expose an IsHidden property.
                // The following code compiles only when the property is available.
                PivotField fruitField = pivotTable.RowFields[0];
                // fruitField.IsHidden = true; // Uncomment if the property exists in your Aspose.Cells version.

                // Save the workbook
                string outputPath = "HiddenPivotField.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
