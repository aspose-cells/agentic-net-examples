// Title: Assign a specific cell range as the data source for a newly created pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells set pivot table source range programmatically C# | C# create pivot table with custom data source range Aspose.Cells | How to use the DataSource property for a pivot table in Aspose.Cells .NET | Define a CellArea as the pivot table source in Aspose.Cells C# example | Refresh and calculate a pivot table after changing its data source with Aspose.Cells
// Tags: Aspose.Cells pivot table data source assignment | C# set pivot table source range Aspose.Cells | Aspose.Cells DataSource property usage | Create pivot table with custom range Aspose.Cells | Refresh pivot table after data source change Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The example creates a workbook, populates it with sales data, defines the source range A1:D9, adds a pivot table at F3, explicitly assigns the DataSource property to the defined range, configures row, column, and data fields, refreshes and calculates the pivot, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "PivotTableWithCustomDataSource.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SalesData";

                // 2. Populate the worksheet with sample data
                // Header row
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quarter");
                sheet.Cells["D1"].PutValue("Sales");

                // Sample rows
                string[,] data = new string[,]
                {
                    { "North", "Apple",  "Q1", "1200" },
                    { "North", "Apple",  "Q2", "1500" },
                    { "North", "Banana", "Q1", "800"  },
                    { "South", "Apple",  "Q1", "900"  },
                    { "South", "Banana", "Q2", "1100" },
                    { "East",  "Apple",  "Q3", "1300" },
                    { "East",  "Banana", "Q3", "700"  },
                    { "West",  "Apple",  "Q4", "1600" },
                    { "West",  "Banana", "Q4", "950"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        // Rows start at index 1 because row 0 holds the header
                        sheet.Cells[i + 1, j].PutValue(data[i, j]);
                    }
                }

                // 3. Define the source range that will be used for the pivot table.
                // Using a string representation (e.g., "A1:D9") and also a CellArea object.
                string sourceRangeString = "A1:D9";
                CellArea sourceArea = CellArea.CreateCellArea("A1", "D9"); // same range as above

                // 4. Add a new pivot table to the worksheet.
                // Destination cell where the pivot table will be placed.
                string destinationCell = "F3";

                // The Add method returns the index of the newly created pivot table.
                int pivotIndex = sheet.PivotTables.Add(sourceRangeString, destinationCell, "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 5. Explicitly assign the data source using the DataSource property.
                // DataSource expects an array of strings, each string being a range reference.
                // This step demonstrates assigning the data source after creation.
                pivotTable.DataSource = new string[] { $"{sheet.Name}!{sourceRangeString}" };

                // 6. Configure the pivot table fields.
                // Add Region as a row field, Product as a column field, and Sales as a data field.
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set a custom name for the data field.
                pivotTable.DataFields[0].DisplayName = "Total Sales";

                // 7. Refresh and calculate the pivot table to ensure data is populated.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 8. Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
