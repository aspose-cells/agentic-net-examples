using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesColumnDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data for the pivot table
                dataSheet.Cells["A1"].PutValue("Region");
                dataSheet.Cells["B1"].PutValue("Product");
                dataSheet.Cells["C1"].PutValue("Quarter");
                dataSheet.Cells["D1"].PutValue("Sales");

                string[,] sampleData = new string[,]
                {
                    { "North", "Widget", "Q1", "1200" },
                    { "North", "Widget", "Q2", "1500" },
                    { "North", "Gadget", "Q1", "800" },
                    { "South", "Widget", "Q1", "900" },
                    { "South", "Gadget", "Q2", "1100" },
                    { "East",  "Widget", "Q2", "1300" },
                    { "East",  "Gadget", "Q1", "700" },
                    { "West",  "Widget", "Q1", "1000" },
                    { "West",  "Gadget", "Q2", "950" }
                };

                int startRow = 2; // Data starts from row 2 (zero‑based index)
                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    dataSheet.Cells[startRow + i, 0].PutValue(sampleData[i, 0]); // Region
                    dataSheet.Cells[startRow + i, 1].PutValue(sampleData[i, 1]); // Product
                    dataSheet.Cells[startRow + i, 2].PutValue(sampleData[i, 2]); // Quarter
                    dataSheet.Cells[startRow + i, 3].PutValue(double.Parse(sampleData[i, 3])); // Sales
                }

                // Define the source range for the pivot table (including headers)
                string sourceRange = $"A1:D{startRow + sampleData.GetLength(0) - 1}";

                // Add a new worksheet for the pivot table
                int pivotSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[pivotSheetIndex];
                pivotSheet.Name = "Pivot";

                // Create pivot table using the non‑obsolete overload (returns a PivotTable object)
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions(); // default options
                PivotTable pivotTable = pivotTables.Add(sourceRange, 2, 0, options); // top‑left corner at A3 (row 2, column 0)

                // NOTE: The ShowValuesColumn property is not available in the current Aspose.Cells version.
                // If using a newer version where this property exists, uncomment the line below:
                // pivotTable.ShowValuesColumn = true;

                // Configure fields: Region and Product as row fields, Quarter as column field, Sales as data field
                int regionField = pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                int productField = pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                int quarterField = pivotTable.AddFieldToArea(PivotFieldType.Column, "Quarter");
                int salesField = pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set a custom name for the data field
                pivotTable.DataFields[salesField].DisplayName = "Total Sales";

                // Save the workbook to a file
                string outputPath = "ShowValuesColumnDemo.xlsx";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));

                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}