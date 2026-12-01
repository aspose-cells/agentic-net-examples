// Title: How to create a sales‑by‑region pivot table with rows, columns, and summed values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add pivot table with Region as row field and Product as column field | C# generate pivot table that sums the Sales column using Aspose.Cells | Programmatically set data field to sum values in an Aspose.Cells pivot table | Apply auto‑format Table6 and PivotTableStyleMedium9 to a pivot table with Aspose.Cells | Load an existing workbook or create sample data before building a pivot table in Aspose.Cells
// Tags: Aspose.Cells pivot table row field Region | Aspose.Cells pivot table column field Product | Aspose.Cells pivot table data field sum Sales | Aspose.Cells auto‑format Table6 pivot style | Aspose.Cells workbook load or sample creation for pivot

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExample
{
    // The example loads an existing Excel file or creates a sample workbook, determines the used data range, adds a pivot table named "SalesByRegion" at cell A10, assigns "Region" to the row area, "Product" to the column area, and configures the "Sales" field as a summed data field. It then enables auto‑formatting with Table6, applies the Medium9 style, refreshes and calculates the pivot data, and saves the result to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "SalesData.xlsx";
            string outputPath = "SalesByRegionPivot.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the used range for the pivot source
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;
                string sourceRange = $"=Sheet1!A1:{CellIndexToName(maxRow, maxCol)}";

                // Add a pivot table starting at cell A10
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, "A10", "SalesByRegion");
                PivotTable pivot = pivots[pivotIndex];

                // Configure the pivot fields
                // Row: Region
                // Column: Product (optional – you can comment this line if you only need rows)
                // Data: Sales (summed)
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set auto‑formatting and a style
                pivot.IsAutoFormat = true;
                pivot.AutoFormatType = PivotTableAutoFormatType.Table6;
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the result
                workbook.Save(outputPath);
                Console.WriteLine($"Pivot table created and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header
            c["A1"].PutValue("Region");
            c["B1"].PutValue("Product");
            c["C1"].PutValue("Sales");

            // Sample rows
            string[,] data = new string[,]
            {
                { "North", "Widget", "1200" },
                { "South", "Widget", "850" },
                { "East",  "Gadget", "430" },
                { "West",  "Gadget", "670" },
                { "North", "Gadget", "910" },
                { "South", "Widget", "770" },
                { "East",  "Widget", "560" },
                { "West",  "Widget", "640" },
                { "North", "Widget", "300" },
                { "South", "Gadget", "410" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                c[i + 1, 0].PutValue(data[i, 0]); // Region
                c[i + 1, 1].PutValue(data[i, 1]); // Product
                c[i + 1, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales as numeric
            }

            // Save the sample file for reference (optional)
            string samplePath = "SampleSalesData.xlsx";
            wb.Save(samplePath);
            Console.WriteLine($"Sample workbook created and saved to \"{samplePath}\".");

            return wb;
        }

        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell name (e.g., 0,0 => "A1").
        /// </summary>
        private static string CellIndexToName(int rowIndex, int columnIndex)
        {
            // Convert column index to letters
            string columnName = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar(65 + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Row index is zero‑based; Excel rows start at 1
            int rowNumber = rowIndex + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}
