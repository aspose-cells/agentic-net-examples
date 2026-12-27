using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotExample
{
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

                // -------------------------------------------------
                // 1. Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] sampleData = new string[,]
                {
                    { "Electronics", "Laptop",   "1200" },
                    { "Electronics", "Phone",    "800"  },
                    { "Furniture",   "Chair",    "150"  },
                    { "Furniture",   "Table",    "300"  },
                    { "Electronics", "Tablet",   "600"  },
                    { "Furniture",   "Sofa",     "700"  }
                };

                for (int row = 0; row < sampleData.GetLength(0); row++)
                {
                    for (int col = 0; col < sampleData.GetLength(1); col++)
                    {
                        cells[row + 2, col].PutValue(sampleData[row, col]);
                    }
                }

                // -------------------------------------------------
                // 2. Create a PivotTable based on the data range
                // -------------------------------------------------
                PivotTableCollection pivotTables = worksheet.PivotTables;

                // Use the newer overload with options; it returns the created PivotTable directly
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };
                // Destination cell E2 corresponds to row index 1, column index 4 (zero‑based)
                PivotTable pivot = pivotTables.Add("=Sheet1!A1:C7", 1, 4, options);

                // -------------------------------------------------
                // 3. Add fields to the PivotTable
                // -------------------------------------------------
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -------------------------------------------------
                // 4. Add a custom data field that shows % of total
                // -------------------------------------------------
                // The third argument indicates whether the calculated field should be added to the data area automatically.
                pivot.AddCalculatedField("Sales % of Total", "Sales/GrandTotal", true);
                // Ensure the calculated field is placed in the data area
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales % of Total");

                // -------------------------------------------------
                // 5. Refresh and calculate the PivotTable
                // -------------------------------------------------
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotWithPercentOfTotal.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}