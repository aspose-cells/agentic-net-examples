using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableTotalsMedian
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                string outputPath = "TableWithMedianTotal.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Laptop", "North", "1200" },
                    { "Phone",  "South", "800"  },
                    { "Tablet", "East",  "600"  },
                    { "Laptop", "West",  "1500" },
                    { "Phone",  "North", "950"  },
                    { "Tablet", "South", "700"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 1, 0].PutValue(data[i, 0]); // Product
                    cells[i + 1, 1].PutValue(data[i, 1]); // Region
                    cells[i + 1, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales as numeric
                }

                // Define the range that will become the table (including header)
                int totalRows = data.GetLength(0) + 1; // header + data rows
                int totalColumns = 3;
                string tableRange = $"A1:C{totalRows}";

                // Add a table (ListObject) to the worksheet.
                int tableIndex = sheet.ListObjects.Add(0, 0, totalRows, totalColumns, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Enable the totals row (Show Totals)
                table.ShowTotals = true;

                // Locate the "Sales" column within the table
                ListColumn salesColumn = null;
                foreach (ListColumn col in table.ListColumns)
                {
                    if (col.Name.Equals("Sales", StringComparison.OrdinalIgnoreCase))
                    {
                        salesColumn = col;
                        break;
                    }
                }

                if (salesColumn == null)
                {
                    Console.WriteLine("Sales column not found in the table.");
                    return;
                }

                // Determine the totals row index (zero‑based)
                int totalsRow = totalRows; // after header + data rows

                // Column index for "Sales" (C column)
                int salesColumnIndex = 2;

                // Build the column range for the data (excluding header and totals rows)
                string salesColumnLetter = CellsHelper.ColumnIndexToName(salesColumnIndex);
                string dataRange = $"{salesColumnLetter}2:{salesColumnLetter}{totalRows}";

                // Set the median formula in the totals row for the Sales column
                cells[totalsRow, salesColumnIndex].Formula = $"MEDIAN({dataRange})";

                // Set a label "Median" in the first column's totals cell
                cells[totalsRow, 0].PutValue("Median");

                // Ensure the output directory exists (if a directory is specified)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}