// Title: C# Example: Apply ShowInTabularForm to an Aspose.Cells PivotTable and Verify Column Alignment
// Common Searches: how to set a pivot table to tabular layout using ShowInTabularForm in Aspose.Cells C# | C# code to detect merged header cells after applying tabular form to an Aspose.Cells pivot table | example of verifying column alignment of a pivot table created with Aspose.Cells | Aspose.Cells pivot table validation for correct column count in C# | C# program to ensure pivot table columns are not merged when using Aspose.Cells
// Tags: Aspose.Cells pivot table tabular layout | C# verify pivot header merge | Aspose.Cells column alignment check | C# pivot table layout validation | Aspose.Cells create pivot from worksheet range

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableTabularLayoutDemo
{
    // The sample creates a workbook, fills a data sheet with sales records, adds a second sheet for a pivot table, defines the source range, and builds the pivot with Category rows, SubCategory columns, and Sales data. It switches the pivot layout to tabular form via ShowInTabularForm, refreshes and calculates the data, then iterates over the column headers to confirm none are merged and that each data row contains the expected number of columns. Finally, the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample data for the pivot table
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("SubCategory");
                dataSheet.Cells["C1"].PutValue("Sales");

                // Sample data
                string[,] sampleData = new string[,]
                {
                    { "Electronics", "Laptop", "1200" },
                    { "Electronics", "Phone",  "800"  },
                    { "Furniture",   "Chair",  "150"  },
                    { "Furniture",   "Table",  "300"  },
                    { "Electronics", "Laptop", "1300" },
                    { "Furniture",   "Chair",  "200"  }
                };

                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2
                    dataSheet.Cells[row, 0].PutValue(sampleData[i, 0]); // Category
                    dataSheet.Cells[row, 1].PutValue(sampleData[i, 1]); // SubCategory
                    dataSheet.Cells[row, 2].PutValue(Convert.ToDouble(sampleData[i, 2])); // Sales
                }

                // ---------------------------------------------------------------
                // 2. Add a new worksheet that will contain the pivot table
                // ---------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // ---------------------------------------------------------------
                // 3. Create the pivot table
                // ---------------------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = $"=Data!A1:C{sampleData.GetLength(0) + 1}";
                // Add the pivot table at cell A3 of the pivot sheet
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A3", "SalesPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Add fields: Category -> Row, SubCategory -> Column, Sales -> Data
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "SubCategory");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ---------------------------------------------------------------
                // 4. Set the layout to Tabular form
                // ---------------------------------------------------------------
                pivotTable.ShowInTabularForm();

                // Refresh and calculate the pivot data
                // RefreshData() is obsolete but still available; using it here.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // ---------------------------------------------------------------
                // 5. Verify column alignment (Tabular layout)
                // ---------------------------------------------------------------
                // In Tabular layout each column field appears in its own column
                // and column header cells are not merged. We'll check that condition.
                CellArea columnArea = pivotTable.ColumnRange;
                bool alignmentOk = true;

                Console.WriteLine("Column headers after applying ShowInTabularForm():");
                for (int col = columnArea.StartColumn; col <= columnArea.EndColumn; col++)
                {
                    // Header row is the first row of the column area
                    int headerRow = columnArea.StartRow;
                    Cell headerCell = pivotSheet.Cells[headerRow, col];
                    string headerValue = headerCell.StringValue;
                    Console.WriteLine($"  Column {col - columnArea.StartColumn + 1}: \"{headerValue}\"");

                    // Verify the header cell is not merged
                    if (headerCell.IsMerged)
                    {
                        Console.WriteLine($"    [Error] Header cell at ({headerRow},{col}) is merged.");
                        alignmentOk = false;
                    }
                }

                // Additionally, ensure that each data row has the same number of columns
                // as the header range (i.e., no hidden/merged columns)
                int dataStartRow = columnArea.StartRow + 1; // first data row after headers
                int dataEndRow = pivotTable.DataBodyRange.EndRow;
                for (int row = dataStartRow; row <= dataEndRow; row++)
                {
                    int actualColumns = 0;
                    for (int col = columnArea.StartColumn; col <= columnArea.EndColumn; col++)
                    {
                        Cell cell = pivotSheet.Cells[row, col];
                        if (cell.Value != null && !string.IsNullOrEmpty(cell.StringValue))
                            actualColumns++;
                    }

                    // In a proper tabular layout the number of columns should equal the header count
                    int expectedColumns = columnArea.EndColumn - columnArea.StartColumn + 1;
                    if (actualColumns != expectedColumns)
                    {
                        Console.WriteLine($"    [Error] Row {row} has {actualColumns} populated columns, expected {expectedColumns}.");
                        alignmentOk = false;
                    }
                }

                Console.WriteLine(alignmentOk
                    ? "Verification succeeded: PivotTable is in Tabular layout with correct column alignment."
                    : "Verification failed: PivotTable column alignment is not as expected.");

                // ---------------------------------------------------------------
                // 6. Save the workbook
                // ---------------------------------------------------------------
                string outputPath = "PivotTableTabularLayoutDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
