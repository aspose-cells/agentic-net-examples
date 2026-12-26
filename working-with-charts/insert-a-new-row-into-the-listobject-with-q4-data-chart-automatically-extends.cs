using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Charts;

namespace InsertRowIntoListObject
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data for Q1‑Q3
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Q1");
                cells["C1"].PutValue("Q2");
                cells["D1"].PutValue("Q3");

                // Data rows
                string[] products = { "Apple", "Banana", "Cherry" };
                int[,] sales = {
                    { 120, 150, 130 },
                    { 80,  95,  100 },
                    { 200, 210, 190 }
                };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Excel rows are 1‑based; row 2 is first data row
                    cells[row, 0].PutValue(products[i]);          // Product name
                    cells[row, 1].PutValue(sales[i, 0]);          // Q1
                    cells[row, 2].PutValue(sales[i, 1]);          // Q2
                    cells[row, 3].PutValue(sales[i, 2]);          // Q3
                }

                // -----------------------------------------------------------------
                // 3. Convert the range into a ListObject (table)
                // -----------------------------------------------------------------
                // Table covers A1:D4 (header + 3 data rows)
                int tableIndex = sheet.ListObjects.Add(0, 0, 3, 3, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "SalesTable";
                table.ShowTotals = true;
                // Add a total row that sums each quarter column
                table.ListColumns[1].TotalsCalculation = TotalsCalculation.Sum; // Q1
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Q2
                table.ListColumns[3].TotalsCalculation = TotalsCalculation.Sum; // Q3

                // -----------------------------------------------------------------
                // 4. Add a chart that uses the table as its data source
                // -----------------------------------------------------------------
                int chartIdx = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIdx];
                // Use structured table references – the chart will automatically
                // expand when the table grows.
                chart.NSeries.Add($"{table.DisplayName}[Q1]", true);
                chart.NSeries.Add($"{table.DisplayName}[Q2]", true);
                chart.NSeries.Add($"{table.DisplayName}[Q3]", true);
                chart.NSeries.CategoryData = $"{table.DisplayName}[Product]";
                chart.Title.Text = "Quarterly Sales";
                chart.ShowLegend = true;

                // -----------------------------------------------------------------
                // 5. Insert a new row with Q4 data into the ListObject
                // -----------------------------------------------------------------
                // First, resize the table to add one more data row.
                // New total rows = existing rows + 1 (keep header and totals row)
                int currentDataRows = table.EndRow - table.StartRow; // excludes header
                int newDataRows = currentDataRows + 1; // add one row
                int totalRows = newDataRows + 1; // +1 for header row
                // Resize keeps existing data (keepData = true)
                table.Resize(table.StartRow, table.StartColumn, totalRows, table.EndColumn - table.StartColumn + 1, true);

                // Determine the index of the newly added data row (zero‑based inside the table)
                int newRowInsideTable = newDataRows - 1; // because header is row 0
                // Populate Q4 data for the new product
                string newProduct = "Date";
                int q1 = 110;
                int q2 = 120;
                int q3 = 115;
                int q4 = 130; // Q4 value we want to add

                // Put values into the cells of the new row
                table.PutCellValue(newRowInsideTable, 0, newProduct); // Product column
                table.PutCellValue(newRowInsideTable, 1, q1);         // Q1
                table.PutCellValue(newRowInsideTable, 2, q2);         // Q2
                table.PutCellValue(newRowInsideTable, 3, q3);         // Q3
                // Add the Q4 column to the table (extend the table structure)
                // First, add a new column header for Q4
                cells[0, 4].PutValue("Q4");
                // Resize the table again to include the new column
                table.Resize(table.StartRow, table.StartColumn,
                             table.EndRow - table.StartRow + 1,
                             table.EndColumn - table.StartColumn + 2, // +1 column
                             true);
                // Now put the Q4 value for the new row
                table.PutCellValue(newRowInsideTable, 4, q4);

                // Update totals calculation for the new Q4 column
                table.ListColumns[4].TotalsCalculation = TotalsCalculation.Sum;

                // Add Q4 series to the chart (it will automatically pick up the new column)
                chart.NSeries.Add($"{table.DisplayName}[Q4]", true);

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "SalesWithQ4.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}