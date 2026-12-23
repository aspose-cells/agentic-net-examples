using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ConvertListObjectToTable
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data that will later become a table.
                // -----------------------------------------------------------------
                // Header row
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Category");
                worksheet.Cells["C1"].PutValue("Quantity");
                worksheet.Cells["D1"].PutValue("Price");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "Fruit",   "50", "0.5" },
                    { "Banana", "Fruit",   "30", "0.3" },
                    { "Carrot", "Vegetable","20","0.2" },
                    { "Detergent","Household","10","2.5" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        worksheet.Cells[i + 1, j].PutValue(data[i, j]);
                    }
                }

                // -----------------------------------------------------------------
                // 3. Define the range that contains the data (including header).
                // -----------------------------------------------------------------
                // Rows are zero‑based. The range A1:D5 corresponds to:
                // startRow = 0, startColumn = 0, endRow = 4, endColumn = 3
                int startRow = 0;
                int startColumn = 0;
                int endRow = 4;   // 1 header + 4 data rows
                int endColumn = 3;

                // -----------------------------------------------------------------
                // 4. Convert the defined range into a structured table (ListObject).
                // -----------------------------------------------------------------
                // The Add method creates a ListObject and automatically applies an
                // auto‑filter if hasHeaders is true.
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(startRow, startColumn, endRow, endColumn, true);
                ListObject table = tables[tableIndex];

                // -----------------------------------------------------------------
                // 5. Configure advanced table features.
                // -----------------------------------------------------------------
                // a) Give the table a meaningful display name.
                table.DisplayName = "ProductTable";

                // b) Show a totals row.
                table.ShowTotals = true;

                // c) Set totals calculation for the "Quantity" column (index 2) to SUM.
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum;

                // d) Set totals calculation for the "Price" column (index 3) to AVERAGE.
                table.ListColumns[3].TotalsCalculation = TotalsCalculation.Average;

                // e) Apply a built‑in table style.
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // f) Enable column stripe formatting for better readability.
                table.ShowTableStyleColumnStripes = true;
                table.ShowTableStyleRowStripes = true;

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "ConvertedTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Table '{table.DisplayName}' created with totals row.");
            }
            catch (Exception ex)
            {
                // Any exception is reported directly – no hidden failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}