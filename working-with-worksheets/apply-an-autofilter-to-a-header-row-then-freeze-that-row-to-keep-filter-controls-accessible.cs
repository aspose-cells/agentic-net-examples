using System;
using Aspose.Cells;

namespace AutoFilterAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data with a header row (row 1)
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                string[,] data = new string[,]
                {
                    { "Laptop", "Electronics", "5", "1200" },
                    { "Shirt", "Clothing", "20", "35" },
                    { "Phone", "Electronics", "10", "800" },
                    { "Book", "Stationery", "50", "12" },
                    { "Monitor", "Electronics", "7", "250" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based index)
                    sheet.Cells[row, 0].PutValue(data[i, 0]); // Product
                    sheet.Cells[row, 1].PutValue(data[i, 1]); // Category
                    sheet.Cells[row, 2].PutValue(int.Parse(data[i, 2])); // Quantity
                    sheet.Cells[row, 3].PutValue(double.Parse(data[i, 3])); // Price
                }

                // 3. Apply an AutoFilter to the header row covering all populated columns
                sheet.AutoFilter.Range = "A1:D6";

                // 4. Freeze the header row so filter dropdowns stay visible while scrolling
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // Freeze the first row (row index 1) and no columns
                sheet.FreezePanes(1, 0, 1, 0);

                // 5. Save the workbook to disk
                string outputPath = "AutoFilterAndFreezeDemo.xlsx";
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