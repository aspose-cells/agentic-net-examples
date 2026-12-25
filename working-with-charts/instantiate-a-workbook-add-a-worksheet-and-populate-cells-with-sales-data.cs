using System;
using Aspose.Cells;

namespace SalesDataWorkbook
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Add a new worksheet named "Sales"
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet sheet = workbook.Worksheets[sheetIndex];
                sheet.Name = "Sales";

                // Get the cells collection of the worksheet
                Cells cells = sheet.Cells;

                // Populate header row
                cells["A1"].PutValue("Date");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Region");
                cells["D1"].PutValue("Units Sold");
                cells["E1"].PutValue("Unit Price");
                cells["F1"].PutValue("Total Sales");

                // Sample sales data
                var salesData = new[]
                {
                    new { Date = new DateTime(2023, 1, 5), Product = "Laptop",   Region = "North",  Units = 5,  Price = 1200.00 },
                    new { Date = new DateTime(2023, 1, 12),Product = "Tablet",   Region = "South",  Units = 12, Price = 350.00 },
                    new { Date = new DateTime(2023, 1, 20),Product = "Smartphone",Region = "East",   Units = 20, Price = 800.00 },
                    new { Date = new DateTime(2023, 1, 28),Product = "Monitor",  Region = "West",   Units = 7,  Price = 250.00 }
                };

                // Fill data rows starting from row 2 (index 1)
                int startRow = 1;
                for (int i = 0; i < salesData.Length; i++)
                {
                    int row = startRow + i;
                    cells[row, 0].PutValue(salesData[i].Date);
                    cells[row, 1].PutValue(salesData[i].Product);
                    cells[row, 2].PutValue(salesData[i].Region);
                    cells[row, 3].PutValue(salesData[i].Units);
                    cells[row, 4].PutValue(salesData[i].Price);
                    // Set formula for Total Sales = Units Sold * Unit Price
                    cells[row, 5].Formula = $"=D{row + 1}*E{row + 1}";
                }

                // Add a total row after the data
                int totalRow = startRow + salesData.Length;
                cells[totalRow, 4].PutValue("Grand Total:");
                cells[totalRow, 5].Formula = $"=SUM(F{startRow + 1}:F{totalRow})";

                // Calculate all formulas
                workbook.CalculateFormula();

                // Auto-fit columns for better readability
                sheet.AutoFitColumns();

                // Save the workbook to a file
                string outputPath = "SalesData.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook created and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}