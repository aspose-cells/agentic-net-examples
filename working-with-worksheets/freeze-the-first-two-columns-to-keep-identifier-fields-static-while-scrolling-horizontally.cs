using System;
using Aspose.Cells;

namespace FreezeFirstTwoColumnsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate sample data (identifiers in first two columns)
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Code");
                cells["C1"].PutValue("Name");
                cells["D1"].PutValue("Quantity");
                cells["E1"].PutValue("Price");

                for (int i = 2; i <= 20; i++)
                {
                    cells[$"A{i}"].PutValue(i - 1);                     // ID
                    cells[$"B{i}"].PutValue($"C{i - 1:D3}");           // Code
                    cells[$"C{i}"].PutValue($"Item {i - 1}");          // Name
                    cells[$"D{i}"].PutValue((i - 1) * 10);             // Quantity
                    cells[$"E{i}"].PutValue((i - 1) * 1.5);            // Price
                }

                // Freeze the first two columns (A and B) so they stay visible while scrolling horizontally.
                // Freeze at cell C1 (column index 2) with 0 frozen rows and 2 frozen columns.
                worksheet.FreezePanes("C1", 0, 2);
                // Alternatively, using the integer overload:
                // worksheet.FreezePanes(0, 2, 0, 2);

                // Save the workbook to a file
                string outputPath = "FreezeFirstTwoColumns.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The first two columns are frozen. Open the file to verify.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}