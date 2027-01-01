using System;
using Aspose.Cells;

namespace FreezeFirstHeaderColumnDemo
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

                // Add sample header data in the first row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Department");
                worksheet.Cells["D1"].PutValue("Salary");

                // Add some sample rows
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("John");
                worksheet.Cells["C2"].PutValue("HR");
                worksheet.Cells["D2"].PutValue(50000);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Alice");
                worksheet.Cells["C3"].PutValue("IT");
                worksheet.Cells["D3"].PutValue(65000);

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Bob");
                worksheet.Cells["C4"].PutValue("Finance");
                worksheet.Cells["D4"].PutValue(58000);

                // Freeze the first header column (column A)
                // Freeze at cell B1: column index 1 (zero‑based), row index 0.
                // No rows are frozen, only the first column.
                worksheet.FreezePanes(0, 1, 0, 1);
                // Alternatively you could use the string overload:
                // worksheet.FreezePanes("B1", 0, 1);

                // Save the workbook to a file
                string outputPath = "FreezeFirstHeaderColumnDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook created and saved successfully to '{outputPath}'.");
                Console.WriteLine("The first column is frozen. Scroll horizontally to verify.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}