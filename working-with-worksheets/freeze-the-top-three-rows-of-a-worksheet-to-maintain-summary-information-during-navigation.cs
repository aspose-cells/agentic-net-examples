using System;
using Aspose.Cells;

namespace FreezeTopRowsDemo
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

                // Populate some sample data in the first few rows
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue("Header 1");
                cells["B1"].PutValue("Header 2");
                cells["C1"].PutValue("Header 3");
                cells["A2"].PutValue("Row 2 - Col A");
                cells["B2"].PutValue("Row 2 - Col B");
                cells["C2"].PutValue("Row 2 - Col C");
                cells["A3"].PutValue("Row 3 - Col A");
                cells["B3"].PutValue("Row 3 - Col B");
                cells["C3"].PutValue("Row 3 - Col C");
                cells["A4"].PutValue("Row 4 - Col A");
                cells["B4"].PutValue("Row 4 - Col B");
                cells["C4"].PutValue("Row 4 - Col C");

                // Freeze the top three rows.
                // The split occurs at row index 3 (fourth row) and column index 0 (first column).
                // This freezes rows 0,1,2 (the first three rows) and no columns.
                worksheet.FreezePanes(3, 0, 3, 0);
                // Alternative using cell name:
                // worksheet.FreezePanes("A4", 3, 0);

                // Save the workbook to a file
                string outputPath = "FrozenTopRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The top three rows are frozen. Open the file in Excel to verify.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}