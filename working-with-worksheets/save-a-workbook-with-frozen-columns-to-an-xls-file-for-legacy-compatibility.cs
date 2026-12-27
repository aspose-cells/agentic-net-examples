using System;
using Aspose.Cells;

namespace FreezeColumnsToXls
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file name
            const string outputFile = "FrozenColumnsWorkbook.xls";

            try
            {
                // Create a new workbook (you could also load an existing file here)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");
                for (int i = 2; i <= 20; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue(i - 1);
                    sheet.Cells[$"B{i}"].PutValue($"Item {i - 1}");
                    sheet.Cells[$"C{i}"].PutValue((i - 1) * 10);
                }

                // Freeze the first column (column A) so it stays visible while scrolling horizontally
                // Freeze at cell B1 (row 0, column 1) with 0 frozen rows and 1 frozen column
                sheet.FreezePanes("B1", 0, 1);

                // Prepare XlsSaveOptions for legacy XLS format
                XlsSaveOptions saveOptions = new XlsSaveOptions();

                // Save the workbook as an XLS file using the specified options
                workbook.Save(outputFile, saveOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}