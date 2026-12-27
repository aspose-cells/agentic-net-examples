using System;
using Aspose.Cells;

namespace PrintAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty Excel file)
                Workbook workbook = new Workbook();

                // Access the first (active) worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Optionally add some sample data within the print area
                worksheet.Cells["A1"].PutValue("Header");
                worksheet.Cells["B2"].PutValue(123);
                worksheet.Cells["C3"].PutValue(DateTime.Now);
                worksheet.Cells["G30"].PutValue("End of Print Area");

                // Set the custom print area to cover cells A1:G30
                // The PrintArea property expects a string in A1 notation
                worksheet.PageSetup.PrintArea = "A1:G30";

                // Save the workbook to a file
                string outputPath = "PrintAreaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Custom print area set to A1:G30 on the active worksheet.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while setting the print area:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}