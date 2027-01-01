using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Add sample data to illustrate repeated column headers
            worksheet.Cells["A1"].PutValue("Header A");
            worksheet.Cells["B1"].PutValue("Header B");
            worksheet.Cells["C1"].PutValue("Data");

            for (int row = 2; row <= 30; row++)
            {
                worksheet.Cells[$"A{row}"].PutValue($"A{row - 1}");
                worksheet.Cells[$"B{row}"].PutValue($"B{row - 1}");
                worksheet.Cells[$"C{row}"].PutValue(row * 10);
            }

            // Set the print title columns to A and B (repeated on each printed page)
            worksheet.PageSetup.PrintTitleColumns = "A:B";

            // (Optional) Set print title rows if you also want repeated row headers
            // worksheet.PageSetup.PrintTitleRows = "1:1";

            // Save the workbook
            string outputFile = "PrintTitleColumnsDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}