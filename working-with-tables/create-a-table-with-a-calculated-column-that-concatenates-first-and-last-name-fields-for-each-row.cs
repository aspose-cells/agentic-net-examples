using System;
using Aspose.Cells;

namespace AsposeCellsCalculatedColumnDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Header row
                cells["A1"].PutValue("FirstName");
                cells["B1"].PutValue("LastName");
                cells["C1"].PutValue("FullName"); // Calculated column header

                // Sample data
                string[,] data = new string[,]
                {
                    { "John",   "Doe" },
                    { "Jane",   "Smith" },
                    { "Michael","Johnson" },
                    { "Emily",  "Brown" }
                };

                // Populate FirstName and LastName columns
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, ...)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);

                    // Set formula for FullName column: concatenate FirstName, a space, and LastName
                    // Using Excel's CONCATENATE function or the '&' operator
                    cells[$"C{row}"].Formula = $"=A{row} & \" \" & B{row}";
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Optional: display the results in console
                Console.WriteLine("FullName column values after calculation:");
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2;
                    Console.WriteLine(cells[$"C{row}"].StringValue);
                }

                // Save the workbook to a file
                string outputPath = "CalculatedFullNameDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}