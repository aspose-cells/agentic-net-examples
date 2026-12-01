// Title: Generate an Excel worksheet with a calculated FullName column that concatenates FirstName and LastName using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set formula to concatenate two columns in Excel | How to create a calculated column for full name in an Aspose.Cells workbook | C# example of using Aspose.Cells to combine first and last name into one cell | Saving an Excel file with a concatenated FullName column using Aspose.Cells .NET
// Tags: Aspose.Cells formula concatenation | Excel calculated column with Aspose.Cells | FullName column generation Aspose.Cells | Workbook.CalculateFormula method | Save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCalculatedColumnDemo
{
    // Demonstrates creating a workbook, adding FirstName and LastName columns, applying an Excel formula to the FullName column to concatenate the names with a space, calculating all formulas, outputting the results, and saving the file as CalculatedFullNameTable.xlsx using Aspose.Cells for .NET.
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

                // Define headers
                cells[0, 0].PutValue("FirstName");
                cells[0, 1].PutValue("LastName");
                cells[0, 2].PutValue("FullName");

                // Sample data
                string[,] data = new string[,]
                {
                    { "John", "Doe" },
                    { "Jane", "Smith" },
                    { "Michael", "Johnson" },
                    { "Emily", "Brown" }
                };

                // Populate first and last name columns
                int rows = data.GetLength(0);
                for (int i = 0; i < rows; i++)
                {
                    cells[i + 1, 0].PutValue(data[i, 0]); // FirstName
                    cells[i + 1, 1].PutValue(data[i, 1]); // LastName

                    // Set formula for FullName column to concatenate FirstName and LastName with a space
                    // Excel rows are 1‑based, so add 1 to the zero‑based index
                    string formula = $"=A{i + 2}&\" \"&B{i + 2}";
                    cells[i + 1, 2].Formula = formula;
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the concatenated full names to the console
                Console.WriteLine("Full Names:");
                for (int i = 0; i < rows; i++)
                {
                    string fullName = cells[i + 1, 2].StringValue;
                    Console.WriteLine(fullName);
                }

                // Save the workbook to a file
                string outputPath = "CalculatedFullNameTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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
