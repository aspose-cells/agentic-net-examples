using System;
using Aspose.Cells;

namespace EnableGridlinesAndHeadingsPrint
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the output file will be saved
            const string outputFile = "PrintGridlinesAndHeadings.pdf";

            try
            {
                // 1. Create a new workbook (empty Excel file)
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // 3. Populate some sample data so the printed page is not empty
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                for (int i = 2; i <= 10; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 5);
                    sheet.Cells[$"C{i}"].PutValue(i * 1.25);
                }

                // 4. Enable printing of gridlines and headings
                //    - PrintGridlines prints the cell borders as they appear on screen.
                //    - PrintHeadings prints the row numbers and column letters.
                sheet.PageSetup.PrintGridlines = true;
                sheet.PageSetup.PrintHeadings = true;

                // Optional: set a print area to limit the printed range (here we print the whole used range)
                // sheet.PageSetup.PrintArea = sheet.Cells.MaxDisplayRange.RefersTo;

                // 5. Save the workbook to PDF (PDF preserves the print layout)
                workbook.Save(outputFile, SaveFormat.Pdf);

                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
                Console.WriteLine("Both gridlines and headings will appear when the PDF is printed.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors – do not hide failures
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}