using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Define input and output file names (relative to the executable directory)
            string inputFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input.xlsx");
            string outputFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "UpdatedWorkbook.xlsx");

            // Load an existing workbook if it exists; otherwise create a new one
            Workbook workbook;
            if (File.Exists(inputFile))
            {
                workbook = new Workbook(inputFile);
                Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the input file was not found.");
            }

            // -------------------------------------------------
            // 1. Update built‑in document properties (author, title)
            // -------------------------------------------------
            // The BuiltInDocumentProperties collection uses property names such as "Author" and "Title".
            // If the property does not exist, Aspose.Cells creates it automatically.
            workbook.BuiltInDocumentProperties["Author"].Value = "Jane Doe";
            workbook.BuiltInDocumentProperties["Title"].Value = "Quarterly Sales Report";

            // Optionally write the metadata into the first row so it is visible to the user.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Author: Jane Doe");
            sheet.Cells["B1"].PutValue("Title: Quarterly Sales Report");

            // -------------------------------------------------
            // 2. Freeze the first row
            // -------------------------------------------------
            // Freezing is performed by specifying the cell that will become the top‑left corner of the
            // scrollable area. To keep row 1 visible, we freeze at cell A2 (row index 1, column index 0)
            // with 1 frozen row and 0 frozen columns.
            sheet.FreezePanes(1, 0, 1, 0);
            // Equivalent call using the string overload:
            // sheet.FreezePanes("A2", 1, 0);

            // -------------------------------------------------
            // 3. Save the workbook
            // -------------------------------------------------
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without suppressing them
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}