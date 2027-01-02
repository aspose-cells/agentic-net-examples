using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Paths for input and output workbooks
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a new one with sample data
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate sample numeric data
                ws.Cells["A1"].PutValue(10);
                ws.Cells["A2"].PutValue(20);
                ws.Cells["A3"].PutValue(30);

                // Add formulas that depend on the above data
                ws.Cells["B1"].Formula = "=SUM(A1:A3)";        // Expected 60
                ws.Cells["B2"].Formula = "=AVERAGE(A1:A3)";   // Expected 20

                Console.WriteLine("Created a new workbook with sample data and formulas.");
            }

            // Access the first worksheet (the one we just created or loaded)
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // Modify the data that the formulas depend on
            // -----------------------------------------------------------------
            sheet.Cells["A1"].PutValue(100);
            sheet.Cells["A2"].PutValue(200);
            sheet.Cells["A3"].PutValue(300);
            Console.WriteLine("Modified cells A1, A2, A3 with new values (100, 200, 300).");

            // -----------------------------------------------------------------
            // Recalculate all formulas in the entire workbook
            // -----------------------------------------------------------------
            workbook.CalculateFormula();
            Console.WriteLine("All formulas have been recalculated.");

            // -----------------------------------------------------------------
            // Display the results of the recalculated formulas
            // -----------------------------------------------------------------
            Console.WriteLine($"B1 (SUM)     = {sheet.Cells["B1"].StringValue}");
            Console.WriteLine($"B2 (AVERAGE) = {sheet.Cells["B2"].StringValue}");

            // -----------------------------------------------------------------
            // Save the updated workbook
            // -----------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Ensure any failure is reported; do not hide errors
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}