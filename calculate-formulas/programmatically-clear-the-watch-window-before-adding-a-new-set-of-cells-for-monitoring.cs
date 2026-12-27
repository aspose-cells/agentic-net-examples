using System;
using System.IO;
using Aspose.Cells;

class WatchWindowExample
{
    static void Main()
    {
        try
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Aspose.Cells does not provide a WatchWindow API.
            // Demonstrate accessing specific cells instead.
            Console.WriteLine("A1: " + sheet.Cells["A1"].StringValue);
            Console.WriteLine("B2: " + sheet.Cells["B2"].StringValue);
            Console.WriteLine("C3: " + sheet.Cells["C3"].StringValue);

            // Save the workbook (no modifications made)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}