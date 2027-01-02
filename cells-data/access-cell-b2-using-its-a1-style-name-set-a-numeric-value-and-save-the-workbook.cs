using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (contains a default worksheet)
            Workbook workbook = new Workbook();

            // Get the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Access cell B2 using its A1 style name and set a numeric value
            Cell cellB2 = worksheet.Cells["B2"];
            cellB2.PutValue(12345); // example numeric value

            // Define the output file path
            string outputFile = "Output.xlsx";

            // Save the workbook in XLSX format
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}