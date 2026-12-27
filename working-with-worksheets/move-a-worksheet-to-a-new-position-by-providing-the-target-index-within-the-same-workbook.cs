using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook with a default sheet
            Workbook workbook = new Workbook();

            // Add additional worksheets
            Worksheet sheet1 = workbook.Worksheets[0]; // default sheet
            sheet1.Name = "OriginalSheet";

            Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
            Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");
            Worksheet sheetToMove = workbook.Worksheets.Add("MovedSheet");

            // Populate each sheet with a simple identifier so we can see the result after moving
            sheet1.Cells["A1"].PutValue("This is OriginalSheet");
            sheet2.Cells["A1"].PutValue("This is SecondSheet");
            sheet3.Cells["A1"].PutValue("This is ThirdSheet");
            sheetToMove.Cells["A1"].PutValue("This is MovedSheet");

            // Display the order of worksheets before moving
            Console.WriteLine("Worksheet order before MoveTo:");
            PrintWorksheetOrder(workbook);

            // Move the "MovedSheet" to index 1 (second position, zero‑based)
            // Valid index range: 0 to workbook.Worksheets.Count‑1
            sheetToMove.MoveTo(1);

            // Display the order after moving
            Console.WriteLine("\nWorksheet order after MoveTo:");
            PrintWorksheetOrder(workbook);

            // Save the workbook to verify the change in a file
            string outputPath = "MovedWorksheetDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    // Helper method to print worksheet names and their indices
    private static void PrintWorksheetOrder(Workbook wb)
    {
        for (int i = 0; i < wb.Worksheets.Count; i++)
        {
            Console.WriteLine($"Index {i}: {wb.Worksheets[i].Name}");
        }
    }
}