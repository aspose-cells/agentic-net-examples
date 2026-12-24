using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default contains one worksheet)
            Workbook workbook = new Workbook();

            // Add two more worksheets so we have at least three
            int secondIndex = workbook.Worksheets.Add();
            int thirdIndex = workbook.Worksheets.Add();

            // Optionally give them names for clarity
            workbook.Worksheets[0].Name = "Sheet1";
            workbook.Worksheets[secondIndex].Name = "Sheet2";
            workbook.Worksheets[thirdIndex].Name = "Sheet3";

            // Hide the third worksheet (index 2)
            Worksheet thirdSheet = workbook.Worksheets[thirdIndex];
            thirdSheet.IsVisible = false; // hides the sheet

            // Set the tab bar width.
            // SheetTabBarWidth is expressed in 1/1000 of the window width.
            // Assuming a typical window width of 800 pixels, 200 pixels = 0.25 of the width.
            // Therefore we set the value to 250 (0.25 * 1000).
            workbook.Settings.SheetTabBarWidth = 250;

            // Save the workbook to a file
            string outputPath = "Result.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Third worksheet is hidden and tab bar width set to approx. 200 pixels.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}