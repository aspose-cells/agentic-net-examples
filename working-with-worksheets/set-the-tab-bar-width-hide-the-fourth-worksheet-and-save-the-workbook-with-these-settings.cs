using System;
using Aspose.Cells;

namespace AsposeCellsTabBarAndHideSheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (contains one default worksheet)
            Workbook workbook = new Workbook();

            // Ensure the workbook has at least four worksheets.
            // Add additional worksheets if necessary.
            while (workbook.Worksheets.Count < 4)
            {
                workbook.Worksheets.Add();
            }

            // ------------------------------------------------------------
            // 1. Set the width of the worksheet tab bar.
            // The width is expressed in 1/1000 of the window width.
            // Example: 1500 means the tab bar occupies 1.5 times the window width.
            // ------------------------------------------------------------
            workbook.Settings.SheetTabBarWidth = 1500; // Adjust as needed

            // ------------------------------------------------------------
            // 2. Hide the fourth worksheet (index 3, zero‑based).
            // ------------------------------------------------------------
            Worksheet fourthSheet = workbook.Worksheets[3];
            // The Worksheet class exposes the IsVisible property (bool).
            // Setting it to false hides the sheet from the UI and from the tab bar.
            fourthSheet.IsVisible = false;

            // Optional: give the worksheets identifiable names for verification.
            workbook.Worksheets[0].Name = "Sheet1";
            workbook.Worksheets[1].Name = "Sheet2";
            workbook.Worksheets[2].Name = "Sheet3";
            fourthSheet.Name = "HiddenSheet";

            // ------------------------------------------------------------
            // 3. Save the workbook with the applied settings.
            // ------------------------------------------------------------
            string outputPath = "Result.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Tab bar width set to: {workbook.Settings.SheetTabBarWidth}");
                Console.WriteLine($"Fourth worksheet visibility: {fourthSheet.IsVisible}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}