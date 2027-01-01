using System;
using Aspose.Cells;

namespace HideScrollBarsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "HiddenScrollBars.xlsx";

            try
            {
                // Create a new workbook (default format is XLSX)
                using (Workbook workbook = new Workbook())
                {
                    // Access the workbook settings
                    WorkbookSettings settings = workbook.Settings;

                    // Hide both horizontal and vertical scroll bars
                    settings.IsHScrollBarVisible = false;
                    settings.IsVScrollBarVisible = false;

                    // Optional: add some sample data to demonstrate the workbook is functional
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";
                    sheet.Cells["A1"].PutValue("Scroll bars are hidden");
                    sheet.Cells["A2"].PutValue(DateTime.Now.ToString());

                    // Save the workbook to the specified file
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Both horizontal and vertical scroll bars are hidden in the saved file.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}