using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsShowTabsAndScrollbars
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Demonstrates how to make all worksheet tabs visible,
        /// ensure worksheets are visible, and save the workbook.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to an existing Excel file to modify.
        /// If omitted, a new workbook will be created.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file names
                string inputPath = args.Length > 0 ? args[0] : string.Empty;
                string outputPath = "ResultWorkbook.xlsx";

                Workbook workbook;

                if (!string.IsNullOrWhiteSpace(inputPath) && File.Exists(inputPath))
                {
                    // Load the existing workbook
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with a default worksheet
                    Console.WriteLine("No valid input file supplied – creating a new workbook.");
                    workbook = new Workbook();
                }

                // -----------------------------------------------------------------
                // 1. Make sure every worksheet tab is visible.
                //    The Workbook.Settings.ShowTabs property controls the visibility
                //    of the sheet tab bar. Setting it to true displays the tabs.
                // -----------------------------------------------------------------
                workbook.Settings.ShowTabs = true;

                // -----------------------------------------------------------------
                // 2. Ensure all worksheets themselves are visible (in case any were hidden)
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.IsVisible = true;
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook.
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
                Console.WriteLine("You can now open the file with Excel to see the tabs.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}