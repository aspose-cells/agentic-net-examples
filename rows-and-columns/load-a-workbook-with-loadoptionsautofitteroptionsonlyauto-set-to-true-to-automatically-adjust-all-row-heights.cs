// Title: Automatically adjust row heights on workbook load using LoadOptions.AutoFitterOptions.OnlyAuto in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load workbook with OnlyAuto option to auto‑fit rows while preserving manual heights | How to set LoadOptions.AutoFitterOptions.OnlyAuto = true for automatic row height adjustment in .NET | Example of using LoadOptions.AutoFitterOptions OnlyAuto to auto‑fit rows when opening an XLSX file with Aspose.Cells
// Tags: LoadOptions.AutoFitterOptions OnlyAuto | auto‑fit rows on workbook load | adjust Excel row heights Aspose.Cells | preserve manual row height Aspose.Cells | C# load Excel with automatic row height

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsDemo
{
    // The sample creates an XLSX workbook with wrapped text, configures LoadOptions.AutoFitterOptions.OnlyAuto = true, loads the workbook using these options, prints each row's height after auto‑fitting, and saves the workbook with the adjusted row heights while leaving manually sized rows unchanged.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary source file and the result file
            string sourcePath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWorkbook.xlsx");
            string resultPath = Path.Combine(Directory.GetCurrentDirectory(), "AutoFittedWorkbook.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with content that requires row height adjustment
                // ------------------------------------------------------------
                CreateSampleWorkbook(sourcePath);
                Console.WriteLine($"Sample workbook created at: {sourcePath}");

                // Ensure the source file exists before loading
                if (!File.Exists(sourcePath))
                    throw new FileNotFoundException("The source workbook was not found.", sourcePath);

                // ------------------------------------------------------------
                // 2. Configure LoadOptions with AutoFitterOptions.OnlyAuto = true
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    AutoFitterOptions = new AutoFitterOptions
                    {
                        OnlyAuto = true   // Adjust only rows that are not manually sized
                    }
                };

                // ------------------------------------------------------------
                // 3. Load the workbook using the configured LoadOptions
                // ------------------------------------------------------------
                Workbook loadedWorkbook = new Workbook(sourcePath, loadOptions);
                Worksheet ws = loadedWorkbook.Worksheets[0];

                // ------------------------------------------------------------
                // 4. Display row heights after auto‑fit to verify the effect
                // ------------------------------------------------------------
                Console.WriteLine("\nRow heights after loading with OnlyAuto = true:");
                for (int row = 0; row <= ws.Cells.MaxDataRow; row++)
                {
                    double height = ws.Cells.GetRowHeight(row);
                    Console.WriteLine($"Row {row + 1}: Height = {height}");
                }

                // ------------------------------------------------------------
                // 5. Save the auto‑fitted workbook
                // ------------------------------------------------------------
                loadedWorkbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nAuto‑fitted workbook saved at: {resultPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate cells with data that will cause varying row heights
                ws.Cells["A1"].PutValue("Short text");
                ws.Cells["A2"].PutValue("This is a longer piece of text that should wrap onto multiple lines when the column width is limited.");
                ws.Cells["A3"].PutValue("Another line\nwith explicit line break\nto increase height.");

                // Enable text wrapping for the column to force row height changes
                Style style = wb.CreateStyle();
                style.IsTextWrapped = true;
                StyleFlag flag = new StyleFlag { WrapText = true };
                ws.Cells.Columns[0].ApplyStyle(style, flag);
                ws.Cells.SetColumnWidth(0, 20); // Set a modest column width to trigger wrapping

                // Save the workbook to the specified path
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
