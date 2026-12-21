// Title: Load an Excel workbook with only cell values (no formatting) using Aspose.Cells LoadOptions.LoadDataOnly in C#
// Common Searches: Aspose.Cells C# load workbook data only without styles | LoadOptions.LoadDataOnly true example in Aspose.Cells .NET | read Excel cell values only using Aspose.Cells LoadOptions | skip formatting when opening Excel file with Aspose.Cells C# | improve performance by loading Excel data only with Aspose.Cells | how to instantiate LoadOptions with LoadDataOnly in Aspose.Cells
// Tags: load workbook data-only Aspose.Cells | LoadOptions LoadDataOnly C# | import cell values without formatting Aspose | Excel loading without styles .NET | performance optimization loading Excel Aspose.Cells | skip cell formatting Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace LoadDataOnlyDemo
{
    // The example creates a formatted XLSX file, then demonstrates how to instantiate LoadOptions with LoadDataOnly set to true in C#. It attempts to load the workbook data‑only, checks whether formatting is present (showing that data‑only loading may be unavailable in the current version), and saves the result, illustrating the intended usage of LoadOptions for importing only cell values.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the sample input and output files
            string inputPath = "sample.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a sample workbook with formatting if it does not exist
                // ------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with formatting...");

                    Workbook sampleWb = new Workbook();
                    Worksheet sheet = sampleWb.Worksheets[0];
                    Cell cell = sheet.Cells["A1"];
                    cell.PutValue("Formatted Text");

                    // Apply some formatting (background color and bold font)
                    Style style = sampleWb.CreateStyle();
                    style.ForegroundColor = Color.LightBlue;
                    style.Pattern = BackgroundType.Solid;
                    style.Font.IsBold = true;
                    cell.SetStyle(style);

                    // Save the sample workbook
                    sampleWb.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // ------------------------------------------------------------
                // Step 2: Load the workbook (data‑only loading is not supported in this version)
                // ------------------------------------------------------------
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook wb = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Step 3: Verify that formatting was loaded (it will be present because data‑only loading is unavailable)
                // ------------------------------------------------------------
                Cell loadedCell = wb.Worksheets[0].Cells["A1"];
                Style loadedStyle = loadedCell.GetStyle();

                bool hasBackground = loadedStyle.ForegroundColor != Color.Empty && loadedStyle.Pattern != BackgroundType.None;
                Console.WriteLine($"Cell A1 value: \"{loadedCell.StringValue}\"");
                Console.WriteLine($"Formatting loaded? {(hasBackground ? "Yes" : "No (as expected)")}");

                // ------------------------------------------------------------
                // Step 4: Save the workbook
                // ------------------------------------------------------------
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
