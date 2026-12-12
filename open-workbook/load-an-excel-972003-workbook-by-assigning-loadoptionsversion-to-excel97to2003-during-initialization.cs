// Title: How to load an Excel 97‑2003 (.xls) workbook and read cells in C# using Aspose.Cells
// Common Searches: C# code to open a .xls file with Aspose.Cells and read cell A1 | Aspose.Cells load Excel 97-2003 workbook from temporary file in .NET | Reading values from an Excel 97‑2003 workbook using Aspose.Cells C# example | How to create, load, and delete a temporary .xls file with Aspose.Cells | Auto-detect Excel format when loading .xls with Aspose.Cells in C#
// Tags: load .xls workbook Aspose.Cells C# | read cell value Aspose.Cells .xls | create temporary .xls XlsSaveOptions | auto-detect Excel format Aspose.Cells | delete temporary file after workbook load | access worksheet cells Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace LoadExcel97to2003Demo
{
    // The example creates a temporary Excel 97‑2003 file using XlsSaveOptions, saves it to the system temp folder, loads the .xls workbook with Aspose.Cells' Workbook constructor (auto‑detecting the format), reads the value of cell A1 from the first worksheet, and finally removes the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Step 1: Create a temporary Excel 97‑2003 workbook for demonstration.
            // -----------------------------------------------------------------
            string tempFilePath = Path.Combine(Path.GetTempPath(), "DemoWorkbook.xls");
            try
            {
                CreateSampleXls(tempFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample XLS: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 2: Verify the temporary file exists before loading.
            // -----------------------------------------------------------------
            if (!File.Exists(tempFilePath))
            {
                Console.WriteLine("Temporary file not found.");
                return;
            }

            // -----------------------------------------------------------------
            // Step 3: Load the workbook (format is auto‑detected for .xls files).
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(tempFilePath);
                Console.WriteLine("Workbook loaded successfully as Excel 97‑2003 format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 4: Verify that the content is accessible.
            // -----------------------------------------------------------------
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                string cellA1 = sheet.Cells["A1"].StringValue;
                Console.WriteLine($"Cell A1 contains: \"{cellA1}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error accessing worksheet data: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Clean up the temporary file.
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(tempFilePath))
                {
                    File.Delete(tempFilePath);
                    Console.WriteLine("Temporary file deleted.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Could not delete temporary file: {ex.Message}");
            }
        }

        /// <param name="filePath">Full path where the .xls file will be saved.</param>
        private static void CreateSampleXls(string filePath)
        {
            // Create a new workbook (default format is Xlsx).
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleSheet";

            // Populate a few cells.
            ws.Cells["A1"].PutValue("Hello Excel 97‑2003");
            ws.Cells["B2"].PutValue(12345);

            // Save using XlsSaveOptions to force XLS output.
            XlsSaveOptions saveOptions = new XlsSaveOptions();
            wb.Save(filePath, saveOptions);

            Console.WriteLine($"Sample XLS file created at: {filePath}");
        }
    }
}
