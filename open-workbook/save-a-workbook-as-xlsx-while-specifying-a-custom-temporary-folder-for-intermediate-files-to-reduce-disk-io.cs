// Title: Save an XLSX workbook with Aspose.Cells for .NET while specifying a custom temporary folder to reduce disk I/O
// Common Searches: Aspose.Cells C# save workbook to XLSX using a custom temporary folder | How to set CachedFileFolder in OoxmlSaveOptions for Aspose.Cells | Reduce disk I/O when saving Excel files with Aspose.Cells by configuring a temp directory | Specify a custom cache folder for Aspose.Cells OoxmlSaveOptions in .NET | Create and use a temporary folder for Aspose.Cells intermediate files while saving XLSX
// Tags: OoxmlSaveOptions CachedFileFolder configuration | custom temporary folder for Aspose.Cells | save workbook as XLSX with cache directory | disk I/O optimization Aspose.Cells save options | Aspose.Cells intermediate file caching

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomTempFolderDemo
{
    // The example creates a workbook, fills it with data and formulas, calculates the formulas, and saves it as an XLSX file using OoxmlSaveOptions where the CachedFileFolder property points to a custom temporary directory. This configuration directs Aspose.Cells to store intermediate files in the specified folder, helping to control disk I/O and manage temporary storage during the save operation.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output XLSX file path
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ResultWorkbook.xlsx");

            // Define a custom temporary folder for Aspose.Cells intermediate files
            string customTempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsTemp");

            try
            {
                // Ensure the custom temporary folder exists
                if (!Directory.Exists(customTempFolder))
                {
                    Directory.CreateDirectory(customTempFolder);
                    Console.WriteLine($"Created custom temporary folder: {customTempFolder}");
                }

                // Create a new workbook and add some sample data
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Quantity");
                    cells["C1"].PutValue("Price");

                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue(10);
                    cells["C2"].PutValue(0.5);

                    cells["A3"].PutValue("Banana");
                    cells["B3"].PutValue(20);
                    cells["C3"].PutValue(0.3);

                    // Example formula
                    cells["D1"].PutValue("Total");
                    cells["D2"].Formula = "=B2*C2";
                    cells["D3"].Formula = "=B3*C3";

                    // Calculate formulas before saving
                    workbook.CalculateFormula();

                    // Configure save options with the custom temporary folder
                    OoxmlSaveOptions saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx)
                    {
                        // Folder where Aspose.Cells can cache temporary files
                        CachedFileFolder = customTempFolder,
                        // Ensure the folder is created automatically if missing
                        CreateDirectory = true,
                        // Optional: clear data after saving to free memory
                        ClearData = false
                    };

                    // Save the workbook to the specified path using the configured options
                    workbook.Save(outputPath, saveOptions);
                    Console.WriteLine($"Workbook successfully saved to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Optional cleanup: delete temporary files if you no longer need them
                // Uncomment the following lines if you want to remove the temp folder after saving
                /*
                try
                {
                    if (Directory.Exists(customTempFolder))
                    {
                        Directory.Delete(customTempFolder, true);
                        Console.WriteLine($"Deleted custom temporary folder: {customTempFolder}");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary folder: {cleanupEx.Message}");
                }
                */
            }
        }
    }
}
