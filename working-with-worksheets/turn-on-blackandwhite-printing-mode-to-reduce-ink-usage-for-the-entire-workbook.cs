using System;
using System.IO;
using Aspose.Cells;

namespace BlackAndWhitePrintingDemo
{
    class Program
    {
        /// <summary>
        /// Turns on black‑and‑white printing mode for every worksheet in a workbook.
        /// Usage:
        ///   dotnet run [inputFilePath] [outputFilePath]
        /// If no input file is supplied, a new workbook with sample data is created.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : string.Empty;
            string outputPath = args.Length > 1 ? args[1] : "Workbook_BlackAndWhite.xlsx";

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrWhiteSpace(inputPath) && File.Exists(inputPath))
                {
                    // Load existing workbook
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with some sample data
                    Console.WriteLine("No valid input file supplied. Creating a new workbook with sample data.");
                    workbook = new Workbook();

                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Populate a few cells so the saved file is not empty
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(20);
                }

                // Enable black‑and‑white printing for every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        // Use reflection to set PrintBlackAndWhite if the property exists in the current Aspose.Cells version
                        var prop = sheet.PageSetup.GetType().GetProperty("PrintBlackAndWhite");
                        if (prop != null && prop.CanWrite)
                        {
                            prop.SetValue(sheet.PageSetup, true);
                            Console.WriteLine($"Enabled black‑and‑white printing on worksheet \"{sheet.Name}\" (via reflection).");
                        }
                        else
                        {
                            Console.WriteLine($"Property 'PrintBlackAndWhite' not found on worksheet \"{sheet.Name}\". Skipping.");
                        }
                    }
                    catch (Exception innerEx)
                    {
                        Console.Error.WriteLine($"Failed to set black‑and‑white printing on worksheet \"{sheet.Name}\": {innerEx.Message}");
                    }
                }

                // Save the modified workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}