using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchLoadWithLoadOptions
{
    class Program
    {
        /// <summary>
        /// Demonstrates batch loading of multiple workbooks using a shared LoadOptions instance.
        /// The same worksheet filter is applied to every workbook, ensuring consistent data loading.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a list of workbook file paths to be processed.
                // -----------------------------------------------------------------
                List<string> workbookFiles = new List<string>
                {
                    "Data/Workbook1.xlsx",
                    "Data/Workbook2.xlsx",
                    "Data/Workbook3.xlsx"
                };

                // Verify that each file exists before proceeding.
                foreach (var file in workbookFiles)
                {
                    if (!File.Exists(file))
                    {
                        Console.WriteLine($"Error: File not found -> {file}");
                        return;
                    }
                }

                // -----------------------------------------------------------------
                // 2. Create a single LoadOptions instance that will be reused.
                // -----------------------------------------------------------------
                LoadOptions sharedLoadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Configure the LoadFilter to load only the first worksheet (index 0).
                var loadFilter = new LoadFilter();

                try
                {
                    // Use reflection to support both property‑based and method‑based APIs.
                    var type = typeof(LoadFilter);

                    // Try to set StartSheet via property.
                    var startProp = type.GetProperty("StartSheet");
                    if (startProp != null && startProp.CanWrite)
                    {
                        startProp.SetValue(loadFilter, 0);
                    }
                    else
                    {
                        // Fallback to method SetStartSheet (older versions).
                        var setStartMethod = type.GetMethod("SetStartSheet");
                        setStartMethod?.Invoke(loadFilter, new object[] { 0 });
                    }

                    // Try to set EndSheet via property.
                    var endProp = type.GetProperty("EndSheet");
                    if (endProp != null && endProp.CanWrite)
                    {
                        endProp.SetValue(loadFilter, 0);
                    }
                    else
                    {
                        // Fallback to method SetEndSheet (older versions).
                        var setEndMethod = type.GetMethod("SetEndSheet");
                        setEndMethod?.Invoke(loadFilter, new object[] { 0 });
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to configure LoadFilter. {ex.Message}");
                }

                sharedLoadOptions.LoadFilter = loadFilter;

                // -----------------------------------------------------------------
                // 3. Batch load each workbook using the shared LoadOptions.
                // -----------------------------------------------------------------
                foreach (var filePath in workbookFiles)
                {
                    try
                    {
                        // Load the workbook with the pre‑configured options.
                        Workbook wb = new Workbook(filePath, sharedLoadOptions);

                        // Display loaded sheets.
                        Console.WriteLine($"Loaded workbook: {Path.GetFileName(filePath)}");
                        Console.WriteLine($"  Sheets loaded ({wb.Worksheets.Count}):");
                        foreach (Worksheet ws in wb.Worksheets)
                        {
                            Console.WriteLine($"    - {ws.Name}");
                        }

                        // Example operation: add a simple header to the loaded sheet.
                        if (wb.Worksheets.Count > 0)
                        {
                            Worksheet firstSheet = wb.Worksheets[0];
                            Cells cells = firstSheet.Cells;
                            cells["A1"].PutValue("Processed by Batch Loader");

                            // Apply bold style to the header.
                            Style style = cells["A1"].GetStyle();
                            style.Font.IsBold = true;
                            cells["A1"].SetStyle(style);
                        }

                        // Save the processed workbook to an output folder.
                        string outputDir = "Output";
                        Directory.CreateDirectory(outputDir);
                        string outputPath = Path.Combine(outputDir,
                            Path.GetFileNameWithoutExtension(filePath) + "_processed.xlsx");
                        wb.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"  Saved processed workbook to: {outputPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to process '{filePath}'. Exception: {ex.Message}");
                    }

                    Console.WriteLine(new string('-', 60));
                }

                Console.WriteLine("Batch processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}