using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Tables;   // For ListObject

namespace AsposeCellsPdfExportWithSlicerOption
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine whether slicers should be kept in the PDF.
            // Usage: dotnet run keepSlicers   (keeps slicers)
            //        dotnet run               (removes slicers)
            bool keepSlicers = false;
            if (args.Length > 0 && args[0].Equals("keepSlicers", StringComparison.OrdinalIgnoreCase))
            {
                keepSlicers = true;
            }

            Console.WriteLine($"Exporting PDF. Keep slicers: {keepSlicers}");

            // Path to the source workbook. If it does not exist we will create a sample workbook with a slicer.
            string inputPath = "input.xlsx";
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a sample workbook with data and a table.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Data";

                // Populate sample data.
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["A3"].PutValue("B");
                ws.Cells["B3"].PutValue(20);
                ws.Cells["A4"].PutValue("A");
                ws.Cells["B4"].PutValue(30);
                ws.Cells["A5"].PutValue("B");
                ws.Cells["B5"].PutValue(40);

                // Create a table (ListObject) covering the data range.
                int listIdx = ws.ListObjects.Add(0, 0, 5, 2, true);
                ListObject listObject = ws.ListObjects[listIdx];
                // Note: ListObject.Name property may not be available in all versions; skip setting it.

                // Attempt to add a slicer for the "Category" column if the API is present.
                try
                {
                    var slicersProp = ws.GetType().GetProperty("Slicers");
                    if (slicersProp != null)
                    {
                        var slicers = slicersProp.GetValue(ws);
                        var addMethod = slicers?.GetType().GetMethod("Add", new[] { typeof(int), typeof(string) });
                        if (addMethod != null)
                        {
                            // Use the list object index (listIdx) as the table identifier.
                            addMethod.Invoke(slicers, new object[] { listIdx, "Category" });
                            Console.WriteLine("Sample slicer added.");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Slicer creation not supported in this version: {ex.Message}");
                }

                // Save the sample workbook for future runs.
                try
                {
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created and saved as '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // If slicers should not be kept, hide them before exporting (using reflection for compatibility).
            if (!keepSlicers)
            {
                try
                {
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        var slicersProp = ws.GetType().GetProperty("Slicers");
                        if (slicersProp == null) continue;

                        var slicers = slicersProp.GetValue(ws);
                        var countProp = slicers?.GetType().GetProperty("Count");
                        var getItemMethod = slicers?.GetType().GetMethod("get_Item");
                        if (countProp == null || getItemMethod == null) continue;

                        int slicerCount = (int)countProp.GetValue(slicers);
                        for (int i = 0; i < slicerCount; i++)
                        {
                            var slicer = getItemMethod.Invoke(slicers, new object[] { i });
                            var visibleProp = slicer.GetType().GetProperty("IsVisible") ??
                                              slicer.GetType().GetProperty("Visible");
                            visibleProp?.SetValue(slicer, false);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while hiding slicers: {ex.Message}");
                }
            }

            // Configure PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: make the PDF more readable by putting each worksheet on a separate page.
                OnePagePerSheet = true
            };

            string outputPath = "output.pdf";

            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully exported to PDF at '{outputPath}'.");
                Console.WriteLine($"Slicers were {(keepSlicers ? "included" : "excluded")} in the PDF.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF export: {ex.Message}");
            }
        }
    }
}