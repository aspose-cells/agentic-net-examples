// Title: Load an Excel workbook from a MemoryStream, change slicer selection, refresh pivot tables, and export to PDF using Aspose.Cells for .NET
// Common Searches: how to load an Excel file from a MemoryStream with Aspose.Cells C# | changing slicer selected items programmatically in Aspose.Cells .NET | refresh pivot tables after updating slicer using Aspose.Cells | export workbook to PDF stream after modifying slicer in C# | Aspose.Cells example for slicer cache item selection and PDF output
// Tags: load workbook from memory stream Aspose.Cells | modify slicer cache items C# | refresh pivot tables Aspose.Cells | export workbook to PDF stream Aspose.Cells | programmatic slicer selection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerPdfDemo
{
    // The sample creates a workbook with data, a pivot table, and a slicer, saves it to a MemoryStream, reloads it, programmatically deselects all slicer items and selects the first one, refreshes all pivot tables to reflect the slicer change, and finally exports the workbook as a PDF into another MemoryStream.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with data, a pivot table and a slicer
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sheet = sourceWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
                double[] amounts = { 120, 150, 80, 95, 200, 110 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]);
                    cells[i + 1, 1].PutValue(years[i]);
                    cells[i + 1, 2].PutValue(amounts[i]);
                }

                // Create a pivot table (using the obsolete overload – still functional)
                int pivotIdx = sheet.PivotTables.Add("A1:C7", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData(); // Obsolete but still compiles
                pivot.CalculateData();

                // Add a slicer for the "Category" field
                int slicerIdx = sheet.Slicers.Add(pivot, "Category", "G3");
                Slicer slicer = sheet.Slicers[slicerIdx];

                // ------------------------------------------------------------
                // 2. Save the workbook to a memory stream (simulating an external source)
                // ------------------------------------------------------------
                using (MemoryStream sourceStream = new MemoryStream())
                {
                    sourceWorkbook.Save(sourceStream, SaveFormat.Xlsx);
                    sourceStream.Position = 0; // Reset for reading

                    // ------------------------------------------------------------
                    // 3. Load the workbook from the memory stream
                    // ------------------------------------------------------------
                    Workbook workbook = new Workbook(sourceStream);

                    // ------------------------------------------------------------
                    // 4. Update slicer selections
                    // ------------------------------------------------------------
                    // For demonstration: select only the first item and deselect the rest
                    Slicer loadedSlicer = workbook.Worksheets[0].Slicers[0];
                    SlicerCache cache = loadedSlicer.SlicerCache;
                    SlicerCacheItemCollection items = cache.SlicerCacheItems;

                    if (items.Count == 0)
                    {
                        Console.WriteLine("No slicer items found. Skipping selection update.");
                    }
                    else
                    {
                        // Deselect all items first
                        foreach (SlicerCacheItem item in items)
                        {
                            item.Selected = false;
                        }

                        // Select the first item (index 0)
                        items[0].Selected = true;
                        Console.WriteLine($"Slicer item \"{items[0].Value}\" has been selected.");
                    }

                    // ------------------------------------------------------------
                    // 5. Refresh all pivot tables (ensures they reflect slicer changes)
                    // ------------------------------------------------------------
                    // RefreshAll updates all pivot tables and charts in the workbook
                    workbook.RefreshAll();

                    // ------------------------------------------------------------
                    // 6. Save the workbook as PDF into a memory stream
                    // ------------------------------------------------------------
                    using (MemoryStream pdfStream = new MemoryStream())
                    {
                        workbook.Save(pdfStream, SaveFormat.Pdf);
                        Console.WriteLine($"PDF generated successfully. Stream length: {pdfStream.Length} bytes.");

                        // Optional: write the PDF to a file for manual verification
                        string outputPath = Path.Combine(Environment.CurrentDirectory, "Result.pdf");
                        try
                        {
                            File.WriteAllBytes(outputPath, pdfStream.ToArray());
                            Console.WriteLine($"PDF written to file: {outputPath}");
                        }
                        catch (Exception fileEx)
                        {
                            Console.WriteLine("Failed to write PDF file:");
                            Console.WriteLine(fileEx.Message);
                        }
                    }
                }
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
