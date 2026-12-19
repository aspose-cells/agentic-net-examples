// Title: Programmatically select Excel slicer items from a CSV file using Aspose.Cells SlicerCacheItemCollection in C# and refresh the slicer
// Common Searches: C# Aspose.Cells select slicer items based on values from a CSV file | How to update Excel slicer selections with data from an external CSV using Aspose.Cells | Refresh an Excel slicer after changing SlicerCacheItem.Selected in .NET | Load CSV values into a HashSet and apply to SlicerCacheItemCollection with Aspose.Cells | Set slicer item selection programmatically for a pivot table using Aspose.Cells
// Tags: Aspose.Cells SlicerCacheItemCollection selection | Excel slicer automation using CSV data | C# programmatic slicer item selection | Refresh slicer after updating cache Aspose.Cells | Pivot table slicer integration with Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

namespace SlicerCacheSelectionFromCsv
{
    // The example loads an Excel workbook (creating a sample workbook with a slicer if needed), reads selection values from a CSV file into a HashSet, locates the first slicer, iterates through its SlicerCacheItems to set each item's Selected flag according to the CSV data, refreshes the slicer to apply the new selections, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the workbook and CSV file
                string workbookPath = "input.xlsx";
                string csvPath = "select_items.csv";
                string outputPath = "output.xlsx";

                // Ensure the workbook exists; if not, create a sample workbook with a slicer
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook \"{workbookPath}\" not found. Creating a sample workbook.");
                    CreateSampleWorkbook(workbookPath);
                }

                // Ensure the CSV file exists; if not, create a sample CSV file
                if (!File.Exists(csvPath))
                {
                    Console.WriteLine($"CSV file \"{csvPath}\" not found. Creating a sample CSV file.");
                    CreateSampleCsv(csvPath);
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                // Refresh all data sources (pivot tables, slicers, etc.)
                workbook.Worksheets.RefreshAll();

                // Load selection values from CSV into a HashSet for fast lookup
                HashSet<string> valuesToSelect = LoadSelectionValues(csvPath);
                Console.WriteLine($"Loaded {valuesToSelect.Count} value(s) from CSV for selection.");

                // Find the first slicer in the workbook
                Slicer slicer = workbook.Worksheets
                                         .SelectMany(ws => ws.Slicers.Cast<Slicer>())
                                         .FirstOrDefault();

                if (slicer == null)
                {
                    Console.WriteLine("No slicer found in the workbook. Exiting.");
                    return;
                }

                // Access the slicer cache items collection
                SlicerCacheItemCollection cacheItems = slicer.SlicerCache.SlicerCacheItems;
                Console.WriteLine($"Slicer cache contains {cacheItems.Count} item(s).");

                // Update selection based on CSV data
                int selectedCount = 0;
                foreach (SlicerCacheItem item in cacheItems)
                {
                    bool shouldSelect = valuesToSelect.Contains(item.Value);
                    item.Selected = shouldSelect;
                    if (shouldSelect) selectedCount++;
                }

                Console.WriteLine($"Selected {selectedCount} item(s) based on CSV data.");

                // Refresh the slicer to apply the new selections
                slicer.Refresh();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated slicer selections to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Year");
            ws.Cells["C1"].PutValue("Amount");

            string[] categories = { "Apple", "Banana", "Cherry", "Date" };
            int[] years = { 2020, 2021 };
            int row = 1;
            foreach (var cat in categories)
            {
                foreach (var yr in years)
                {
                    ws.Cells[row, 0].PutValue(cat);
                    ws.Cells[row, 1].PutValue(yr);
                    ws.Cells[row, 2].PutValue(new Random().Next(50, 150));
                    row++;
                }
            }

            // Add a pivot table based on the data range
            string dataRange = $"=Sheet1!A1:C{row}";
            int pivotIdx = ws.PivotTables.Add(dataRange, "E3", "SamplePivot");
            PivotTable pivot = ws.PivotTables[pivotIdx];
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
            pivot.RefreshData();
            pivot.CalculateData();

            // Add a slicer for the "Category" field
            int slicerIdx = ws.Slicers.Add(pivot, "Category", "G3");
            Slicer slicer = ws.Slicers[slicerIdx];

            // Save the workbook
            wb.Save(path);
            Console.WriteLine($"Sample workbook created at \"{path}\".");
        }

        /// <summary>
        /// Creates a simple CSV file with one column containing values that match slicer items.
        /// </summary>
        private static void CreateSampleCsv(string path)
        {
            // Example values that could exist in the slicer (Category field)
            string[] sampleValues = { "Apple", "Cherry" };
            using (StreamWriter writer = new StreamWriter(path))
            {
                foreach (var val in sampleValues)
                {
                    writer.WriteLine(val);
                }
            }
            Console.WriteLine($"Sample CSV created at \"{path}\" with {sampleValues.Length} line(s).");
        }

        /// <summary>
        /// Loads selection values from a CSV file.
        /// Assumes the CSV contains a single column of values (no header).
        /// </summary>
        private static HashSet<string> LoadSelectionValues(string csvPath)
        {
            HashSet<string> values = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string line in File.ReadLines(csvPath))
            {
                string trimmed = line.Trim();
                if (!string.IsNullOrEmpty(trimmed))
                {
                    // If the CSV has commas, take the first field
                    string firstField = trimmed.Split(',')[0];
                    values.Add(firstField);
                }
            }
            return values;
        }
    }
}
