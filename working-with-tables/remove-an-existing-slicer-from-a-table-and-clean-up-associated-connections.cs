using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

namespace RemoveSlicerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook = null;

            // 1. Load existing workbook or create a demo workbook
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Amount");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("A");
                    sheet.Cells["B4"].PutValue(30);
                    sheet.Cells["A5"].PutValue("C");
                    sheet.Cells["B5"].PutValue(40);

                    // Add a table covering the data range
                    int tableIdx = sheet.ListObjects.Add(0, 0, 4, 1, true);
                    ListObject table = sheet.ListObjects[tableIdx];
                    table.DisplayName = "SalesTable";

                    // Add a slicer linked to the first column of the table
                    // Overload: Add(ListObject table, ListColumn column, int row, int column)
                    int slicerIdx = sheet.Slicers.Add(table, table.ListColumns[0], 2, 5);
                    Slicer slicer = sheet.Slicers[slicerIdx];
                    slicer.Name = "CategorySlicer";

                    workbook.Save(inputPath);
                    Console.WriteLine($"Created demo workbook \"{inputPath}\" with a table and a slicer.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // 2. Locate the slicer to be removed
            Worksheet targetSheet = workbook.Worksheets[0];
            SlicerCollection slicers = targetSheet.Slicers;

            if (slicers.Count == 0)
            {
                Console.WriteLine("No slicers found in the worksheet. Nothing to remove.");
                return;
            }

            Slicer slicerToRemove = null;
            int slicerIndex = -1;

            for (int i = 0; i < slicers.Count; i++)
            {
                if (slicers[i].Name == "CategorySlicer")
                {
                    slicerToRemove = slicers[i];
                    slicerIndex = i;
                    break;
                }
            }

            if (slicerToRemove == null)
            {
                slicerToRemove = slicers[0];
                slicerIndex = 0;
                Console.WriteLine($"Slicer \"CategorySlicer\" not found. Using first slicer (Name=\"{slicerToRemove.Name}\").");
            }
            else
            {
                Console.WriteLine($"Found slicer \"{slicerToRemove.Name}\" at index {slicerIndex}.");
            }

            // 3. Remove any pivot table connections the slicer may have
            foreach (Worksheet ws in workbook.Worksheets)
            {
                foreach (PivotTable pt in ws.PivotTables)
                {
                    try
                    {
                        slicerToRemove.RemovePivotConnection(pt);
                        Console.WriteLine($"Removed pivot connection from slicer to PivotTable \"{pt.Name}\" on sheet \"{ws.Name}\".");
                    }
                    catch (Exception ex)
                    {
                        // If the slicer is not connected to this pivot, ignore the exception
                        Console.WriteLine($"Pivot connection removal skipped for PivotTable \"{pt.Name}\": {ex.Message}");
                    }
                }
            }

            // 4. Remove the slicer from the worksheet
            try
            {
                slicers.RemoveAt(slicerIndex);
                Console.WriteLine($"Slicer \"{slicerToRemove.Name}\" removed from worksheet \"{targetSheet.Name}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error removing slicer: {ex.Message}");
                return;
            }

            // 5. (Optional) Check if the slicer cache is orphaned
            bool cacheOrphan = true;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                foreach (Slicer s in ws.Slicers)
                {
                    if (s.SlicerCache != null && slicerToRemove.SlicerCache != null &&
                        s.SlicerCache.Equals(slicerToRemove.SlicerCache))
                    {
                        cacheOrphan = false;
                        break;
                    }
                }
                if (!cacheOrphan) break;
            }

            if (cacheOrphan)
            {
                Console.WriteLine("The associated SlicerCache is no longer referenced by any slicer.");
            }
            else
            {
                Console.WriteLine("The associated SlicerCache is still used by other slicers.");
            }

            // 6. Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved after slicer removal as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}