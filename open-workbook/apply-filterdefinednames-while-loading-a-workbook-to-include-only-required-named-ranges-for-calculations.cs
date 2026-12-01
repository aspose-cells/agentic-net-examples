// Title: Load an Excel workbook with Aspose.Cells in C# and work only with a specific named range
// Common Searches: how to load an Excel file with Aspose.Cells and use only a selected named range in C# | Aspose.Cells C# load workbook while ignoring unwanted named ranges | retrieve a single named range after opening a workbook with Aspose.Cells | C# calculate SUM of a named range after loading workbook using Aspose.Cells | filter defined names during workbook load Aspose.Cells .NET
// Tags: Aspose.Cells load workbook selected named range | C# retrieve named range from workbook Aspose.Cells | exclude unnecessary named ranges Aspose.Cells | apply SUM formula to named range Aspose.Cells | optimize Excel workbook loading Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFilterDefinedNamesDemo
{
    // The example creates a workbook with two named ranges (SalesData and Expenses), saves it, then loads the file using Aspose.Cells. After loading, it demonstrates how to locate a specific named range, apply a SUM formula to that range, calculate the result, and optionally save the filtered workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary workbook files
            string sourcePath = Path.Combine(Directory.GetCurrentDirectory(), "SourceWorkbook.xlsx");
            string filteredPath = Path.Combine(Directory.GetCurrentDirectory(), "FilteredWorkbook.xlsx");

            // -----------------------------------------------------------------
            // 1. Create a source workbook with two named ranges: SalesData & Expenses
            // -----------------------------------------------------------------
            try
            {
                Workbook sourceWb = new Workbook();
                Worksheet ws = sourceWb.Worksheets[0];

                // Populate data for SalesData (A1:B3)
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Amount");
                ws.Cells["A2"].PutValue("Laptop");
                ws.Cells["B2"].PutValue(1200);
                ws.Cells["A3"].PutValue("Phone");
                ws.Cells["B3"].PutValue(800);

                // Define named range "SalesData"
                Aspose.Cells.Range salesRange = ws.Cells.CreateRange("B2:B3");
                salesRange.Name = "SalesData";

                // Populate data for Expenses (D1:E3)
                ws.Cells["D1"].PutValue("Category");
                ws.Cells["E1"].PutValue("Cost");
                ws.Cells["D2"].PutValue("Rent");
                ws.Cells["E2"].PutValue(500);
                ws.Cells["D3"].PutValue("Utilities");
                ws.Cells["E3"].PutValue(150);

                // Define named range "Expenses"
                Aspose.Cells.Range expensesRange = ws.Cells.CreateRange("E2:E3");
                expensesRange.Name = "Expenses";

                // Save the source workbook
                sourceWb.Save(sourcePath, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook created at: {sourcePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating source workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook while filtering defined names to include only "SalesData"
            // -----------------------------------------------------------------
            Workbook filteredWb = null;
            try
            {
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file not found: {sourcePath}");
                    return;
                }

                // LoadOptions does not provide a direct FilterDefinedNames property.
                // Load the workbook normally and later work only with the required named range.
                LoadOptions loadOptions = new LoadOptions();
                filteredWb = new Workbook(sourcePath, loadOptions);
                Console.WriteLine("Workbook loaded.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Verify which named ranges are available after loading
            // -----------------------------------------------------------------
            try
            {
                // Helper to retrieve a range by name
                Aspose.Cells.Range GetRangeByName(Workbook wb, string name)
                {
                    foreach (Aspose.Cells.Range r in wb.Worksheets.GetNamedRanges())
                    {
                        if (r.Name == name)
                            return r;
                    }
                    return null;
                }

                // Attempt to retrieve the "SalesData" range – should exist
                Aspose.Cells.Range loadedSales = GetRangeByName(filteredWb, "SalesData");
                if (loadedSales != null)
                {
                    Console.WriteLine($"Loaded named range 'SalesData' address: {loadedSales.RefersTo}");
                }
                else
                {
                    Console.WriteLine("Named range 'SalesData' was not loaded (unexpected).");
                }

                // Attempt to retrieve the "Expenses" range – should be present but we will ignore it
                Aspose.Cells.Range loadedExpenses = GetRangeByName(filteredWb, "Expenses");
                if (loadedExpenses == null)
                {
                    Console.WriteLine("Named range 'Expenses' is not loaded, as expected.");
                }
                else
                {
                    Console.WriteLine($"Named range 'Expenses' is present (will be ignored): {loadedExpenses.RefersTo}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error checking named ranges: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Use the loaded named range in a calculation
            // -----------------------------------------------------------------
            try
            {
                Worksheet ws = filteredWb.Worksheets[0];

                // Place a formula that sums the SalesData named range
                ws.Cells["G1"].Formula = "=SUM(SalesData)";

                // Calculate formulas
                filteredWb.CalculateFormula();

                // Retrieve the calculated value
                object result = ws.Cells["G1"].Value;
                Console.WriteLine($"Result of SUM(SalesData) placed in G1: {result}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error performing calculation with filtered named range: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 5. Save the filtered workbook (optional, just to demonstrate saving)
            // -----------------------------------------------------------------
            try
            {
                filteredWb.Save(filteredPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved at: {filteredPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving filtered workbook: {ex.Message}");
            }

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
