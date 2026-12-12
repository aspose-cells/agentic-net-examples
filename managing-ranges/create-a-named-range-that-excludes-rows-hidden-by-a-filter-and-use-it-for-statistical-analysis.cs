// Title: Create a named range of visible cells after applying an AutoFilter and use it for statistical formulas in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range that only includes rows not hidden by AutoFilter | How to reference visible cells in a filtered worksheet using Aspose.Cells | Calculate average and sum of filtered data with a named range in Aspose.Cells .NET | C# Aspose.Cells exclude AutoFilter hidden rows when defining a named range | Use Aspose.Cells to build a dynamic named range for statistical analysis after filtering
// Tags: auto filter visible cells named range Aspose.Cells | exclude hidden rows named range .NET | statistical formulas with named range Aspose.Cells | dynamic range based on filter visibility C# | Aspose.Cells create global named range from filtered data

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace NamedRangeFilteredExample
{
    // The example creates a workbook, fills columns A and B with categories and numeric values, applies an AutoFilter to show only rows where the category equals "A", and then builds a global named range that references only the visible cells in column B. The named range is used in AVERAGE, SUM, MIN, and MAX formulas, the formulas are calculated, and the results are written to the worksheet and console before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "FilteredNamedRangeDemo.xlsx";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate sample data (header + 10 rows)
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                string[] categories = { "A", "B", "A", "C", "B", "A", "C", "B", "A", "C" };
                double[] values = { 10, 20, 15, 30, 25, 12, 35, 22, 18, 40 };

                for (int i = 0; i < categories.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    worksheet.Cells[i + 1, 1].PutValue(values[i]);   // Column B
                }

                // ------------------------------------------------------------
                // 1. Apply an AutoFilter to show only rows where Category = "A"
                // ------------------------------------------------------------
                AutoFilter autoFilter = worksheet.AutoFilter;
                autoFilter.Range = "A1:B11"; // Header + 10 data rows
                autoFilter.AddFilter(0, "A");
                autoFilter.Refresh(); // Apply the filter
                Console.WriteLine("AutoFilter applied – only rows with Category = \"A\" are visible.");

                // ------------------------------------------------------------
                // 2. Build a named range that includes ONLY the visible rows
                //    (i.e., rows not hidden by the filter) for column B values.
                // ------------------------------------------------------------
                int lastRow = worksheet.Cells.MaxDataRow; // zero‑based index
                List<string> visibleCellRefs = new List<string>();

                // Start from row 1 (skip header at row 0)
                for (int row = 1; row <= lastRow; row++)
                {
                    if (!worksheet.Cells.Rows[row].IsHidden) // not hidden by filter
                    {
                        string cellAddress = $"B{row + 1}"; // Excel addresses are 1‑based
                        visibleCellRefs.Add($"{worksheet.Name}!{cellAddress}");
                    }
                }

                if (visibleCellRefs.Count == 0)
                {
                    Console.WriteLine("No visible rows after filtering – cannot create named range.");
                    return;
                }

                string refersTo = string.Join(",", visibleCellRefs);

                // Add the named range (global scope) and set its reference
                int nameIndex = workbook.Worksheets.Names.Add("VisibleValues");
                Name visibleValuesName = workbook.Worksheets.Names[nameIndex];
                visibleValuesName.RefersTo = refersTo;
                Console.WriteLine($"Named range \"VisibleValues\" created with reference: {refersTo}");

                // ------------------------------------------------------------
                // 3. Use the named range for statistical analysis (AVERAGE, SUM, MIN, MAX)
                // ------------------------------------------------------------
                worksheet.Cells["D2"].PutValue("Average:");
                worksheet.Cells["E2"].Formula = "=AVERAGE(VisibleValues)";

                worksheet.Cells["D3"].PutValue("Sum:");
                worksheet.Cells["E3"].Formula = "=SUM(VisibleValues)";

                worksheet.Cells["D4"].PutValue("Min:");
                worksheet.Cells["E4"].Formula = "=MIN(VisibleValues)";

                worksheet.Cells["D5"].PutValue("Max:");
                worksheet.Cells["E5"].Formula = "=MAX(VisibleValues)";

                // Calculate all formulas
                workbook.CalculateFormula();

                // Output results to console
                Console.WriteLine($"Average of visible values: {worksheet.Cells["E2"].Value}");
                Console.WriteLine($"Sum of visible values: {worksheet.Cells["E3"].Value}");
                Console.WriteLine($"Minimum of visible values: {worksheet.Cells["E4"].Value}");
                Console.WriteLine($"Maximum of visible values: {worksheet.Cells["E5"].Value}");

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
