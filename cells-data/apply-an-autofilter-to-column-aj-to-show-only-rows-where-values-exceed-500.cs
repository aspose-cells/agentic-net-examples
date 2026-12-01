// Title: Applying a custom AutoFilter on column AJ to show rows with values greater than 500 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# filter rows where column AJ value is greater than 500 | Set custom AutoFilter on column AJ using Aspose.Cells for .NET | Apply GreaterThan filter operator to Excel column AJ with Aspose.Cells | Define AutoFilter range A1:AJ20 and filter numeric values over 500 in C# | Refresh AutoFilter after applying a custom filter in an Aspose.Cells workbook
// Tags: custom autofilter column aj | greaterthan operator aspose.cells | autofilter range a1:aj20 | filter numeric values aspose.cells | refresh autofilter workbook

using System;
using Aspose.Cells;

// The example creates a new workbook, adds a header and numeric data to column AJ (rows 2‑20), sets the AutoFilter range to A1:AJ20, applies a custom GreaterThan filter on column AJ to keep only rows with values above 500, refreshes the filter, and saves the file as FilteredAJ.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();                     // creates an empty workbook
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Data";

            // -----------------------------------------------------------------
            // 2. Prepare sample data
            //    - Header in column AJ (index 35)
            //    - Numeric values in rows 2..20
            // -----------------------------------------------------------------
            const int columnAJIndex = 35; // A=0 ... Z=25, AA=26 ... AJ=35
            worksheet.Cells[0, columnAJIndex].PutValue("Amount"); // AJ1 header

            for (int row = 1; row <= 19; row++) // rows 2..20 (zero‑based)
            {
                worksheet.Cells[row, columnAJIndex].PutValue((row + 1) * 100);
            }

            // -----------------------------------------------------------------
            // 3. Define the AutoFilter range (A1:AJ20)
            // -----------------------------------------------------------------
            worksheet.AutoFilter.Range = "A1:AJ20";

            // -----------------------------------------------------------------
            // 4. Apply filter on column AJ to show only values > 500
            //    Use the Custom filter method (available in all recent versions)
            // -----------------------------------------------------------------
            worksheet.AutoFilter.Custom(columnAJIndex, FilterOperatorType.GreaterThan, 500);
            worksheet.AutoFilter.Refresh();

            // -----------------------------------------------------------------
            // 5. Save the workbook
            // -----------------------------------------------------------------
            const string outputPath = "FilteredAJ.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"AutoFilter applied on column AJ (> 500) and workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
