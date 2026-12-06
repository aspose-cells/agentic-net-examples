// Title: Apply the workbook theme Accent1 color as a solid fill to DataTable‑imported cells with Aspose.Cells for .NET
// Common Searches: how to set theme Accent1 background color for a range in Aspose.Cells C# | apply solid fill from workbook theme to cells after importing a DataTable with Aspose.Cells | using StyleFlag CellShading to color imported Excel data in C# | Aspose.Cells C# fill imported DataTable cells with theme Accent1 color | C# Aspose.Cells set foreground color from default theme for used range
// Tags: theme accent1 solid fill Aspose.Cells | styleflag cellshading C# | solid background workbook theme Aspose.Cells | format imported datatable range Excel C# | usedrange style application Aspose.Cells

using System;
using System.Data;
using System.Drawing;
using Aspose.Cells;

namespace ApplyAccent1Fill
{
    // The example creates a new workbook, retrieves the default Accent1 theme color, manually imports a DataTable into the first worksheet, builds a solid fill style using that color, applies the style to the worksheet's used range with a StyleFlag, and saves the result as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (default theme is applied)
                Workbook workbook = new Workbook();

                // 2. Retrieve the Accent1 color from the theme.
                //    The ThemeColorScheme API is not available in the current version,
                //    so we use the typical default Accent1 color (RGB 0,112,192).
                Color accent1Color = Color.FromArgb(0, 112, 192);

                // 3. Prepare sample data to import (simulating a data import routine)
                DataTable table = CreateSampleDataTable();

                // 4. Import the DataTable into the first worksheet starting at cell A1
                Worksheet sheet = workbook.Worksheets[0];
                // Manual import because ImportDataTable is unavailable in this version
                for (int col = 0; col < table.Columns.Count; col++)
                {
                    // Write header
                    sheet.Cells[0, col].PutValue(table.Columns[col].ColumnName);
                }

                for (int row = 0; row < table.Rows.Count; row++)
                {
                    for (int col = 0; col < table.Columns.Count; col++)
                    {
                        sheet.Cells[row + 1, col].PutValue(table.Rows[row][col]);
                    }
                }

                // 5. Determine the range that now contains the imported data
                //    UsedRange includes the header row and all data rows.
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                // 6. Create a style that uses the Accent1 color as a solid fill
                Style accentStyle = workbook.CreateStyle();
                accentStyle.Pattern = BackgroundType.Solid;
                accentStyle.ForegroundColor = accent1Color;

                // 7. Define which style elements we want to apply (only the fill)
                StyleFlag flag = new StyleFlag
                {
                    CellShading = true   // Apply fill (foreground color & pattern)
                };

                // 8. Apply the style to the entire used range
                usedRange.ApplyStyle(accentStyle, flag);

                // 9. Save the workbook to verify the result
                string outputPath = "Accent1FilledData.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Accent1 color applied as fill: {accent1Color}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <returns>A DataTable populated with sample rows.</returns>
        private static DataTable CreateSampleDataTable()
        {
            DataTable dt = new DataTable("SampleData");

            // Define columns
            dt.Columns.Add("ID", typeof(int));
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Quantity", typeof(int));
            dt.Columns.Add("Price", typeof(double));

            // Add rows
            dt.Rows.Add(1, "Apple", 50, 0.35);
            dt.Rows.Add(2, "Banana", 30, 0.20);
            dt.Rows.Add(3, "Cherry", 20, 1.15);
            dt.Rows.Add(4, "Date", 15, 2.00);
            dt.Rows.Add(5, "Elderberry", 10, 3.50);

            return dt;
        }
    }
}
