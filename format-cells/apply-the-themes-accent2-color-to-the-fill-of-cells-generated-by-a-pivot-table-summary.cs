// Title: Use Aspose.Cells for .NET to fill pivot table summary cells with the workbook theme’s Accent2 color (C#)
// Common Searches: Aspose.Cells C# set pivot table summary background to theme Accent2 | how to retrieve workbook theme accent colors in Aspose.Cells .NET | apply solid fill style to pivot table data body range using Aspose.Cells | C# code to style pivot table summary cells with workbook theme color | Aspose.Cells fallback to palette color when theme is unavailable
// Tags: pivot table summary cell fill Aspose.Cells | retrieve workbook theme accent color C# | apply solid fill style with StyleFlag Aspose.Cells | style data body range of pivot table Aspose.Cells | fallback to workbook palette color Aspose.Cells | create style with theme accent2 Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data, builds a pivot table, extracts the workbook theme's Accent2 color (with reflection and palette fallbacks), creates a solid fill style, applies it only to the pivot table's data body range, and saves the file as PivotSummaryAccent2.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // -------------------------------------------------
            // 1. Populate sample data for the pivot table
            // -------------------------------------------------
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Sales");

            string[] categories = { "Apple", "Apple", "Orange", "Orange", "Banana", "Banana", "Apple", "Banana" };
            int[] years =        { 2020,   2021,   2020,   2021,   2020,   2021,   2022,   2022 };
            double[] sales =     { 120,    150,    80,     90,     200,    210,    130,    220 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 1, 0].PutValue(categories[i]); // Column A
                cells[i + 1, 1].PutValue(years[i]);     // Column B
                cells[i + 1, 2].PutValue(sales[i]);     // Column C
            }

            // -------------------------------------------------
            // 2. Create a pivot table based on the data range
            // -------------------------------------------------
            PivotTableCollection pivotTables = worksheet.PivotTables;
            // Data range is A1:C9 (header + 8 rows of data)
            int pivotIndex = pivotTables.Add("=Sheet1!A1:C9", "E3", "SalesPivot");
            PivotTable pivotTable = pivotTables[pivotIndex];

            // Add fields: Category as rows, Year as columns, Sales as data
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Refresh and calculate the pivot table (newer API uses RefreshData on PivotTable)
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // -------------------------------------------------
            // 3. Retrieve the theme's Accent2 color (fallback if not available)
            // -------------------------------------------------
            Color accent2Color = Color.LightBlue; // default fallback

            // Try to obtain Accent2 from the workbook's theme if supported
            try
            {
                // In newer versions Theme is an object with ColorScheme
                // In older versions Theme may be a string, so we guard with reflection
                var themeObj = workbook.Theme;
                var themeType = themeObj.GetType();
                var colorSchemeProp = themeType.GetProperty("ColorScheme");
                if (colorSchemeProp != null)
                {
                    var colorScheme = colorSchemeProp.GetValue(themeObj);
                    var accent2Prop = colorScheme.GetType().GetProperty("Accent2");
                    if (accent2Prop != null)
                    {
                        accent2Color = (Color)accent2Prop.GetValue(colorScheme);
                    }
                }
            }
            catch
            {
                // If any reflection fails, keep the fallback color
            }

            // If Theme is not available, use the workbook's palette as another fallback
            if (accent2Color == Color.LightBlue && workbook.Colors != null && workbook.Colors.Length > 1)
            {
                accent2Color = workbook.Colors[1];
            }

            // -------------------------------------------------
            // 4. Create a style that uses Accent2 as the fill color
            // -------------------------------------------------
            Style accentStyle = workbook.CreateStyle();
            accentStyle.ForegroundColor = accent2Color;
            accentStyle.Pattern = BackgroundType.Solid;

            // -------------------------------------------------
            // 5. Apply the style only to the pivot table's summary (data) cells
            // -------------------------------------------------
            CellArea summaryArea = pivotTable.DataBodyRange;

            // Ensure the range is valid before applying the style
            if (summaryArea.StartRow <= summaryArea.EndRow && summaryArea.StartColumn <= summaryArea.EndColumn)
            {
                // Use a StyleFlag to limit the applied attributes to cell shading (fill)
                StyleFlag flag = new StyleFlag { CellShading = true };

                int totalRows = summaryArea.EndRow - summaryArea.StartRow + 1;
                int totalColumns = summaryArea.EndColumn - summaryArea.StartColumn + 1;

                // Create the range and apply the style
                Aspose.Cells.Range range = cells.CreateRange(summaryArea.StartRow, summaryArea.StartColumn, totalRows, totalColumns);
                range.ApplyStyle(accentStyle, flag);
            }
            else
            {
                Console.WriteLine("Pivot table summary range is empty; no cells were styled.");
            }

            // -------------------------------------------------
            // 6. Save the workbook
            // -------------------------------------------------
            string outputPath = "PivotSummaryAccent2.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
