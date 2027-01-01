using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ApplyPivotHeaderTheme
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Product";
                cells["C1"].Value = "Sales";

                // Data rows
                cells["A2"].Value = "Electronics";
                cells["B2"].Value = "Laptop";
                cells["C2"].Value = 1500;

                cells["A3"].Value = "Electronics";
                cells["B3"].Value = "Smartphone";
                cells["C3"].Value = 800;

                cells["A4"].Value = "Furniture";
                cells["B4"].Value = "Chair";
                cells["C4"].Value = 120;

                cells["A5"].Value = "Furniture";
                cells["B5"].Value = "Desk";
                cells["C5"].Value = 350;

                // 3. Add a pivot table based on the data range
                // Destination top‑left cell is E3
                PivotTableCollection pivots = sheet.PivotTables;
                // Use overload that returns the pivot table index
                int pivotIndex = pivots.Add("=Sheet1!A1:C5", "E3", "PivotTable1");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Refresh cache and calculate the pivot data
                pivot.PivotCache.Refresh();   // replaces obsolete RefreshData()
                pivot.CalculateData();

                // 6. Create a style for the pivot table headers
                Style headerStyle = workbook.CreateStyle();
                headerStyle.ForegroundColor = Color.FromArgb(79, 129, 189); // theme‑like blue
                headerStyle.Pattern = BackgroundType.Solid;
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Color = Color.White;
                headerStyle.Font.Size = 11;
                headerStyle.Font.Name = "Calibri";

                // 7. Apply the style to all cells of the pivot table (including headers)
                pivot.FormatAll(headerStyle);

                // 8. Save the workbook
                string outputPath = "PivotTableWithHeaderTheme.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}