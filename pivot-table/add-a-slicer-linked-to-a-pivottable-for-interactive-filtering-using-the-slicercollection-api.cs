// Title: How to add a slicer linked to a PivotTable in C# using the Aspose.Cells SlicerCollection API
// Common Searches: C# Aspose.Cells add slicer to pivot table and bind to field | Create interactive slicer for a PivotTable with Aspose.Cells in .NET | Aspose.Cells example for filtering a PivotTable by the Fruit column using a slicer | Place a slicer at a specific cell in a worksheet with Aspose.Cells C# | Customize slicer caption and style when linking to a PivotTable in Aspose.Cells
// Tags: Aspose.Cells slicer collection usage | bind slicer to pivot field C# | slicer style customization Aspose.Cells | place slicer on worksheet Aspose.Cells | save workbook with slicer Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerLinkedToPivotDemo
{
    // The sample creates a workbook, fills it with fruit, year, and amount data, builds a PivotTable, and then adds a slicer linked to the PivotTable's "Fruit" field using the Worksheet.Slicers collection. The slicer is positioned at cell E2, its caption and style are customized, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Populate sample data (A1:C9)
                // -------------------------------------------------
                // Header row
                cells["A1"].Value = "Fruit";
                cells["B1"].Value = "Year";
                cells["C1"].Value = "Amount";

                // Data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years =   { 2020,   2020,       2020,   2020,    2021,   2021,        2021,   2021 };
                int[] amounts = { 50,    60,         70,     80,      90,     100,        110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].Value = fruits[i];   // Column A
                    cells[i + 2, 1].Value = years[i];    // Column B
                    cells[i + 2, 2].Value = amounts[i];  // Column C
                }

                // -------------------------------------------------
                // Create a PivotTable based on the data range A1:C9
                // -------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                // The source data range is expressed as an Excel formula string.
                int pivotIndex = pivots.Add("=Sheet1!A1:C9", "E12", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a style and calculate the data
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Add a Slicer linked to the PivotTable for the "Fruit" field
                // -------------------------------------------------
                // The SlicerCollection is accessed via Worksheet.Slicers
                SlicerCollection slicers = sheet.Slicers;

                // Add the slicer at cell E2 (top‑left corner) and bind it to the "Fruit" field
                // Overload: Add(PivotTable pivotTable, string topLeftCell, string fieldName)
                int slicerIndex = slicers.Add(pivot, "E2", "Fruit");
                Slicer slicer = slicers[slicerIndex];

                // Optional: customize slicer appearance
                slicer.Caption = "Fruit Filter";
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "SlicerLinkedToPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
