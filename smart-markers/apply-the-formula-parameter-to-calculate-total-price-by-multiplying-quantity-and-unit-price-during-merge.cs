// Title: Merge a DataTable into an Excel ListObject and calculate TotalPrice with a structured‑reference formula using Aspose.Cells WorkbookDesigner (C#)
// Common Searches: how to set a column formula in an Aspose.Cells ListObject before merging data | calculate total price column during smart‑marker merge with Aspose.Cells C# | apply structured reference formula =[Quantity]*[UnitPrice] in Aspose.Cells WorkbookDesigner | merge DataTable into an Excel table and auto‑calculate column values using Aspose.Cells | enable CalculateFormula option in Aspose.Cells WorkbookDesigner for total calculations
// Tags: Aspose.Cells WorkbookDesigner merge DataTable | Aspose.Cells ListObject column formula | structured reference formula Aspose.Cells | calculate column values after merge C# | Excel table total price calculation Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsMergeWithFormula
{
    // The example creates a workbook, adds a ListObject named SalesData with a TotalPrice column, assigns the structured‑reference formula =[ @Quantity ]*[@UnitPrice] to that column, merges a DataTable into the table using WorkbookDesigner, enables CalculateFormula to compute totals automatically, prints the merged rows with calculated totals, and saves the file as MergedWithFormula.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Set up header row for the table
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("UnitPrice");
                sheet.Cells["D1"].PutValue("TotalPrice");

                // 3. Add a ListObject (Excel table) that will hold the data.
                //    The table initially covers only the header row; data will be merged later.
                int tableIndex = sheet.ListObjects.Add(0, 0, 0, 3, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // Use DisplayName instead of Name for compatibility with older versions
                table.DisplayName = "SalesData";
                table.ShowTotals = false; // totals row not needed for this demo

                // 4. Define the formula for the TotalPrice column using structured references.
                //    The column index for TotalPrice is 3 (zero‑based).
                ListColumn totalColumn = table.ListColumns[3];
                totalColumn.Formula = "=[@Quantity]*[@UnitPrice]";

                // 5. Prepare sample data to be merged into the table.
                //    The DataTable name must match the table's DisplayName for automatic binding.
                DataTable dt = new DataTable("SalesData");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("UnitPrice", typeof(double));

                dt.Rows.Add("Apple", 10, 0.5);
                dt.Rows.Add("Banana", 5, 0.3);
                dt.Rows.Add("Orange", 8, 0.7);

                // 6. Use WorkbookDesigner to merge the data into the table.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);
                designer.CalculateFormula = true; // calculate formulas after merging
                designer.Process();

                // 7. Verify that the TotalPrice column has been calculated.
                Console.WriteLine("Merged data with calculated TotalPrice:");
                for (int row = 1; row <= dt.Rows.Count; row++) // data starts at row 2 (index 1)
                {
                    string item = sheet.Cells[row, 0].StringValue;
                    int qty = sheet.Cells[row, 1].IntValue;
                    double price = sheet.Cells[row, 2].DoubleValue;
                    double total = sheet.Cells[row, 3].DoubleValue;
                    Console.WriteLine($"{item}: Quantity={qty}, UnitPrice={price}, TotalPrice={total}");
                }

                // 8. Save the workbook to a file.
                string outputPath = "MergedWithFormula.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
