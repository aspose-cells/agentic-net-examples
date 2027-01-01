// Title: Use Aspose.Cells Smart Markers with the Formula property to calculate cumulative totals from a DataTable in C#
// Common Searches: aspnet calculate running total in Excel using smart markers formula Aspose.Cells | c# bind DataTable to WorkbookDesigner and generate cumulative sum column with smart markers | how to use {row} placeholder in Aspose.Cells formula smart marker for cumulative totals | Aspose.Cells smart markers cumulative sum example with DataTable source | generate Excel report with cumulative amount column using Aspose.Cells smart markers C#
// Tags: Aspose.Cells smart markers cumulative sum | WorkbookDesigner bind DataTable C# | Formula smart marker row placeholder | Excel running total generation Aspose.Cells | Calculate formulas after smart marker processing

using System;
using System.Data;
using Aspose.Cells;

// The example creates a DataTable containing dates and amounts, builds an Excel template with smart markers for Date and Amount, and adds a Formula smart marker "=SUM($B$2:B{row})" to compute a cumulative total per row. The DataTable is bound to a WorkbookDesigner, smart markers are processed to expand rows, formulas are calculated, and the workbook is saved as CumulativeTotals.xlsx. The console prints the resulting rows showing date, amount, and cumulative total.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare sample financial data in a DataTable
            DataTable financialTable = new DataTable("FinancialData");
            financialTable.Columns.Add("Date", typeof(DateTime));
            financialTable.Columns.Add("Amount", typeof(double));

            financialTable.Rows.Add(new DateTime(2023, 1, 1), 1200.50);
            financialTable.Rows.Add(new DateTime(2023, 1, 5), 850.75);
            financialTable.Rows.Add(new DateTime(2023, 1, 12), 430.00);
            financialTable.Rows.Add(new DateTime(2023, 1, 20), 1025.30);
            financialTable.Rows.Add(new DateTime(2023, 1, 28), 760.20);

            // 2. Create a new workbook that will serve as the template
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Report";

            // 3. Build the template layout with smart markers
            // Header row
            sheet.Cells["A1"].PutValue("Date");
            sheet.Cells["B1"].PutValue("Amount");
            sheet.Cells["C1"].PutValue("Cumulative Total");

            // Row 2 – first data row (smart markers)
            // Smart marker for Date column
            sheet.Cells["A2"].PutValue("&=FinancialData.Date");
            // Smart marker for Amount column
            sheet.Cells["B2"].PutValue("&=FinancialData.Amount");
            // Formula smart marker for cumulative total.
            // {row} will be replaced by the actual row number during processing.
            // The formula sums from the first data row (B2) down to the current row.
            sheet.Cells["C2"].Formula = "=SUM($B$2:B{row})";

            // 4. Set up WorkbookDesigner to process smart markers
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            // Bind the DataTable to the designer. The name used here ("FinancialData")
            // must match the prefix used in the smart markers.
            designer.SetDataSource(financialTable);
            // Process the smart markers – this will expand the rows and keep the formula.
            designer.Process();

            // 5. After processing, calculate all formulas so that cumulative totals are evaluated.
            workbook.CalculateFormula();

            // 6. Save the resulting workbook
            string outputPath = "CumulativeTotals.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");

            // 7. Optional: display the resulting data in the console
            Console.WriteLine("\nResulting rows:");
            Cells cells = sheet.Cells;
            int lastRow = cells.MaxDataRow; // zero‑based index of the last row with data
            for (int row = 1; row <= lastRow; row++) // start from row 2 (index 1) to skip header
            {
                string dateStr = cells[row, 0].StringValue;
                string amountStr = cells[row, 1].StringValue;
                string cumulativeStr = cells[row, 2].StringValue;
                Console.WriteLine($"{dateStr}\t{amountStr}\t{cumulativeStr}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
