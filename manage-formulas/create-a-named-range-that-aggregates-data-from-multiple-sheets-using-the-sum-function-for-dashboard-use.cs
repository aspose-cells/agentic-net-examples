// Title: Define a named range that sums sales data from multiple worksheets and use it on a dashboard with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create a named range that sums values from two worksheets | Reference a named range in a dashboard sheet formula using Aspose.Cells | Aggregate sales data across multiple sheets with SUM and named range in Aspose.Cells | Calculate all formulas after adding a named range in an Aspose.Cells workbook | Save an XLSX file after defining a cross‑sheet named range with Aspose.Cells
// Tags: named range SUM definition Aspose.Cells | cross‑sheet data aggregation Aspose.Cells | named range reference on dashboard sheet Aspose.Cells | workbook formula calculation Aspose.Cells | export workbook to XLSX after aggregation Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsDashboardDemo
{
    // The example creates a workbook with Sheet1, Sheet2, and a Dashboard sheet, populates sales data, defines a named range "TotalSales" using a SUM formula that spans both data sheets, inserts the =TotalSales formula on the Dashboard, calculates all formulas, prints the aggregated total, and saves the result as DashboardAggregated.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare source worksheets with sample data
                // -------------------------------------------------
                // Ensure we have at least three worksheets: Sheet1, Sheet2, Dashboard
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");
                Worksheet dashboard = workbook.Worksheets.Add("Dashboard");

                // Populate Sheet1!B2:B5
                sheet1.Cells["A1"].PutValue("Item");
                sheet1.Cells["B1"].PutValue("Sales");
                sheet1.Cells["A2"].PutValue("Product A");
                sheet1.Cells["B2"].PutValue(1200);
                sheet1.Cells["A3"].PutValue("Product B");
                sheet1.Cells["B3"].PutValue(850);
                sheet1.Cells["A4"].PutValue("Product C");
                sheet1.Cells["B4"].PutValue(430);
                sheet1.Cells["A5"].PutValue("Product D");
                sheet1.Cells["B5"].PutValue(670);

                // Populate Sheet2!B2:B5
                sheet2.Cells["A1"].PutValue("Item");
                sheet2.Cells["B1"].PutValue("Sales");
                sheet2.Cells["A2"].PutValue("Service X");
                sheet2.Cells["B2"].PutValue(1500);
                sheet2.Cells["A3"].PutValue("Service Y");
                sheet2.Cells["B3"].PutValue(950);
                sheet2.Cells["A4"].PutValue("Service Z");
                sheet2.Cells["B4"].PutValue(720);
                sheet2.Cells["A5"].PutValue("Service W");
                sheet2.Cells["B5"].PutValue(310);

                // -------------------------------------------------
                // 2. Create a named range that aggregates data from both sheets using SUM
                // -------------------------------------------------
                // Add a new name to the workbook's name collection
                int nameIndex = workbook.Worksheets.Names.Add("TotalSales");
                Name totalSalesName = workbook.Worksheets.Names[nameIndex];

                // Define the RefersTo formula. It must start with '='.
                // The formula sums the same range across both sheets.
                totalSalesName.RefersTo = "=SUM(Sheet1!$B$2:$B$5,Sheet2!$B$2:$B$5)";

                // -------------------------------------------------
                // 3. Use the named range on the Dashboard sheet
                // -------------------------------------------------
                dashboard.Cells["A1"].PutValue("Aggregated Sales (Dashboard)");
                // Place the formula that references the named range
                dashboard.Cells["B1"].Formula = "=TotalSales";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve the calculated value
                object aggregatedValue = dashboard.Cells["B1"].Value;
                Console.WriteLine($"Aggregated Sales (using named range 'TotalSales'): {aggregatedValue}");

                // -------------------------------------------------
                // 4. Save the workbook to verify the result
                // -------------------------------------------------
                string outputPath = "DashboardAggregated.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
