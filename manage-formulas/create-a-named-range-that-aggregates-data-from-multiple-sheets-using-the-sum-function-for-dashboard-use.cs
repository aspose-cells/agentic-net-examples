using System;
using Aspose.Cells;

namespace AsposeCellsDashboard
{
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
                // Sheet 1: SalesQ1
                Worksheet sheetQ1 = workbook.Worksheets[0];
                sheetQ1.Name = "SalesQ1";
                sheetQ1.Cells["A1"].PutValue("Product");
                sheetQ1.Cells["B1"].PutValue("Amount");
                sheetQ1.Cells["A2"].PutValue("Widget");
                sheetQ1.Cells["B2"].PutValue(1200);
                sheetQ1.Cells["A3"].PutValue("Gadget");
                sheetQ1.Cells["B3"].PutValue(850);
                sheetQ1.Cells["A4"].PutValue("Doohickey");
                sheetQ1.Cells["B4"].PutValue(430);
                sheetQ1.Cells["A5"].PutValue("Thingamajig");
                sheetQ1.Cells["B5"].PutValue(670);

                // Sheet 2: SalesQ2
                Worksheet sheetQ2 = workbook.Worksheets.Add("SalesQ2");
                sheetQ2.Cells["A1"].PutValue("Product");
                sheetQ2.Cells["B1"].PutValue("Amount");
                sheetQ2.Cells["A2"].PutValue("Widget");
                sheetQ2.Cells["B2"].PutValue(1500);
                sheetQ2.Cells["A3"].PutValue("Gadget");
                sheetQ2.Cells["B3"].PutValue(920);
                sheetQ2.Cells["A4"].PutValue("Doohickey");
                sheetQ2.Cells["B4"].PutValue(510);
                sheetQ2.Cells["A5"].PutValue("Thingamajig");
                sheetQ2.Cells["B5"].PutValue(780);

                // -------------------------------------------------
                // 2. Define a named range that references both data areas
                // -------------------------------------------------
                // The name will refer to the two ranges on SalesQ1 and SalesQ2.
                // Note: The RefersTo string must start with '='.
                int nameIndex = workbook.Worksheets.Names.Add("AllSales");
                Name allSalesName = workbook.Worksheets.Names[nameIndex];
                allSalesName.RefersTo = "=SalesQ1!$B$2:$B$5,SalesQ2!$B$2:$B$5";

                // -------------------------------------------------
                // 3. Create a dashboard sheet that uses the named range
                // -------------------------------------------------
                Worksheet dashboard = workbook.Worksheets.Add("Dashboard");
                dashboard.Cells["A1"].PutValue("Total Sales (Q1 + Q2)");
                // Use SUM on the named range
                dashboard.Cells["B1"].Formula = "=SUM(AllSales)";

                // -------------------------------------------------
                // 4. Calculate formulas and display the result
                // -------------------------------------------------
                workbook.CalculateFormula();

                double totalSales = dashboard.Cells["B1"].DoubleValue;
                Console.WriteLine("Aggregated Total Sales across Q1 and Q2: " + totalSales);

                // -------------------------------------------------
                // 5. Save the workbook for verification
                // -------------------------------------------------
                string outputPath = "Dashboard.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}