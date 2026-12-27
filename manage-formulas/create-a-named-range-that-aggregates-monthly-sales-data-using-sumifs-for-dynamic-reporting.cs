using System;
using Aspose.Cells;

namespace MonthlySalesReport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the default worksheet
                Workbook workbook = new Workbook();
                Worksheet salesSheet = workbook.Worksheets[0];
                salesSheet.Name = "Sales";

                // Populate header row
                Cells salesCells = salesSheet.Cells;
                salesCells["A1"].PutValue("Date");      // Month
                salesCells["B1"].PutValue("Region");    // Region
                salesCells["C1"].PutValue("Sales");     // Sales amount

                // Sample data: two regions over 12 months
                string[] months = new string[]
                {
                    "Jan","Feb","Mar","Apr","May","Jun",
                    "Jul","Aug","Sep","Oct","Nov","Dec"
                };
                string[] regions = new string[] { "North", "South" };
                Random rnd = new Random();

                int row = 1; // zero‑based index; row 1 is the second row (A2)
                foreach (string month in months)
                {
                    foreach (string region in regions)
                    {
                        salesCells[row, 0].PutValue(month);                     // Date (Month)
                        salesCells[row, 1].PutValue(region);                    // Region
                        salesCells[row, 2].PutValue(rnd.Next(5000, 20001));    // Sales amount
                        row++;
                    }
                }

                // Define named ranges for the data columns
                // Sales!$A$2:$A$25  (Date column)
                // Sales!$B$2:$B$25  (Region column)
                // Sales!$C$2:$C$25  (Sales column)
                // Adjust the end row based on the data count
                int dataEndRow = row; // row index after last data row (zero‑based)
                string dateRangeRef = $"='Sales'!$A$2:$A${dataEndRow}";
                string regionRangeRef = $"='Sales'!$B$2:$B${dataEndRow}";
                string salesRangeRef = $"='Sales'!$C$2:$C${dataEndRow}";

                // Add named ranges to the workbook
                int dateNameIdx = workbook.Worksheets.Names.Add("DateRange");
                Name dateName = workbook.Worksheets.Names[dateNameIdx];
                dateName.RefersTo = dateRangeRef;

                int regionNameIdx = workbook.Worksheets.Names.Add("RegionRange");
                Name regionName = workbook.Worksheets.Names[regionNameIdx];
                regionName.RefersTo = regionRangeRef;

                int salesNameIdx = workbook.Worksheets.Names.Add("SalesRange");
                Name salesName = workbook.Worksheets.Names[salesNameIdx];
                salesName.RefersTo = salesRangeRef;

                // Create a summary worksheet
                Worksheet summarySheet = workbook.Worksheets.Add("Summary");
                Cells summaryCells = summarySheet.Cells;

                // Labels for criteria
                summaryCells["A1"].PutValue("Month");
                summaryCells["B1"].PutValue("Region");
                summaryCells["C1"].PutValue("Total Sales");

                // Input cells for criteria (user can change these values)
                summaryCells["A2"].PutValue("Jan");      // Default month
                summaryCells["B2"].PutValue("North");   // Default region

                // Formula using SUMIFS with named ranges
                // =SUMIFS(SalesRange, DateRange, $A$2, RegionRange, $B$2)
                string sumIfsFormula = "=SUMIFS(SalesRange, DateRange, $A$2, RegionRange, $B$2)";
                summaryCells["C2"].Formula = sumIfsFormula;

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the result to console
                Console.WriteLine("Monthly Sales Report generated successfully.");
                Console.WriteLine($"Criteria -> Month: {summaryCells["A2"].StringValue}, Region: {summaryCells["B2"].StringValue}");
                Console.WriteLine($"Aggregated Sales (SUMIFS): {summaryCells["C2"].Value}");

                // Save the workbook
                string outputPath = "MonthlySalesReport.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}