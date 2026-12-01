// Title: Generate a monthly sales summary workbook with named ranges and SUMIFS using Aspose.Cells in C#
// Common Searches: how to define named ranges and use SUMIFS in Aspose.Cells C# example | C# code to create a sales summary Excel file with SUMIFS and named ranges | Aspose.Cells programmatically calculate monthly sales per region using SUMIFS | sample C# project for aggregating sales data with SUMIFS in Excel via Aspose.Cells | create dynamic reporting workbook with named ranges in Aspose.Cells .NET
// Tags: Aspose.Cells range definition C# | conditional sum formula generation Aspose.Cells | monthly sales aggregation Excel C# | automated reporting workbook generation .NET | programmatic Excel formula calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsNamedRangeSumifsDemo
{
    // The example creates a new workbook, adds a "SalesData" sheet with month, region, and sales columns, defines three named ranges (SalesRange, MonthRange, RegionRange) that point to the respective data columns, and builds a "Summary" sheet. It iterates over each month and region, inserts a SUMIFS formula that references the named ranges to compute total sales per month‑region pair, calculates all formulas, prints the results to the console, and saves the file as MonthlySalesSummary.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // -------------------------------------------------
            // 1. Prepare raw sales data on the first worksheet
            // -------------------------------------------------
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "SalesData";

            // Header row
            dataSheet.Cells["A1"].PutValue("Month");
            dataSheet.Cells["B1"].PutValue("Region");
            dataSheet.Cells["C1"].PutValue("Sales");

            // Sample data (Month, Region, Sales)
            string[,] rawData = new string[,]
            {
                { "Jan", "North", "1200" },
                { "Jan", "South", "850" },
                { "Feb", "North", "1500" },
                { "Feb", "South", "950" },
                { "Mar", "North", "1700" },
                { "Mar", "South", "1100" },
                { "Apr", "North", "1600" },
                { "Apr", "South", "1200" }
            };

            int rows = rawData.GetLength(0);
            for (int i = 0; i < rows; i++)
            {
                int excelRow = i + 2; // Data starts at row 2
                dataSheet.Cells[$"A{excelRow}"].PutValue(rawData[i, 0]);
                dataSheet.Cells[$"B{excelRow}"].PutValue(rawData[i, 1]);
                dataSheet.Cells[$"C{excelRow}"].PutValue(double.Parse(rawData[i, 2]));
            }

            // -------------------------------------------------
            // 2. Define named ranges for each column
            // -------------------------------------------------
            // The range addresses are absolute (e.g., =SalesData!$A$2:$A$9)
            int lastDataRow = rows + 1; // because header occupies row 1

            // Sales column range
            int salesNameIdx = workbook.Worksheets.Names.Add("SalesRange");
            Name salesName = workbook.Worksheets.Names[salesNameIdx];
            salesName.RefersTo = $"=SalesData!$C$2:$C${lastDataRow}";

            // Month column range
            int monthNameIdx = workbook.Worksheets.Names.Add("MonthRange");
            Name monthName = workbook.Worksheets.Names[monthNameIdx];
            monthName.RefersTo = $"=SalesData!$A$2:$A${lastDataRow}";

            // Region column range
            int regionNameIdx = workbook.Worksheets.Names.Add("RegionRange");
            Name regionName = workbook.Worksheets.Names[regionNameIdx];
            regionName.RefersTo = $"=SalesData!$B$2:$B${lastDataRow}";

            // -------------------------------------------------
            // 3. Create a summary sheet that uses SUMIFS
            // -------------------------------------------------
            Worksheet summarySheet = workbook.Worksheets.Add("Summary");
            summarySheet.Cells["A1"].PutValue("Month");
            summarySheet.Cells["B1"].PutValue("Region");
            summarySheet.Cells["C1"].PutValue("Total Sales (SUMIFS)");

            // Define the months and regions we want to report
            string[] months = { "Jan", "Feb", "Mar", "Apr" };
            string[] regions = { "North", "South" };

            int startRow = 2;
            foreach (string month in months)
            {
                foreach (string region in regions)
                {
                    int currentRow = startRow++;
                    summarySheet.Cells[$"A{currentRow}"].PutValue(month);
                    summarySheet.Cells[$"B{currentRow}"].PutValue(region);

                    // Build the SUMIFS formula using the named ranges
                    // =SUMIFS(SalesRange, MonthRange, "Jan", RegionRange, "North")
                    string formula = $"=SUMIFS(SalesRange, MonthRange, \"{month}\", RegionRange, \"{region}\")";
                    summarySheet.Cells[$"C{currentRow}"].Formula = formula;
                }
            }

            // -------------------------------------------------
            // 4. Calculate all formulas
            // -------------------------------------------------
            workbook.CalculateFormula();

            // -------------------------------------------------
            // 5. Output results to console for verification
            // -------------------------------------------------
            Console.WriteLine("Monthly Sales Summary (using SUMIFS and named ranges):");
            for (int r = 2; r < startRow; r++)
            {
                string month = summarySheet.Cells[$"A{r}"].StringValue;
                string region = summarySheet.Cells[$"B{r}"].StringValue;
                double total = summarySheet.Cells[$"C{r}"].DoubleValue;
                Console.WriteLine($"{month} - {region}: {total}");
            }

            // -------------------------------------------------
            // 6. Save the workbook to a file
            // -------------------------------------------------
            string outputPath = "MonthlySalesSummary.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
    }
}
