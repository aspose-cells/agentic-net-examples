using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // -------------------- Import first table (Sales) --------------------
        Worksheet salesSheet = workbook.Worksheets[workbook.Worksheets.Add()];
        salesSheet.Name = "Sales";

        // Sample sales data: Product, Quantity, Price
        string[,] salesData = new string[,]
        {
            {"Product", "Quantity", "Price"},
            {"A", "10", "5"},
            {"B", "7", "8"},
            {"C", "12", "3"}
        };

        // Populate the Sales worksheet with the data
        for (int i = 0; i < salesData.GetLength(0); i++)
        {
            for (int j = 0; j < salesData.GetLength(1); j++)
            {
                salesSheet.Cells[i, j].PutValue(salesData[i, j]);
            }
        }

        // -------------------- Import second table (Purchases) --------------------
        Worksheet purchasesSheet = workbook.Worksheets[workbook.Worksheets.Add()];
        purchasesSheet.Name = "Purchases";

        // Sample purchases data: Item, Quantity, Cost
        string[,] purchasesData = new string[,]
        {
            {"Item", "Quantity", "Cost"},
            {"X", "5", "20"},
            {"Y", "8", "15"},
            {"Z", "3", "30"}
        };

        // Populate the Purchases worksheet with the data
        for (int i = 0; i < purchasesData.GetLength(0); i++)
        {
            for (int j = 0; j < purchasesData.GetLength(1); j++)
            {
                purchasesSheet.Cells[i, j].PutValue(purchasesData[i, j]);
            }
        }

        // -------------------- Create Summary sheet --------------------
        Worksheet summarySheet = workbook.Worksheets[workbook.Worksheets.Add()];
        summarySheet.Name = "Summary";

        // Header row for the summary
        summarySheet.Cells["A1"].PutValue("Source");
        summarySheet.Cells["B1"].PutValue("Total Amount");

        // ----- Sales total calculation -----
        // Add a helper column "LineTotal" in Sales sheet (Quantity * Price)
        salesSheet.Cells["D1"].PutValue("LineTotal");
        int salesRows = salesData.GetLength(0);
        for (int r = 1; r < salesRows; r++) // start from row 2 (index 1)
        {
            // Formula: =B{row}*C{row}
            string formula = $"=B{r + 1}*C{r + 1}";
            salesSheet.Cells[r, 3].Formula = formula; // column D (index 3)
        }
        // Sum of line totals for Sales
        string salesTotalFormula = $"=SUM(D2:D{salesRows})";
        summarySheet.Cells["A2"].PutValue("Sales");
        summarySheet.Cells["B2"].Formula = salesTotalFormula;

        // ----- Purchases total calculation -----
        // Add a helper column "LineTotal" in Purchases sheet (Quantity * Cost)
        purchasesSheet.Cells["D1"].PutValue("LineTotal");
        int purchasesRows = purchasesData.GetLength(0);
        for (int r = 1; r < purchasesRows; r++)
        {
            string formula = $"=B{r + 1}*C{r + 1}";
            purchasesSheet.Cells[r, 3].Formula = formula;
        }
        // Sum of line totals for Purchases
        string purchasesTotalFormula = $"=SUM(D2:D{purchasesRows})";
        summarySheet.Cells["A3"].PutValue("Purchases");
        summarySheet.Cells["B3"].Formula = purchasesTotalFormula;

        // Auto-fit columns for better readability
        salesSheet.AutoFitColumns();
        purchasesSheet.AutoFitColumns();
        summarySheet.AutoFitColumns();

        // Save the workbook to a file
        workbook.Save("Report.xlsx");
    }
}