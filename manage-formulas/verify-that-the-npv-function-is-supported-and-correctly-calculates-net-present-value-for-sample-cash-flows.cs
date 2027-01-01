// Title: C# example to verify Aspose.Cells NPV function support and compute net present value for a cash flow series
// Common Searches: how to verify if the NPV function is available in Aspose.Cells for .NET | calculate net present value using the Excel NPV formula with Aspose.Cells in C# | detect #NAME? error when evaluating an NPV formula in Aspose.Cells | compare Aspose.Cells NPV calculation result with a manual NPV computation in C# | save workbook after performing NPV calculation with Aspose.Cells C# example
// Tags: Aspose.Cells NPV function support check | C# net present value calculation using Excel NPV | Aspose.Cells formula error handling | manual NPV verification against Aspose.Cells result | export workbook after NPV computation with Aspose.Cells

using System;
using Aspose.Cells;

namespace NpvVerification
{
    // The sample creates a workbook, writes a discount rate and a series of cash flows (including the initial investment), inserts the Excel NPV formula adjusted for period‑0 cash flow, forces formula calculation, checks for a #NAME? error to confirm NPV support, compares the computed value with a manually calculated NPV within a tolerance, and saves the workbook for visual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Prepare sample data
            // ------------------------------------------------------------
            // Discount rate (10%)
            sheet.Cells["A1"].PutValue("Discount Rate");
            sheet.Cells["B1"].PutValue(0.10); // 10% as decimal

            // Cash flow series (including period 0 investment)
            sheet.Cells["A2"].PutValue("Cash Flow");
            sheet.Cells["A3"].PutValue(-1000); // Period 0 (initial investment)
            sheet.Cells["A4"].PutValue(300);   // Period 1
            sheet.Cells["A5"].PutValue(400);   // Period 2
            sheet.Cells["A6"].PutValue(500);   // Period 3

            // ------------------------------------------------------------
            // Insert NPV formula
            // Excel's NPV function discounts cash flows *after* the first period,
            // so we add the period‑0 cash flow separately.
            // Formula: =NPV(B1, A4:A6) + A3
            // ------------------------------------------------------------
            sheet.Cells["B3"].Formula = "=NPV(B1, A4:A6) + A3";

            // ------------------------------------------------------------
            // Force calculation of all formulas
            // ------------------------------------------------------------
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during formula calculation: " + ex.Message);
                return;
            }

            // ------------------------------------------------------------
            // Retrieve and evaluate the result
            // ------------------------------------------------------------
            Cell resultCell = sheet.Cells["B3"];
            object resultValue = resultCell.Value;

            // Check if the function was recognized (no #NAME? error)
            bool npvSupported = !(resultValue is string str && str.Contains("#NAME?"));

            if (!npvSupported)
            {
                Console.WriteLine("NPV function is NOT supported by the current Aspose.Cells version.");
            }
            else
            {
                Console.WriteLine("NPV function is supported.");
                Console.WriteLine($"Calculated NPV: {resultValue}");

                // For verification, compute the expected NPV manually:
                // NPV = -1000 + 300/(1+0.1)^1 + 400/(1+0.1)^2 + 500/(1+0.1)^3
                double rate = 0.10;
                double[] cashFlows = { -1000, 300, 400, 500 };
                double expected = cashFlows[0];
                for (int i = 1; i < cashFlows.Length; i++)
                {
                    expected += cashFlows[i] / Math.Pow(1 + rate, i);
                }
                Console.WriteLine($"Expected NPV (manual calculation): {expected}");

                // Compare with a tolerance
                double tolerance = 1e-6;
                if (Math.Abs(Convert.ToDouble(resultValue) - expected) <= tolerance)
                {
                    Console.WriteLine("Result matches expected value within tolerance.");
                }
                else
                {
                    Console.WriteLine("Result differs from expected value.");
                }
            }

            // ------------------------------------------------------------
            // Optional: Save the workbook for visual inspection
            // ------------------------------------------------------------
            try
            {
                workbook.Save("NpvVerificationResult.xlsx");
                Console.WriteLine("Workbook saved as NpvVerificationResult.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to save workbook: " + ex.Message);
            }
        }
    }
}
