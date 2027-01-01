// Title: Retrieve and log the address of a dynamic named range (SalesData) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get address of a dynamic named range defined by OFFSET | C# retrieve concrete range(s) from a named range using Name.GetRanges in Aspose.Cells | evaluate dynamic named range formula and print range address with Aspose.Cells .NET | load workbook and list addresses of named range SalesData using Aspose.Cells | Aspose.Cells example to resolve OFFSET based named range to cell addresses
// Tags: resolve named range to concrete Range objects Aspose.Cells | dynamic named range OFFSET formula evaluation | retrieve range address programmatically C# Aspose.Cells | log resolved range addresses .NET | named range RefersTo formula inspection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DynamicNamedRangeDemo
{
    // The example creates a workbook containing a dynamic named range "SalesData" defined with an OFFSET formula, saves it, then loads the workbook, finds the named range, uses the Name.GetRanges method to evaluate the formula into concrete Range objects, and writes each resolved range address along with the original RefersTo formula to the console, handling missing files or names gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "DynamicNamedRangeDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Ensure a workbook with a dynamic named range exists.
                // ------------------------------------------------------------
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook \"{workbookPath}\" not found. Creating a new workbook with a dynamic named range \"SalesData\".");

                    // Create a new workbook and get the first worksheet.
                    Workbook wb = new Workbook();
                    Worksheet ws = wb.Worksheets[0];
                    ws.Name = "Sheet1";

                    // Populate column A with sample data (A1:A5).
                    for (int i = 0; i < 5; i++)
                    {
                        ws.Cells[i, 0].PutValue(i + 1); // Values 1,2,3,4,5
                    }

                    // Define a dynamic named range "SalesData" that expands
                    // automatically based on the number of non‑empty cells in column A.
                    // Formula: =OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)
                    int nameIndex = wb.Worksheets.Names.Add("SalesData");
                    Name salesName = wb.Worksheets.Names[nameIndex];
                    salesName.RefersTo = "=OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)";

                    // Save the workbook for later use.
                    wb.Save(workbookPath);
                    Console.WriteLine($"Workbook created and saved as \"{workbookPath}\".");
                }

                // ------------------------------------------------------------
                // Step 2: Load the workbook and locate the named range.
                // ------------------------------------------------------------
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook \"{workbookPath}\" still not found.");
                    return;
                }

                Workbook workbook = new Workbook(workbookPath);
                Name targetName = null;

                foreach (Name name in workbook.Worksheets.Names)
                {
                    if (string.Equals(name.Text, "SalesData", StringComparison.OrdinalIgnoreCase))
                    {
                        targetName = name;
                        break;
                    }
                }

                if (targetName == null)
                {
                    Console.WriteLine("Error: Named range \"SalesData\" was not found in the workbook.");
                    return;
                }

                // ------------------------------------------------------------
                // Step 3: Retrieve the actual range(s) the name refers to.
                // ------------------------------------------------------------
                // For a dynamic name, GetRanges() evaluates the formula and returns
                // the concrete Range objects that the name currently points to.
                AsposeRange[] evaluatedRanges = targetName.GetRanges();

                if (evaluatedRanges == null || evaluatedRanges.Length == 0)
                {
                    Console.WriteLine("Warning: The named range \"SalesData\" does not resolve to any concrete range.");
                }
                else
                {
                    Console.WriteLine($"Named range \"SalesData\" resolves to {evaluatedRanges.Length} range(s):");
                    for (int i = 0; i < evaluatedRanges.Length; i++)
                    {
                        AsposeRange r = evaluatedRanges[i];
                        Console.WriteLine($"  Range {i + 1} Address: {r.Address}");
                    }
                }

                // Additionally, output the raw RefersTo formula for reference.
                Console.WriteLine($"RefersTo formula for \"SalesData\": {targetName.RefersTo}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
