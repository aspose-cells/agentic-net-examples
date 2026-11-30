// Title: How to create a dynamic named range with an OFFSET formula in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# define dynamic named range using OFFSET and COUNTA | C# add a named range that expands automatically in an Excel workbook with Aspose.Cells | Retrieve the actual address resolved by an OFFSET named range in Aspose.Cells .NET | Use SUM formula with a dynamic named range in Aspose.Cells C# example | Calculate all formulas after adding a dynamic named range in an Aspose.Cells workbook
// Tags: OFFSET formula for dynamic range Aspose.Cells | COUNTA-driven range height Aspose.Cells .NET | programmatic named range creation C# Aspose.Cells | SUM function referencing named range Aspose.Cells | retrieve resolved OFFSET address Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicNamedRangeExample
{
    // The example creates a new Workbook, fills column A with sample numbers, defines a dynamic named range called "DynamicRange" using an OFFSET formula that incorporates COUNTA to adjust its height, assigns the name to the workbook, uses it in a SUM formula, calculates all formulas, prints the computed sum and the actual range address resolved by OFFSET, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate column A with sample numeric data (A2:A6)
                sheet.Cells["A1"].PutValue("Values");
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["A3"].PutValue(20);
                sheet.Cells["A4"].PutValue(30);
                sheet.Cells["A5"].PutValue(40);
                sheet.Cells["A6"].PutValue(50);

                // Define a dynamic named range using OFFSET.
                // Formula: =OFFSET(Data!$A$2,0,0,COUNTA(Data!$A:$A)-1,1)
                string dynamicRangeFormula = "=OFFSET(Data!$A$2,0,0,COUNTA(Data!$A:$A)-1,1)";

                // Add the named range to the workbook
                int nameIndex = workbook.Worksheets.Names.Add("DynamicRange");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = dynamicRangeFormula;

                // Use the named range in a formula (e.g., SUM)
                sheet.Cells["B1"].PutValue("Sum of DynamicRange");
                sheet.Cells["B2"].Formula = "=SUM(DynamicRange)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the calculated sum
                Console.WriteLine("Calculated SUM of DynamicRange: " + sheet.Cells["B2"].Value);

                // Optionally, display the actual address that the OFFSET resolved to
                Aspose.Cells.Range[] ranges = dynamicName.GetRanges();
                if (ranges.Length > 0)
                {
                    Console.WriteLine("OFFSET resolved to range: " + ranges[0].RefersTo);
                }

                // Save the workbook
                string outputPath = "DynamicNamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
