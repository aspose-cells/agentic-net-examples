// Title: Create a dynamic named range using OFFSET formula and sum it in a C# Aspose.Cells workbook
// Common Searches: C# Aspose.Cells how to define a dynamic named range with OFFSET | using OFFSET to create a vertical named range that expands with data in Aspose.Cells | calculate sum of a dynamic named range in Aspose.Cells C# example | add and retrieve RefersTo property of a named range in Aspose.Cells | save workbook with dynamic range to XLSX using Aspose.Cells
// Tags: OFFSET formula for expanding range Aspose.Cells | SUM calculation using named range C# | add named range to Workbook.Names Aspose.Cells | retrieve RefersTo of named range Aspose.Cells | export workbook to XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace DynamicNamedRangeDemo
{
    // The example creates a new workbook, populates column A with sample data, defines a dynamic named range "MyDynamicRange" using an OFFSET formula that adjusts to the number of non‑empty cells, adds the name to the workbook's Names collection, uses the range in a SUM formula, calculates all formulas, outputs the sum and the range's RefersTo address, and finally saves the workbook as DynamicRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // 2. Populate sample data in column A (including a header).
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["A3"].PutValue(20);
                sheet.Cells["A4"].PutValue(30);
                sheet.Cells["A5"].PutValue(40);
                sheet.Cells["A6"].PutValue(50);

                // 3. Define a dynamic named range using the OFFSET formula.
                //    The range starts at A2 (first data cell) and expands vertically
                //    based on the count of non‑empty cells in column A, excluding the header.
                //    OFFSET(reference, rows, cols, height, width)
                //    Height = COUNTA(A:A) - 1 (subtract header)
                //    Width = 1 (single column)
                string dynamicRangeFormula = "=OFFSET(DataSheet!$A$2,0,0,COUNTA(DataSheet!$A:$A)-1,1)";

                // Add the name to the workbook's name collection.
                int nameIndex = workbook.Worksheets.Names.Add("MyDynamicRange");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = dynamicRangeFormula;

                // 4. Use the named range in a formula (e.g., SUM) to verify it works.
                sheet.Cells["B1"].Formula = "=SUM(MyDynamicRange)";

                // 5. Calculate all formulas in the workbook.
                workbook.CalculateFormula();

                // 6. Retrieve the calculated value and display it.
                Console.WriteLine("Sum of dynamic range (MyDynamicRange): " + sheet.Cells["B1"].Value);

                // 7. Demonstrate retrieving the RefersTo property of the named range.
                // Resolve ambiguity between Aspose.Cells.Range and System.Range by fully qualifying.
                Aspose.Cells.Range[] ranges = dynamicName.GetRanges();
                if (ranges.Length > 0)
                {
                    Console.WriteLine("Named range \"MyDynamicRange\" refers to: " + ranges[0].RefersTo);
                }

                // 8. Save the workbook to a file.
                string outputPath = "DynamicRangeDemo.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace: " + ex.StackTrace);
            }
        }
    }
}
