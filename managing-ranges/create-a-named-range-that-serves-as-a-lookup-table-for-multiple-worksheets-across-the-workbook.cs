using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeLookupDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Create a dedicated worksheet that will hold the lookup table
                // -------------------------------------------------
                Worksheet lookupSheet = workbook.Worksheets[0];
                lookupSheet.Name = "Lookup";

                // Populate the lookup table (e.g., product codes and descriptions)
                // A column: Code, B column: Description
                string[,] lookupData = new string[,]
                {
                    { "P001", "Laptop" },
                    { "P002", "Smartphone" },
                    { "P003", "Tablet" },
                    { "P004", "Monitor" },
                    { "P005", "Keyboard" }
                };

                for (int i = 0; i < lookupData.GetLength(0); i++)
                {
                    lookupSheet.Cells[i, 0].PutValue(lookupData[i, 0]); // Column A
                    lookupSheet.Cells[i, 1].PutValue(lookupData[i, 1]); // Column B
                }

                // -------------------------------------------------
                // 2. Define a named range that refers to the lookup table
                // -------------------------------------------------
                // Add a name to the workbook's Names collection
                int nameIndex = workbook.Worksheets.Names.Add("LookupTable");
                Name lookupName = workbook.Worksheets.Names[nameIndex];

                // The RefersTo string must be a valid Excel range reference, prefixed with '='
                // Here we refer to the whole table (A1:B5) on the "Lookup" sheet
                lookupName.RefersTo = "=Lookup!$A$1:$B$5";

                // Verify that the named range was created correctly
                Aspose.Cells.Range[] namedRanges = lookupName.GetRanges();
                Console.WriteLine("Named range \"LookupTable\" refers to: " + namedRanges[0].RefersTo);

                // -------------------------------------------------
                // 3. Add additional worksheets that will use the named range for lookups
                // -------------------------------------------------
                // Worksheet 1
                Worksheet sheet1 = workbook.Worksheets.Add("Orders");
                sheet1.Cells["A1"].PutValue("Order ID");
                sheet1.Cells["B1"].PutValue("Product Code");
                sheet1.Cells["C1"].PutValue("Product Description (lookup)");

                // Sample order data
                string[] orderIds = { "O1001", "O1002", "O1003", "O1004", "O1005" };
                string[] productCodes = { "P003", "P001", "P005", "P002", "P004" };

                for (int i = 0; i < orderIds.Length; i++)
                {
                    sheet1.Cells[i + 1, 0].PutValue(orderIds[i]);      // Column A
                    sheet1.Cells[i + 1, 1].PutValue(productCodes[i]); // Column B

                    // Use VLOOKUP to fetch description from the named range
                    // Formula: =VLOOKUP(B2, LookupTable, 2, FALSE)
                    string formula = $"=VLOOKUP(B{i + 2}, LookupTable, 2, FALSE)";
                    sheet1.Cells[i + 1, 2].Formula = formula;
                }

                // Worksheet 2 (demonstrate reuse of the same named range)
                Worksheet sheet2 = workbook.Worksheets.Add("Inventory");
                sheet2.Cells["A1"].PutValue("Item Code");
                sheet2.Cells["B1"].PutValue("Item Description (lookup)");

                string[] inventoryCodes = { "P002", "P004", "P001", "P003" };
                for (int i = 0; i < inventoryCodes.Length; i++)
                {
                    sheet2.Cells[i + 1, 0].PutValue(inventoryCodes[i]); // Column A

                    // Formula: =VLOOKUP(A2, LookupTable, 2, FALSE)
                    string formula = $"=VLOOKUP(A{i + 2}, LookupTable, 2, FALSE)";
                    sheet2.Cells[i + 1, 1].Formula = formula;
                }

                // -------------------------------------------------
                // 4. Calculate all formulas in the workbook
                // -------------------------------------------------
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 5. Output some results to the console for verification
                // -------------------------------------------------
                Console.WriteLine("\n--- Orders Sheet Lookup Results ---");
                for (int i = 0; i < orderIds.Length; i++)
                {
                    string orderId = sheet1.Cells[i + 1, 0].StringValue;
                    string code = sheet1.Cells[i + 1, 1].StringValue;
                    string description = sheet1.Cells[i + 1, 2].StringValue;
                    Console.WriteLine($"{orderId}: {code} => {description}");
                }

                Console.WriteLine("\n--- Inventory Sheet Lookup Results ---");
                for (int i = 0; i < inventoryCodes.Length; i++)
                {
                    string code = sheet2.Cells[i + 1, 0].StringValue;
                    string description = sheet2.Cells[i + 1, 1].StringValue;
                    Console.WriteLine($"{code} => {description}");
                }

                // -------------------------------------------------
                // 6. Save the workbook to a file
                // -------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "NamedRangeLookupDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}