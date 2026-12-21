// Title: Clone an Excel workbook and ensure all named ranges are retained using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# clone workbook preserving named ranges | how to verify named ranges after copying a workbook with Aspose.Cells | compare original and cloned named ranges in Aspose.Cells .NET | C# code to copy Excel file and keep named range definitions using Aspose | check named range count after workbook copy Aspose.Cells
// Tags: Aspose.Cells workbook cloning with named range retention | GetNamedRanges method usage Aspose.Cells | named range reference comparison C# | verify named range count after workbook copy | copy Excel workbook while keeping named ranges .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace CloneWorkbookNamedRangesDemo
{
    // The example creates a workbook, defines several named ranges, clones the workbook with the Copy method, retrieves named ranges from both the original and the clone via GetNamedRanges, converts them to dictionaries of name‑to‑reference, and then compares counts and RefersTo strings to confirm that every named range is preserved in the cloned workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create the original workbook and add named ranges
                // ------------------------------------------------------------
                Workbook original = new Workbook();

                // Populate some data in the first worksheet
                Worksheet ws = original.Worksheets[0];
                ws.Name = "DataSheet";

                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Price");
                ws.Cells["A2"].PutValue("Laptop");
                ws.Cells["B2"].PutValue(1200);
                ws.Cells["A3"].PutValue("Phone");
                ws.Cells["B3"].PutValue(800);

                // Create a few named ranges
                ws.Cells.CreateRange("A1:B1").Name = "HeaderRange";
                ws.Cells.CreateRange("A2:B3").Name = "DataRange";
                ws.Cells.CreateRange("B2").Name = "PriceCell";

                // Save the original workbook (optional, for visual verification)
                string originalPath = "OriginalWorkbook.xlsx";
                original.Save(originalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalPath}'.");

                // ------------------------------------------------------------
                // 2. Clone the workbook
                // ------------------------------------------------------------
                Workbook clone = new Workbook();          // empty workbook
                clone.Copy(original);                    // copies all content, including named ranges

                // Save the cloned workbook (optional)
                string clonePath = "ClonedWorkbook.xlsx";
                clone.Save(clonePath, SaveFormat.Xlsx);
                Console.WriteLine($"Cloned workbook saved to '{clonePath}'.");

                // ------------------------------------------------------------
                // 3. Retrieve named ranges from both workbooks
                // ------------------------------------------------------------
                AsposeRange[] originalRanges = original.Worksheets.GetNamedRanges();
                AsposeRange[] clonedRanges = clone.Worksheets.GetNamedRanges();

                // Helper to convert to dictionary for easy comparison
                Dictionary<string, string> ToDictionary(AsposeRange[] ranges)
                {
                    var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    if (ranges != null)
                    {
                        foreach (var r in ranges)
                        {
                            // Guard against null or empty names
                            if (!string.IsNullOrEmpty(r.Name))
                            {
                                dict[r.Name] = r.RefersTo; // RefersTo contains the formula like =Sheet1!$A$1:$B$1
                            }
                        }
                    }
                    return dict;
                }

                var originalDict = ToDictionary(originalRanges);
                var clonedDict = ToDictionary(clonedRanges);

                // ------------------------------------------------------------
                // 4. Verify that all named ranges are preserved
                // ------------------------------------------------------------
                bool success = true;

                // Check count
                if (originalDict.Count != clonedDict.Count)
                {
                    Console.WriteLine($"Mismatch in named range count. Original: {originalDict.Count}, Clone: {clonedDict.Count}");
                    success = false;
                }

                // Check each named range
                foreach (var kvp in originalDict)
                {
                    string name = kvp.Key;
                    string originalRef = kvp.Value;

                    if (!clonedDict.TryGetValue(name, out string clonedRef))
                    {
                        Console.WriteLine($"Named range '{name}' is missing in the cloned workbook.");
                        success = false;
                        continue;
                    }

                    if (!string.Equals(originalRef, clonedRef, StringComparison.OrdinalIgnoreCase))
                    {
                        Console.WriteLine($"Named range '{name}' refers to different addresses.");
                        Console.WriteLine($"  Original: {originalRef}");
                        Console.WriteLine($"  Clone   : {clonedRef}");
                        success = false;
                    }
                }

                if (success)
                {
                    Console.WriteLine("All named ranges have been successfully preserved in the cloned workbook.");
                }
                else
                {
                    Console.WriteLine("One or more named ranges were not correctly cloned. See messages above.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
