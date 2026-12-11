// Title: Copy a named range from one worksheet to another and retain its name with Aspose.Cells for .NET (C#)
// Common Searches: how to copy a named range to another sheet using Aspose.Cells C# | preserve worksheet‑scoped named range name when duplicating range in Aspose.Cells | Aspose.Cells C# example for copying range data and formatting to a different worksheet | assign same name to a copied range in Aspose.Cells workbook | list all named ranges in a workbook with Aspose.Cells .NET
// Tags: duplicate range data Aspose.Cells C# | worksheet scoped named range Aspose.Cells | assign name to duplicated range Aspose.Cells | enumerate workbook named ranges Aspose.Cells | save workbook xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeCopyDemo
{
    // Alias to avoid conflict with System.Range introduced in C# 8.0
    using AsposeRange = Aspose.Cells.Range;

    // The sample creates a workbook, adds a source sheet with data, defines a worksheet‑scoped named range "MyRange" on A1:B3, adds a target sheet, duplicates the source range to C1:D3, reassigns the same name to the new range, enumerates all named ranges in the workbook, and saves the result as NamedRangeCopyResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------- Source Worksheet --------------------
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "Source";

                // Populate some data in the source sheet
                sourceSheet.Cells["A1"].PutValue("Header1");
                sourceSheet.Cells["B1"].PutValue("Header2");
                sourceSheet.Cells["A2"].PutValue(10);
                sourceSheet.Cells["B2"].PutValue(20);
                sourceSheet.Cells["A3"].PutValue(30);
                sourceSheet.Cells["B3"].PutValue(40);

                // Create a named range on the source sheet (A1:B3)
                AsposeRange sourceRange = sourceSheet.Cells.CreateRange("A1:B3");
                sourceRange.Name = "MyRange";

                Console.WriteLine($"Created named range '{sourceRange.Name}' with address {sourceRange.Address} on sheet '{sourceSheet.Name}'.");

                // -------------------- Target Worksheet --------------------
                // Add a new worksheet to act as the destination
                int targetIndex = workbook.Worksheets.Add();
                Worksheet targetSheet = workbook.Worksheets[targetIndex];
                targetSheet.Name = "Target";

                // Define where the range will be copied to (e.g., C1:D3)
                AsposeRange targetRange = targetSheet.Cells.CreateRange("C1:D3");

                // Copy the source range data, formatting, etc. to the target range
                targetRange.Copy(sourceRange);
                Console.WriteLine($"Copied data from '{sourceRange.Address}' to '{targetRange.Address}'.");

                // Preserve the name on the target sheet.
                // Excel allows the same name to exist with worksheet scope, so we set the same name.
                // This creates a worksheet‑scoped named range on the target sheet.
                targetRange.Name = sourceRange.Name;
                Console.WriteLine($"Assigned name '{targetRange.Name}' to target range with address {targetRange.Address}.");

                // Verify that both named ranges exist
                AsposeRange[] allNamedRanges = workbook.Worksheets.GetNamedRanges();
                Console.WriteLine($"Total named ranges in workbook: {allNamedRanges.Length}");
                foreach (AsposeRange nr in allNamedRanges)
                {
                    Console.WriteLine($" - Name: {nr.Name}, Address: {nr.Address}, Worksheet: {nr.Worksheet.Name}");
                }

                // Save the workbook to disk
                string outputPath = "NamedRangeCopyResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
