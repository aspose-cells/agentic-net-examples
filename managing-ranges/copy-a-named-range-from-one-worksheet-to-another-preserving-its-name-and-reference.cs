// Title: Copy a named range to another worksheet and retain its name using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy named range to a different worksheet while keeping the same name | How to move a named range between sheets in a workbook using Aspose.Cells for .NET | Preserve named range reference after copying to another sheet with Aspose.Cells | Aspose.Cells GetRangeByName example for copying range data to another sheet | Rename named range after copying to avoid duplicate names in Aspose.Cells
// Tags: copy named range between worksheets Aspose.Cells | preserve named range name after copy .NET | GetRangeByName usage Aspose.Cells | range.Copy method with formatting Aspose.Cells | rename workbook named range to avoid duplicates Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace CopyNamedRangeDemo
{
    // The example creates a workbook, defines a named range on a source sheet, copies its contents to an identical range on a destination sheet, removes the original name from the workbook's global name collection, reassigns the same name to the destination range, verifies the name now points to the new sheet, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with a default worksheet
                Workbook workbook = new Workbook();

                // Configure source worksheet
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Add destination worksheet
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "DestinationSheet";

                // Populate source sheet with sample data
                sourceSheet.Cells["A1"].PutValue("Item");
                sourceSheet.Cells["B1"].PutValue("Quantity");
                sourceSheet.Cells["A2"].PutValue("Apple");
                sourceSheet.Cells["B2"].PutValue(10);
                sourceSheet.Cells["A3"].PutValue("Orange");
                sourceSheet.Cells["B3"].PutValue(20);

                // Define a named range on the source worksheet (A1:B3)
                const string rangeName = "MyRange";
                AsposeRange sourceRange = sourceSheet.Cells.CreateRange("A1:B3");
                sourceRange.Name = rangeName;
                Console.WriteLine($"Created named range '{rangeName}' on sheet '{sourceSheet.Name}' with address {sourceRange.Address}");

                // Retrieve the named range via the workbook (demonstrates GetRangeByName)
                AsposeRange retrievedSourceRange = workbook.Worksheets.GetRangeByName(rangeName);
                if (retrievedSourceRange == null)
                {
                    Console.WriteLine("Failed to retrieve the named range from the workbook.");
                    return;
                }

                // Create an equivalent range on the destination worksheet
                AsposeRange destRange = destSheet.Cells.CreateRange("A1:B3");

                // Copy the contents (values, formulas, formatting, etc.) from source to destination
                retrievedSourceRange.Copy(destRange);
                Console.WriteLine($"Copied data from source range {retrievedSourceRange.Address} to destination range {destRange.Address}");

                // Preserve the name on the destination range.
                // Aspose.Cells does not allow two global ranges with the same name.
                // Therefore, we first remove the name from the workbook, then assign it to the destination.
                try
                {
                    // Remove the name from the workbook's named range collection
                    workbook.Worksheets.Names.Remove(rangeName);
                    Console.WriteLine($"Removed name '{rangeName}' from source range.");

                    // Assign the same name to the destination range
                    destRange.Name = rangeName;
                    Console.WriteLine($"Assigned name '{rangeName}' to destination range with address {destRange.Address}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while renaming ranges: {ex.Message}");
                }

                // Verify that the named range now points to the destination range
                AsposeRange finalNamedRange = workbook.Worksheets.GetRangeByName(rangeName);
                if (finalNamedRange != null && finalNamedRange.Worksheet.Name == destSheet.Name)
                {
                    Console.WriteLine($"Verification succeeded: Named range '{rangeName}' now refers to sheet '{finalNamedRange.Worksheet.Name}' at address {finalNamedRange.Address}");
                }
                else
                {
                    Console.WriteLine($"Verification failed: Named range '{rangeName}' does not refer to the expected destination.");
                }

                // Save the workbook to disk
                string outputPath = "CopyNamedRangeResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
