// Title: How to update an external workbook link path and recalculate formulas with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change external link datasource path after moving source file | recalculate formulas after updating external workbook reference with Aspose.Cells | programmatically set ExternalLink.DataSource in a .NET workbook | verify formula result when linked workbook location is changed using Aspose.Cells | move linked Excel file and refresh external links in C# Aspose.Cells
// Tags: external link path modification Aspose.Cells | formula recalculation after external link update | Aspose.Cells external workbook reference handling | C# update linked workbook location | validate external link formula outcome

using System;
using System.IO;
using Aspose.Cells;

// The example creates a source workbook, links it from a destination workbook using an external link, moves the source file to a new folder, updates the ExternalLink.DataSource to the new path, modifies the source data, recalculates the destination workbook, and confirms that the formula reflects the updated values.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // Step 1: Create a source workbook with some data and save it.
            // -----------------------------------------------------------------
            string baseDir = Path.GetFullPath("ExternalLinkDemo");
            Directory.CreateDirectory(baseDir);

            string sourceFolder1 = Path.Combine(baseDir, "SourceV1");
            Directory.CreateDirectory(sourceFolder1);
            string sourceFileName = "SourceData.xlsx";
            string sourcePathV1 = Path.Combine(sourceFolder1, sourceFileName);

            using (Workbook sourceWbV1 = new Workbook())
            {
                Worksheet srcSheetV1 = sourceWbV1.Worksheets[0];
                srcSheetV1.Name = "Data";
                srcSheetV1.Cells["A1"].PutValue(5);   // First value
                srcSheetV1.Cells["B1"].PutValue(7);   // Second value
                sourceWbV1.Save(sourcePathV1);
            }

            Console.WriteLine($"Source workbook (v1) created at: {sourcePathV1}");
            Console.WriteLine($"Initial values: A1={5}, B1={7}");
            Console.WriteLine();

            // -----------------------------------------------------------------
            // Step 2: Create a destination workbook that references the source.
            // -----------------------------------------------------------------
            using (Workbook destWb = new Workbook())
            {
                Worksheet destSheet = destWb.Worksheets[0];
                destSheet.Name = "Result";

                // Add external link to the source workbook (using its absolute path)
                destWb.Worksheets.ExternalLinks.Add(sourcePathV1, new string[] { "Data!A1", "Data!B1" });

                // Use the external link in a formula.
                // Correct syntax: =ExternalLink1!SheetName!CellReference
                destSheet.Cells["A1"].Formula = "=ExternalLink1!Data!A1+ExternalLink1!Data!B1";

                // Calculate the formula and display the result.
                destWb.CalculateFormula();
                double resultV1 = destSheet.Cells["A1"].DoubleValue;
                Console.WriteLine("After initial linking:");
                Console.WriteLine($"Formula result (should be 5+7=12): {resultV1}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // Step 3: Move the source workbook to a new location (simulate path change).
                // -----------------------------------------------------------------
                string sourceFolder2 = Path.Combine(baseDir, "SourceV2");
                Directory.CreateDirectory(sourceFolder2);
                string sourcePathV2 = Path.Combine(sourceFolder2, sourceFileName);

                // Copy the original file to the new location.
                File.Copy(sourcePathV1, sourcePathV2, overwrite: true);
                Console.WriteLine($"Source workbook copied to new location: {sourcePathV2}");

                // Update the external link's DataSource to point to the new path.
                ExternalLink externalLink = destWb.Worksheets.ExternalLinks[0];
                Console.WriteLine($"Old external link DataSource: {externalLink.DataSource}");
                externalLink.DataSource = sourcePathV2;
                Console.WriteLine($"Updated external link DataSource: {externalLink.DataSource}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // Step 4: Modify the source workbook at the new location.
                // -----------------------------------------------------------------
                if (File.Exists(sourcePathV2))
                {
                    using (Workbook sourceWbV2 = new Workbook(sourcePathV2))
                    {
                        Worksheet srcSheetV2 = sourceWbV2.Worksheets["Data"];
                        srcSheetV2.Cells["A1"].PutValue(10); // Change first value
                        srcSheetV2.Cells["B1"].PutValue(20); // Change second value
                        sourceWbV2.Save(sourcePathV2);
                    }

                    Console.WriteLine("Source workbook (v2) modified:");
                    Console.WriteLine($"New values: A1={10}, B1={20}");
                    Console.WriteLine();
                }
                else
                {
                    Console.WriteLine($"Error: Source file not found at {sourcePathV2}");
                }

                // -----------------------------------------------------------------
                // Step 5: Recalculate the destination workbook and verify the updated result.
                // -----------------------------------------------------------------
                destWb.CalculateFormula();
                double resultV2 = destSheet.Cells["A1"].DoubleValue;
                Console.WriteLine("After updating source path and data:");
                Console.WriteLine($"Formula result (should be 10+20=30): {resultV2}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // Clean up (optional)
                // -----------------------------------------------------------------
                Console.WriteLine("Verification completed. Press any key to exit.");
                Console.ReadKey();
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
