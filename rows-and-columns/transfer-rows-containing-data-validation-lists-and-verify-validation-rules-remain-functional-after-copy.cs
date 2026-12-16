// Title: Copy rows with list‑type data validation between Excel workbooks and verify validation integrity using Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy rows preserving list data validation in C# | how to duplicate Excel rows with dropdown validation using Aspose.Cells .NET | verify data validation after copying worksheet with Aspose.Cells | C# copy worksheet including data validation rules with Aspose.Cells | sample code to copy Excel rows and keep list validation using Aspose.Cells
// Tags: copy rows with data validation Aspose.Cells | list dropdown validation transfer .NET | worksheet copy options preserving validations | data validation integrity check Aspose.Cells | Excel workbook duplication C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsValidationCopyDemo
{
    // The example checks for a source.xlsx file, creates a sample workbook with a list‑type data validation (Option1, Option2, Option3) in cells A1:A5 if the file is missing, loads the source workbook, creates a new destination workbook, copies the entire source worksheet—including rows, cells, formats, and validations—using CopyOptions, enumerates and prints the copied validation details, attempts to set an invalid value in a validated cell to demonstrate that the validation was retained, and finally saves the destination workbook as dest.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for source and destination workbooks
            string sourcePath = "source.xlsx";
            string destPath = "dest.xlsx";

            try
            {
                // Ensure the source workbook exists; if not, create a sample workbook with list validation
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook with data validation...");

                    Workbook sampleWb = new Workbook();
                    Worksheet sampleWs = sampleWb.Worksheets[0];

                    // Define the area for the validation (A1:A5)
                    CellArea validationArea = new CellArea
                    {
                        StartRow = 0,
                        StartColumn = 0,
                        EndRow = 4,
                        EndColumn = 0
                    };

                    // Add a new validation for the defined area
                    int validationIndex = sampleWs.Validations.Add(validationArea);
                    Validation listValidation = sampleWs.Validations[validationIndex];
                    listValidation.Type = ValidationType.List;
                    listValidation.InCellDropDown = true;
                    // The list items are Option1, Option2, Option3
                    listValidation.Formula1 = "\"Option1,Option2,Option3\"";

                    // Populate the cells with a valid value
                    for (int i = 0; i <= 4; i++)
                    {
                        sampleWs.Cells[i, 0].PutValue("Option1");
                    }

                    // Save the sample workbook
                    sampleWb.Save(sourcePath);
                    Console.WriteLine($"Sample workbook saved as \"{sourcePath}\".");
                }

                // Load the source workbook
                Workbook srcWb = new Workbook(sourcePath);
                Worksheet srcWs = srcWb.Worksheets[0];

                // Create a new workbook for the destination
                Workbook destWb = new Workbook();
                Worksheet destWs = destWb.Worksheets[0];

                // Copy the entire source worksheet (including rows, cells, formats, and validations) to the destination worksheet
                srcWs.Copy(destWs, new CopyOptions());
                Console.WriteLine("Worksheet copied successfully.");

                // Verification: enumerate validations in the destination worksheet
                Console.WriteLine("\n--- Validation Verification in Destination Worksheet ---");
                if (destWs.Validations.Count == 0)
                {
                    Console.WriteLine("No validations were copied to the destination worksheet.");
                }
                else
                {
                    foreach (Validation destValidation in destWs.Validations)
                    {
                        Console.WriteLine($"Validation Type: {destValidation.Type}");
                        Console.WriteLine($"In‑Cell DropDown: {destValidation.InCellDropDown}");
                        Console.WriteLine($"Formula1: {destValidation.Formula1}");
                        Console.WriteLine($"Formula2: {destValidation.Formula2}");
                        Console.WriteLine($"Operator: {destValidation.Operator}");
                        Console.WriteLine($"Number of Areas: {destValidation.Areas.Length}");
                        for (int i = 0; i < destValidation.Areas.Length; i++)
                        {
                            CellArea area = destValidation.Areas[i];
                            Console.WriteLine($"  Area {i + 1}: Row {area.StartRow + 1}-{area.EndRow + 1}, Column {area.StartColumn + 1}-{area.EndColumn + 1}");
                        }
                        Console.WriteLine();
                    }
                }

                // Additional functional test: attempt to set an invalid value in a validated cell
                int testRow = 0;      // Row 1 (A1) which has the list validation
                int testColumn = 0;   // Column A
                string invalidValue = "InvalidOption";

                destWs.Cells[testRow, testColumn].PutValue(invalidValue);
                Validation testValidation = destWs.Validations.GetValidationInCell(testRow, testColumn);
                if (testValidation != null && testValidation.Type == ValidationType.List)
                {
                    Console.WriteLine($"Set cell A{testRow + 1} to \"{invalidValue}\". Validation exists and would reject this value in Excel (In‑Cell DropDown = {testValidation.InCellDropDown}).");
                }
                else
                {
                    Console.WriteLine($"Validation not found for cell A{testRow + 1}. This indicates a copy failure.");
                }

                // Save the destination workbook
                destWb.Save(destPath);
                Console.WriteLine($"\nDestination workbook saved as \"{destPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            Console.WriteLine("\nProcess completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
