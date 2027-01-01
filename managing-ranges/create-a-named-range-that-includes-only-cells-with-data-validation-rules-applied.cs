using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CreateValidatedCellsNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output workbook
                string outputPath = "ValidatedCellsNamedRange.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // ------------------------------------------------------------
                // Step 1: Populate sample data and add data validations
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Score");
                for (int i = 2; i <= 10; i++)
                {
                    sheet.Cells[i - 1, 0].PutValue(i - 1); // ID column
                    sheet.Cells[i - 1, 1].PutValue(0);    // Score column (will be validated)
                }

                // Whole number validation (Score between 0 and 100) for B2:B10
                CellArea scoreArea = CellArea.CreateCellArea(1, 1, 9, 1);
                Validation scoreValidation = sheet.Validations[sheet.Validations.Add(scoreArea)];
                scoreValidation.Type = ValidationType.WholeNumber;
                scoreValidation.Operator = OperatorType.Between;
                scoreValidation.Formula1 = "0";
                scoreValidation.Formula2 = "100";
                scoreValidation.InCellDropDown = false;
                scoreValidation.ShowInput = true;
                scoreValidation.ShowError = true;

                // List validation for C2:C10 (allowed categories)
                sheet.Cells["C1"].PutValue("Category");
                for (int i = 2; i <= 10; i++)
                {
                    sheet.Cells[i - 1, 2].PutValue(string.Empty);
                }
                CellArea catArea = CellArea.CreateCellArea(1, 2, 9, 2);
                Validation catValidation = sheet.Validations[sheet.Validations.Add(catArea)];
                catValidation.Type = ValidationType.List;
                catValidation.InCellDropDown = true;
                catValidation.Formula1 = "\"A,B,C\"";
                catValidation.ShowInput = true;
                catValidation.ShowError = true;

                // ------------------------------------------------------------
                // Step 2: Collect all cells that have any validation applied
                // ------------------------------------------------------------
                List<string> validatedRanges = new List<string>();
                ValidationCollection validations = sheet.Validations;

                for (int vIdx = 0; vIdx < validations.Count; vIdx++)
                {
                    Validation validation = validations[vIdx];
                    foreach (CellArea area in validation.Areas)
                    {
                        string startAddress = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
                        string endAddress = CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);
                        string rangeAddress = $"{sheet.Name}!{startAddress}:{endAddress}";
                        validatedRanges.Add(rangeAddress);
                    }
                }

                if (validatedRanges.Count == 0)
                {
                    Console.WriteLine("No cells with data validation were found.");
                    return;
                }

                // ------------------------------------------------------------
                // Step 3: Create a named range that includes only the validated cells
                // ------------------------------------------------------------
                string multiAreaReference = string.Join(",", validatedRanges);

                // Add the named range (use the overload that takes only the name, then set RefersTo)
                int nameIndex = workbook.Worksheets.Names.Add("ValidatedCells");
                Name validatedName = workbook.Worksheets.Names[nameIndex];
                validatedName.RefersTo = multiAreaReference;

                Console.WriteLine("Named range \"ValidatedCells\" created with reference:");
                Console.WriteLine(validatedName.RefersTo);

                // ------------------------------------------------------------
                // Step 4: Save the workbook
                // ------------------------------------------------------------
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}