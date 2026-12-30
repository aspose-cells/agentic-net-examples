using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace UniqueEmailValidator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Use the first worksheet (adjust if needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Column AK is the 37th column (zero‑based index 36)
                const int emailColumnIndex = 36;

                // Determine the last used row in the sheet
                int lastRow = cells.MaxDataRow; // zero‑based
                // Assume the first row (0) contains a header; data starts at row 1
                int dataStartRow = 1;

                // Collect emails and detect duplicates
                var emailSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var duplicateRows = new List<int>();

                for (int row = dataStartRow; row <= lastRow; row++)
                {
                    string email = cells[row, emailColumnIndex].StringValue?.Trim();

                    // Skip empty cells
                    if (string.IsNullOrEmpty(email))
                        continue;

                    // Simple email format check (optional)
                    if (!email.Contains("@"))
                    {
                        Console.WriteLine($"Warning: Row {row + 1} contains an invalid email format \"{email}\".");
                    }

                    // Check for duplicates
                    if (!emailSet.Add(email))
                    {
                        duplicateRows.Add(row);
                    }
                }

                // Report duplicates to console
                if (duplicateRows.Count > 0)
                {
                    Console.WriteLine("Duplicate email addresses found in column AK at rows:");
                    foreach (int dupRow in duplicateRows)
                    {
                        Console.WriteLine($"  Row {dupRow + 1}: {cells[dupRow, emailColumnIndex].StringValue}");
                    }
                }
                else
                {
                    Console.WriteLine("No duplicate email addresses found in column AK.");
                }

                // Add Excel data‑validation rule to enforce uniqueness
                // The rule uses COUNTIF to ensure each email appears only once in the column.
                // Formula works for the first data row (row 2 in Excel terms).
                string firstDataCellAddress = CellsHelper.CellIndexToName(dataStartRow, emailColumnIndex);
                string lastDataCellAddress = CellsHelper.CellIndexToName(lastRow, emailColumnIndex);
                string rangeAddress = $"{firstDataCellAddress}:{lastDataCellAddress}";
                string formula = $"COUNTIF(${rangeAddress},${firstDataCellAddress})=1";

                // Define the validation area (the whole column AK data range)
                CellArea validationArea = new CellArea
                {
                    StartRow = dataStartRow,
                    StartColumn = emailColumnIndex,
                    EndRow = lastRow,
                    EndColumn = emailColumnIndex
                };

                // Add the validation
                ValidationCollection validations = worksheet.Validations;
                int validationIndex = validations.Add(validationArea);
                Validation validation = validations[validationIndex];
                validation.Type = ValidationType.Custom;
                validation.Operator = OperatorType.Equal;
                validation.Formula1 = formula;
                validation.AlertStyle = ValidationAlertType.Stop;
                validation.ErrorTitle = "Duplicate Email";
                validation.ErrorMessage = "The email address entered already exists in column AK. Please provide a unique email.";
                validation.ShowError = true;

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with uniqueness validation applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}