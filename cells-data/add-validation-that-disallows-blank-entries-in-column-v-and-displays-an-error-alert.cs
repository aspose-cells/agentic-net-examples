// Title: Implement a custom validation in C# with Aspose.Cells to block blank cells in column V and display a stop‑style error alert
// Common Searches: Aspose.Cells C# add custom validation to column V that prevents empty cells | How to configure a stop error alert for blank entries using Aspose.Cells .NET | C# use LEN(TRIM) formula in Aspose.Cells data validation to disallow blanks | Set an input prompt for required field validation in an Excel worksheet with Aspose.Cells | Apply data validation to range V2:V1000 and show error message in Aspose.Cells
// Tags: Aspose.Cells custom validation formula | C# Excel column V data validation | stop style error alert Aspose.Cells | required field input prompt .NET | LEN(TRIM) validation expression

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsValidationDemo
{
    // Demonstrates loading or creating an Excel workbook, defining a validation range for rows 2‑1000 in column V, adding a custom validation with the formula LEN(TRIM(cell))>0 to reject blank entries, configuring a stop‑style error alert and an optional input prompt, and saving the workbook using Aspose.Cells for .NET (C#).
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output workbooks.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook;

            // Load the workbook if it exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                    workbook = CreateNewWorkbook();
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                workbook = CreateNewWorkbook();
            }

            // Get the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the range for column V (zero‑based column index 21).
            const int startRow = 1;   // Row 2 (zero‑based)
            const int endRow = 999;   // Row 1000 (zero‑based)
            const int columnV = 21;   // Column V

            // Create a CellArea for the validation range.
            CellArea area = new CellArea
            {
                StartRow = startRow,
                StartColumn = columnV,
                EndRow = endRow,
                EndColumn = columnV
            };

            // Add validation to the defined area.
            int validationIndex = worksheet.Validations.Add(area);
            Validation validation = worksheet.Validations[validationIndex];

            // Custom formula to disallow blank entries.
            validation.Type = ValidationType.Custom;
            validation.Formula1 = $"LEN(TRIM({CellReference(startRow, columnV)}))>0";

            // Configure the error alert.
            validation.AlertStyle = ValidationAlertType.Stop;
            validation.ShowError = true;
            validation.ErrorTitle = "Blank Entry Not Allowed";
            validation.ErrorMessage = "Please enter a value in this cell. Blank entries are not permitted.";

            // Optional input prompt.
            validation.ShowInput = true;
            validation.InputTitle = "Required Field";
            validation.InputMessage = "Enter a non‑blank value for this field.";

            // Save the workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with validation to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        // Creates a new workbook with a sample header in column V.
        private static Workbook CreateNewWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells["V1"].PutValue("RequiredField");
            return wb;
        }

        /// <param name="row">Zero‑based row index.</param>
        /// <param name="col">Zero‑based column index.</param>
        /// <returns>Cell reference string (e.g., "V2").</returns>
        private static string CellReference(int row, int col)
        {
            // Convert column index to letters.
            string columnLetter = "";
            int dividend = col + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnLetter = Convert.ToChar('A' + modulo) + columnLetter;
                dividend = (dividend - modulo) / 26;
            }

            // Convert row index to 1‑based row number.
            int rowNumber = row + 1;
            return $"{columnLetter}{rowNumber}";
        }
    }
}
