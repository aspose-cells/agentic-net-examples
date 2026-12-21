// Title: Convert CSV to XLSX and add a list‑type data validation dropdown to column C using Aspose.Cells for .NET (C#)
// Common Searches: C# code to convert a CSV file to XLSX and set a dropdown list validation on a column with Aspose.Cells | How to apply list data validation to column C after loading CSV into a workbook using Aspose.Cells .NET | Aspose.Cells example for adding in‑cell dropdown validation to a range of rows in an exported Excel file | Load CSV with LoadOptions and create data validation list in Aspose.Cells C# tutorial | Restrict values in an Excel column to predefined options when converting from CSV using Aspose.Cells
// Tags: csv to xlsx conversion aspocells c# | aspocells list validation dropdown | worksheet validation collection aspocells | loadoptions csv delimiter aspocells | cellarea range data validation c#

using System;
using System.IO;
using Aspose.Cells;

namespace CsvToXlsxWithValidation
{
    // The sample loads a CSV file into an Aspose.Cells Workbook using LoadOptions, defines a CellArea covering rows 1‑100 of column C, adds a list‑type validation with predefined options (Option1, Option2, Option3) including input and error messages, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input CSV and output XLSX file paths.
            // You can change these paths as needed or pass them via command‑line arguments.
            string csvPath = args.Length > 0 ? args[0] : "input.csv";
            string xlsxPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the CSV file exists.
            if (!File.Exists(csvPath))
            {
                Console.Error.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the CSV file into a Workbook.
                // -----------------------------------------------------------------
                // Aspose.Cells can directly load CSV files. The LoadOptions object
                // allows us to specify the delimiter, encoding, etc., if the defaults
                // are not suitable.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                // Example: if your CSV uses semicolon as delimiter uncomment the line below.
                // loadOptions.CsvSeparator = ';';

                Workbook workbook = new Workbook(csvPath, loadOptions);

                // -----------------------------------------------------------------
                // 2. Add a data‑validation rule to restrict values in a specific column.
                // -----------------------------------------------------------------
                // For this example we restrict values in column C (zero‑based index 2)
                // to a predefined list: "Option1", "Option2", "Option3".
                // The validation will be applied to rows 1‑100 (zero‑based rows 0‑99).
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the area that the validation will cover.
                CellArea validationArea = new CellArea
                {
                    StartRow = 0,      // Row 1
                    EndRow = 99,       // Row 100
                    StartColumn = 2,   // Column C
                    EndColumn = 2      // Column C
                };

                // Add a new validation to the worksheet's ValidationCollection.
                int validationIndex = worksheet.Validations.Add(validationArea);
                Validation validation = worksheet.Validations[validationIndex];

                // Configure the validation as a List type.
                validation.Type = ValidationType.List;
                validation.InCellDropDown = true; // Show dropdown arrow.
                // The list items are supplied as a comma‑separated string.
                validation.Formula1 = "Option1,Option2,Option3";

                // Optional: user‑friendly messages.
                validation.InputTitle = "Select an option";
                validation.InputMessage = "Please choose one of the predefined options.";
                validation.ErrorTitle = "Invalid entry";
                validation.ErrorMessage = "The value you entered is not in the allowed list.";
                validation.ShowInput = true;
                validation.ShowError = true;

                // -----------------------------------------------------------------
                // 3. Save the workbook as XLSX.
                // -----------------------------------------------------------------
                workbook.Save(xlsxPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully converted '{csvPath}' to '{xlsxPath}' and added validation.");
            }
            catch (Exception ex)
            {
                // Output the full exception details – never hide failures.
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
