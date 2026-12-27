using System;
using System.Data;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace DynamicDropdownExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare reference data (the source for the dropdown list)
                // ------------------------------------------------------------
                DataTable itemsTable = new DataTable("Items");
                itemsTable.Columns.Add("Name", typeof(string));

                // Add sample items – in a real scenario this could come from a DB, CSV, etc.
                itemsTable.Rows.Add("Apple");
                itemsTable.Rows.Add("Banana");
                itemsTable.Rows.Add("Cherry");
                itemsTable.Rows.Add("Date");
                itemsTable.Rows.Add("Elderberry");

                // ------------------------------------------------------------
                // 2. Create a workbook and add a validation (dropdown) list
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // Header
                sheet.Cells["A1"].PutValue("Select Fruit:");

                // Define the cell area for the validation (cell A2)
                CellArea area = new CellArea
                {
                    StartRow = 1,
                    EndRow = 1,
                    StartColumn = 0,
                    EndColumn = 0
                };

                // Add a validation object for the defined area
                int validationIndex = sheet.Validations.Add(area);
                Validation validation = sheet.Validations[validationIndex];
                validation.Type = ValidationType.List;          // List (dropdown)
                validation.InCellDropDown = true;               // Show the dropdown arrow

                // Populate the dropdown list with the items from the DataTable
                string listValues = string.Join(",", itemsTable.Rows.Cast<DataRow>()
                                            .Select(r => r["Name"].ToString()));
                validation.Formula1 = listValues;               // Comma‑separated list

                // ------------------------------------------------------------
                // 3. Save the result
                // ------------------------------------------------------------
                string outputPath = "DynamicDropdown.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}