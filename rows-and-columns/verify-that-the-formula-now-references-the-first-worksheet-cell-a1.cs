using System;
using Aspose.Cells;

namespace VerifyFormulaReference
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Ensure there are at least two worksheets
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet
                Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");

                // Populate Sheet1 with sample data
                sheet1.Cells["A1"].PutValue("First");
                sheet1.Cells["B1"].PutValue("Second");

                // In Sheet2, set a formula that references Sheet1!B1
                Cell formulaCell = sheet2.Cells["A1"];
                formulaCell.Formula = "='Sheet1'!B1";

                Console.WriteLine("Original formula in Sheet2!A1: " + formulaCell.Formula);

                // Delete column A (index 0) from Sheet1; update references automatically
                // DeleteColumns(columnIndex, totalColumns, updateReference)
                sheet1.Cells.DeleteColumns(0, 1, true);

                // After deletion, the original B column becomes column A.
                string updatedFormula = formulaCell.Formula;

                Console.WriteLine("Updated formula in Sheet2!A1 after deleting Sheet1 column A: " + updatedFormula);

                // Verify that the formula now references Sheet1!A1
                const string expectedFormula = "='Sheet1'!A1";
                if (string.Equals(updatedFormula, expectedFormula, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("Verification succeeded: Formula correctly references Sheet1!A1.");
                }
                else
                {
                    Console.WriteLine($"Verification failed: Expected formula '{expectedFormula}' but found '{updatedFormula}'.");
                }

                // Save the workbook
                workbook.Save("FormulaReferenceVerification.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved as 'FormulaReferenceVerification.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}