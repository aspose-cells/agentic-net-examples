using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace DeleteZeroLinkedCheckBoxes
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // You can change these paths as needed or pass them via command‑line arguments.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the collection of check boxes on the current worksheet.
                CheckBoxCollection checkBoxes = sheet.CheckBoxes;

                // Iterate backwards so that removal does not affect the loop index.
                for (int i = checkBoxes.Count - 1; i >= 0; i--)
                {
                    CheckBox cb = checkBoxes[i];

                    // The LinkedCell property is defined in the base Shape class.
                    string linkedCellAddress = cb.LinkedCell;

                    // If the check box is not linked to any cell, skip it.
                    if (string.IsNullOrWhiteSpace(linkedCellAddress))
                        continue;

                    // Retrieve the cell that the check box is linked to.
                    Cell linkedCell;
                    try
                    {
                        linkedCell = sheet.Cells[linkedCellAddress];
                    }
                    catch (Exception)
                    {
                        // Invalid address – skip this check box.
                        continue;
                    }

                    // Determine if the cell's value is numeric zero.
                    bool isZero = false;
                    object cellValue = linkedCell.Value;

                    if (cellValue != null)
                    {
                        // Direct numeric types.
                        if (cellValue is double d && d == 0.0)
                            isZero = true;
                        else if (cellValue is int iVal && iVal == 0)
                            isZero = true;
                        else if (cellValue is long l && l == 0L)
                            isZero = true;
                        else if (cellValue is float f && f == 0f)
                            isZero = true;
                        else if (cellValue is decimal dec && dec == 0m)
                            isZero = true;
                        else if (cellValue is string s && double.TryParse(s, out double parsed) && parsed == 0.0)
                            isZero = true;
                    }

                    // If the linked cell contains zero, delete the check box.
                    if (isZero)
                    {
                        checkBoxes.RemoveAt(i);
                        Console.WriteLine($"Removed CheckBox linked to {linkedCellAddress} on sheet \"{sheet.Name}\" because the cell value is zero.");
                    }
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}