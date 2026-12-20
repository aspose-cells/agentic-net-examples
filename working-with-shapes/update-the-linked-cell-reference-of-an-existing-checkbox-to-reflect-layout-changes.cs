// Title: Update the LinkedCell of an existing CheckBox in an Excel worksheet with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change linked cell of a CheckBox in an existing workbook | programmatically set CheckBox LinkedCell to a new address using Aspose.Cells | how to modify Excel form control cell reference after layout shift in C# | update CheckBox linked cell from $B$2 to $C$3 with Aspose.Cells API | C# code to relocate CheckBox linked cell in an Excel file using Aspose.Cells
// Tags: Aspose.Cells update CheckBox linked cell | C# modify Excel form control reference | set CheckBox LinkedCell property Aspose.Cells | adjust Excel CheckBox cell binding after layout change | Aspose.Cells change form control linked cell address

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UpdateCheckBoxLinkedCell
{
    // The example loads an existing workbook, accesses the first CheckBox, displays its current LinkedCell, updates the LinkedCell to a new address (e.g., $C$3) to reflect layout changes, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output workbooks
            string inputPath = "CheckBoxDemo.xlsx";
            string outputPath = "CheckBoxUpdated.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Ensure a workbook with a CheckBox exists.
                // If the input file does not exist, create a simple workbook,
                // add a CheckBox, link it to cell B2 and save it.
                // ------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with a CheckBox.");

                    Workbook wbCreate = new Workbook();
                    Worksheet wsCreate = wbCreate.Worksheets[0];

                    // Add a CheckBox at row 1, column 1 (zero‑based indexes)
                    // Height = 20 pixels, Width = 100 pixels
                    int cbIndex = wsCreate.CheckBoxes.Add(1, 1, 20, 100);
                    CheckBox cb = wsCreate.CheckBoxes[cbIndex];

                    // Initial linked cell is B2 (zero‑based row 1, column 1)
                    cb.LinkedCell = "$B$2";

                    // Use the correct property to set the checked state
                    cb.Value = true;

                    cb.Text = "Sample CheckBox";

                    // Save the workbook for later processing
                    wbCreate.Save(inputPath);
                    Console.WriteLine($"Created workbook \"{inputPath}\" with a CheckBox linked to $B$2.");
                }

                // ------------------------------------------------------------
                // Step 2: Load the workbook that contains the existing CheckBox.
                // ------------------------------------------------------------
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Step 3: Locate the CheckBox to be updated.
                // For demonstration we use the first CheckBox in the collection.
                // ------------------------------------------------------------
                if (worksheet.CheckBoxes.Count == 0)
                {
                    Console.WriteLine("No CheckBox controls found in the worksheet. Exiting.");
                    return;
                }

                CheckBox checkBox = worksheet.CheckBoxes[0];

                // ------------------------------------------------------------
                // Step 4: Display the current LinkedCell value.
                // ------------------------------------------------------------
                Console.WriteLine($"Current LinkedCell of CheckBox: {checkBox.LinkedCell}");

                // ------------------------------------------------------------
                // Step 5: Update the LinkedCell reference.
                // Assume layout changes require the linked cell to move to C3.
                // ------------------------------------------------------------
                string newLinkedCell = "$C$3";
                checkBox.LinkedCell = newLinkedCell;
                Console.WriteLine($"LinkedCell updated to: {checkBox.LinkedCell}");

                // ------------------------------------------------------------
                // Step 6: Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated CheckBox at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
