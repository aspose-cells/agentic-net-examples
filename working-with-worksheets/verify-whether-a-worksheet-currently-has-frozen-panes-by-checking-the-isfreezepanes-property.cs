using System;
using System.IO;
using Aspose.Cells;

namespace VerifyFrozenPanesDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// The program verifies whether the first worksheet of a workbook has frozen panes.
        /// It demonstrates two ways to detect frozen panes:
        ///   1. Using Worksheet.GetFreezedPanes (returns a bool indicating if panes are frozen).
        ///   2. Inspecting Worksheet.PaneState (should be PaneStateType.Frozen when panes are frozen).
        /// If a file path is supplied as the first command‑line argument, that workbook is loaded.
        /// Otherwise a new workbook is created, frozen panes are applied for demonstration,
        /// and the workbook is saved as "DemoWithFrozenPanes.xlsx" in the executable folder.
        /// </summary>
        static void Main(string[] args)
        {
            Workbook workbook = null;
            string workbookPath = string.Empty;

            try
            {
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    // Load the workbook supplied by the user.
                    workbookPath = args[0];
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // No valid file supplied – create a demo workbook and freeze panes.
                    workbook = new Workbook();
                    Worksheet demoSheet = workbook.Worksheets[0];
                    demoSheet.Name = "DemoSheet";

                    // Populate some data so the file is not empty.
                    demoSheet.Cells["A1"].PutValue("Header");
                    demoSheet.Cells["A2"].PutValue("Row 1");
                    demoSheet.Cells["A3"].PutValue("Row 2");
                    demoSheet.Cells["B1"].PutValue("Value");
                    demoSheet.Cells["B2"].PutValue(10);
                    demoSheet.Cells["B3"].PutValue(20);

                    // Freeze the first row and first column (cell C3 = row 2, column 2)
                    demoSheet.FreezePanes(2, 2, 2, 2);
                    Console.WriteLine("Created a demo workbook and applied frozen panes (2 rows, 2 columns).");

                    // Save the demo workbook so the user can inspect it later.
                    workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "DemoWithFrozenPanes.xlsx");
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Demo workbook saved to \"{workbookPath}\".");
                }

                // Work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Inspecting worksheet \"{worksheet.Name}\".");

                // Method 1: GetFreezedPanes – returns true if panes are frozen.
                bool hasFrozenPanes = worksheet.GetFreezedPanes(out int freezeRow, out int freezeColumn,
                                                                out int frozenRows, out int frozenColumns);
                Console.WriteLine($"GetFreezedPanes returned: {hasFrozenPanes}");
                if (hasFrozenPanes)
                {
                    Console.WriteLine($"  Freeze position – Row: {freezeRow}, Column: {freezeColumn}");
                    Console.WriteLine($"  Frozen rows: {frozenRows}, Frozen columns: {frozenColumns}");
                }

                // Method 2: PaneState property – should be PaneStateType.Frozen when frozen.
                PaneStateType paneState = worksheet.PaneState;
                Console.WriteLine($"Worksheet.PaneState = {paneState}");
                bool isFrozenByPaneState = paneState == PaneStateType.Frozen;
                Console.WriteLine($"Is frozen according to PaneState? {isFrozenByPaneState}");

                // Final verdict (both checks should agree, but we report both).
                if (hasFrozenPanes || isFrozenByPaneState)
                {
                    Console.WriteLine("Result: The worksheet has frozen panes.");
                }
                else
                {
                    Console.WriteLine("Result: The worksheet does NOT have frozen panes.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable.
                if (workbook is IDisposable disposableWorkbook)
                {
                    disposableWorkbook.Dispose();
                }
            }
        }
    }
}