// Title: Determine if an Excel worksheet is read‑only protected and infer its protection type with Aspose.Cells for .NET (C#)
// Common Searches: c# Aspose.Cells check if a worksheet is protected | how to detect read‑only worksheet protection using Aspose.Cells | infer Excel sheet protection type from AllowEditing flags in C# | Aspose.Cells example to read worksheet protection flags | determine if worksheet protection is password based with Aspose.Cells
// Tags: Aspose.Cells worksheet protection detection | C# infer worksheet protection type | read‑only worksheet protection Aspose.Cells | Excel sheet protection flags C# | Aspose.Cells IsProtected property usage

using System;
using Aspose.Cells;

namespace WorksheetProtectionCheck
{
    // The sample loads an existing Excel file or creates a temporary workbook, applies full (read‑only) protection with a password, and then examines the first worksheet. It checks the IsProtected flag, determines whether protection is password‑based, reads all Allow* properties from the Protection object, and infers whether the sheet is read‑only or partially protected based on the presence of any editable actions, finally outputting the inferred protection type.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: path to an existing Excel file.
        /// If omitted, a temporary workbook will be created, protected, and examined.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                string workbookPath;

                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    workbookPath = args[0];
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // No valid file supplied – create a demo workbook and protect it
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "DemoSheet";

                    // Fill a few cells so the file is not empty
                    ws.Cells["A1"].PutValue("Sample");
                    ws.Cells["B1"].PutValue(123);
                    ws.Cells["A2"].PutValue(DateTime.Now);

                    // Protect the worksheet with ALL protection (read‑only) and a password
                    ws.Protect(ProtectionType.All, "demoPassword", null);
                    Console.WriteLine("Created a demo workbook and applied read‑only protection.");

                    // Save the demo workbook to a temporary file for inspection (optional)
                    workbookPath = "DemoProtectedWorkbook.xlsx";
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Demo workbook saved as \"{workbookPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Access the first worksheet (or any specific one)
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"\nWorksheet \"{worksheet.Name}\" analysis:");

                // -----------------------------------------------------------------
                // 3. Determine if the worksheet is protected
                // -----------------------------------------------------------------
                bool isProtected = worksheet.IsProtected;
                Console.WriteLine($"IsProtected: {isProtected}");

                if (!isProtected)
                {
                    Console.WriteLine("The worksheet is not protected. No further checks required.");
                    return;
                }

                // -----------------------------------------------------------------
                // 4. Check if protection is password‑based
                // -----------------------------------------------------------------
                Protection protection = worksheet.Protection;
                bool isPasswordProtected = protection.IsProtectedWithPassword;
                Console.WriteLine($"IsProtectedWithPassword: {isPasswordProtected}");

                // -----------------------------------------------------------------
                // 5. Determine the effective protection type (read‑only vs. partial)
                // -----------------------------------------------------------------
                // In Aspose.Cells there is no direct property exposing the ProtectionType
                // used during the Protect call. We infer the type by examining the
                // individual Allow* flags. If all editing‑related flags are false,
                // the sheet behaves as read‑only (only selection allowed).
                bool allowsEditingContent = protection.AllowEditingContent;
                bool allowsEditingObject = protection.AllowEditingObject;
                bool allowsEditingScenario = protection.AllowEditingScenario;
                bool allowsFormattingCell = protection.AllowFormattingCell;
                bool allowsFormattingRow = protection.AllowFormattingRow;
                bool allowsFormattingColumn = protection.AllowFormattingColumn;
                bool allowsInsertingRow = protection.AllowInsertingRow;
                bool allowsInsertingColumn = protection.AllowInsertingColumn;
                bool allowsDeletingRow = protection.AllowDeletingRow;
                bool allowsDeletingColumn = protection.AllowDeletingColumn;
                bool allowsSorting = protection.AllowSorting;
                bool allowsFiltering = protection.AllowFiltering;
                bool allowsUsingPivotTable = protection.AllowUsingPivotTable;

                bool anyEditAllowed =
                    allowsEditingContent ||
                    allowsEditingObject ||
                    allowsEditingScenario ||
                    allowsFormattingCell ||
                    allowsFormattingRow ||
                    allowsFormattingColumn ||
                    allowsInsertingRow ||
                    allowsInsertingColumn ||
                    allowsDeletingRow ||
                    allowsDeletingColumn ||
                    allowsSorting ||
                    allowsFiltering ||
                    allowsUsingPivotTable;

                string inferredProtectionType = anyEditAllowed ? "Partial (some actions allowed)" : "Read‑Only (no editing allowed)";

                Console.WriteLine("\n--- Protection Flags ---");
                Console.WriteLine($"AllowEditingContent      : {allowsEditingContent}");
                Console.WriteLine($"AllowEditingObject       : {allowsEditingObject}");
                Console.WriteLine($"AllowEditingScenario     : {allowsEditingScenario}");
                Console.WriteLine($"AllowFormattingCell      : {allowsFormattingCell}");
                Console.WriteLine($"AllowFormattingRow       : {allowsFormattingRow}");
                Console.WriteLine($"AllowFormattingColumn    : {allowsFormattingColumn}");
                Console.WriteLine($"AllowInsertingRow        : {allowsInsertingRow}");
                Console.WriteLine($"AllowInsertingColumn     : {allowsInsertingColumn}");
                Console.WriteLine($"AllowDeletingRow         : {allowsDeletingRow}");
                Console.WriteLine($"AllowDeletingColumn      : {allowsDeletingColumn}");
                Console.WriteLine($"AllowSorting             : {allowsSorting}");
                Console.WriteLine($"AllowFiltering           : {allowsFiltering}");
                Console.WriteLine($"AllowUsingPivotTable     : {allowsUsingPivotTable}");

                Console.WriteLine($"\nInferred protection type: {inferredProtectionType}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while checking worksheet protection:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
