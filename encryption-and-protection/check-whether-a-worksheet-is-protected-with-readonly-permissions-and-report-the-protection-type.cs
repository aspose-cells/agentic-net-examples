// Title: How to detect read‑only protection on an Excel worksheet and determine its protection type using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells check if worksheet is read‑only protected | Determine worksheet protection type with Aspose.Cells .NET | Identify password‑protected Excel sheet using Aspose.Cells API | Infer read‑only sheet protection from AllowEditing flags in Aspose.Cells | Programmatically verify Excel worksheet protection status in C#
// Tags: Worksheet.IsProtected check Aspose.Cells | Protection.AllowEditing flags evaluation | read‑only worksheet detection Aspose.Cells | password protection detection Aspose.Cells | infer protection type Aspose.Cells .NET

using System;
using Aspose.Cells;

namespace WorksheetProtectionCheck
{
    // The example loads a workbook (or creates one with read‑only protection), checks the first worksheet's IsProtected flag, accesses its Protection object, evaluates all AllowEditing* properties to infer whether the sheet is read‑only (all editing disabled) or custom, reports password‑protection status, and outputs the inferred protection type using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to use.
            // If a path is supplied as the first argument, load that workbook.
            // Otherwise, create a new workbook and protect the first worksheet with read‑only permissions for demonstration.
            string workbookPath = args.Length > 0 ? args[0] : null;
            Workbook workbook;

            if (!string.IsNullOrEmpty(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a sample workbook and protect the first worksheet with read‑only (ProtectionType.All) and a password.
                workbook = new Workbook();
                Worksheet sampleSheet = workbook.Worksheets[0];
                sampleSheet.Name = "SampleSheet";

                // Protect with read‑only permissions (all protection flags disabled) and a password.
                sampleSheet.Protect(ProtectionType.All, "samplePwd", null);
                // Ensure all editing allowances are turned off (they are false by default when using ProtectionType.All).
                // Save the sample workbook for reference (optional).
                workbook.Save("SampleProtectedWorkbook.xlsx");
                Console.WriteLine("No input file supplied. Created sample workbook \"SampleProtectedWorkbook.xlsx\" with read‑only protection.");
            }

            // Work with the first worksheet (or you could iterate all worksheets).
            Worksheet worksheet = workbook.Worksheets[0];
            Console.WriteLine($"Analyzing worksheet: \"{worksheet.Name}\"");

            // Check if the worksheet is protected.
            bool isProtected = worksheet.IsProtected;
            Console.WriteLine($"Worksheet IsProtected: {isProtected}");

            if (!isProtected)
            {
                Console.WriteLine("The worksheet is not protected.");
                return;
            }

            // Access protection settings.
            Protection protection = worksheet.Protection;

            // Determine if the protection is read‑only.
            // Read‑only is interpreted as all editing capabilities being disabled.
            bool isReadOnly =
                !protection.AllowEditingContent &&
                !protection.AllowEditingObject &&
                !protection.AllowEditingScenario &&
                !protection.AllowFormattingCell &&
                !protection.AllowFormattingColumn &&
                !protection.AllowFormattingRow &&
                !protection.AllowInsertingColumn &&
                !protection.AllowInsertingRow &&
                !protection.AllowInsertingHyperlink &&
                !protection.AllowDeletingColumn &&
                !protection.AllowDeletingRow &&
                !protection.AllowFiltering &&
                !protection.AllowSorting &&
                !protection.AllowUsingPivotTable &&
                !protection.AllowSelectingLockedCell &&
                !protection.AllowSelectingUnlockedCell;

            // Report password protection status.
            bool isPasswordProtected = protection.IsProtectedWithPassword;
            Console.WriteLine($"Protection is password protected: {isPasswordProtected}");

            // Report the inferred protection type.
            string protectionTypeDescription = isReadOnly ? "Read‑Only (all editing disabled)" : "Custom (some editing allowed)";
            Console.WriteLine($"Inferred protection type: {protectionTypeDescription}");

            // If you need the exact ProtectionType used when the sheet was protected,
            // Aspose.Cells does not expose it directly. The inference above is the typical approach.
        }
    }
}
