// Title: How to preserve original Excel workbook version and built‑in document properties when saving a modified file with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells keep original Excel built‑in properties after modifying and saving workbook | save modified workbook without losing author, version, and created date using Aspose.Cells .NET | reapply original document metadata to a new .xlsx file after changes with Aspose.Cells | preserve Excel file metadata (author, revision, company) when using Aspose.Cells Save method | copy built‑in document properties from source workbook to destination workbook in C#
// Tags: preserve built‑in document properties Aspose.Cells | reapply original Excel metadata after Save | transfer workbook properties between .xlsx files C# | retain version and author info when saving with Aspose.Cells | copy document properties programmatically Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace PreserveWorkbookMetadata
{
    // The example loads an existing Excel workbook, captures its built‑in document properties (author, title, version, timestamps, etc.), modifies the worksheet, saves the file, reloads it, reapplies the captured properties, and saves again so that the original metadata is retained in the final .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string sourcePath = "input.xlsx";
            string destinationPath = "output_preserved_metadata.xlsx";

            // Ensure source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file \"{sourcePath}\" not found.");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Load the original workbook (the one whose metadata we want to keep)
            // -----------------------------------------------------------------
            Workbook originalWorkbook;
            try
            {
                originalWorkbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load source workbook \"{sourcePath}\": {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Capture the built‑in document properties (these contain version info)
            // -----------------------------------------------------------------
            var originalBuiltInProps = originalWorkbook.BuiltInDocumentProperties;

            // Store the values we care about
            var preservedProps = new
            {
                Author = originalBuiltInProps.Author,
                Title = originalBuiltInProps.Title,
                Subject = originalBuiltInProps.Subject,
                Keywords = originalBuiltInProps.Keywords,
                Comments = originalBuiltInProps.Comments,
                Category = originalBuiltInProps.Category,
                Manager = originalBuiltInProps.Manager,
                Company = originalBuiltInProps.Company,
                LastSavedBy = originalBuiltInProps.LastSavedBy,
                RevisionNumber = originalBuiltInProps.RevisionNumber,
                Version = originalBuiltInProps.Version,
                CreatedTime = originalBuiltInProps.CreatedTime,
                LastPrinted = originalBuiltInProps.LastPrinted
                // Note: LastModified and ApplicationName are not available in this API version
            };

            // -----------------------------------------------------------------
            // 3. Modify the workbook as required
            // -----------------------------------------------------------------
            try
            {
                // Example modification: write a value into cell A1 of the first worksheet
                Worksheet ws = originalWorkbook.Worksheets[0];
                ws.Cells["A1"].PutValue("Modified by PreserveWorkbookMetadata program");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while modifying workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Save the modified workbook to the destination path
            // -----------------------------------------------------------------
            try
            {
                originalWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save modified workbook: {ex.Message}");
                return;
            }

            // Ensure the saved file exists before re‑opening
            if (!File.Exists(destinationPath))
            {
                Console.WriteLine($"Destination file \"{destinationPath}\" was not created.");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Re‑open the newly saved workbook and re‑apply the preserved metadata
            // -----------------------------------------------------------------
            Workbook destinationWorkbook;
            try
            {
                destinationWorkbook = new Workbook(destinationPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to reload destination workbook: {ex.Message}");
                return;
            }

            var destBuiltInProps = destinationWorkbook.BuiltInDocumentProperties;

            // Apply the preserved values
            destBuiltInProps.Author = preservedProps.Author;
            destBuiltInProps.Title = preservedProps.Title;
            destBuiltInProps.Subject = preservedProps.Subject;
            destBuiltInProps.Keywords = preservedProps.Keywords;
            destBuiltInProps.Comments = preservedProps.Comments;
            destBuiltInProps.Category = preservedProps.Category;
            destBuiltInProps.Manager = preservedProps.Manager;
            destBuiltInProps.Company = preservedProps.Company;
            destBuiltInProps.LastSavedBy = preservedProps.LastSavedBy;
            destBuiltInProps.RevisionNumber = preservedProps.RevisionNumber;
            destBuiltInProps.Version = preservedProps.Version;
            destBuiltInProps.CreatedTime = preservedProps.CreatedTime;
            destBuiltInProps.LastPrinted = preservedProps.LastPrinted;

            // -----------------------------------------------------------------
            // 6. Save the workbook again – now it contains the original metadata
            // -----------------------------------------------------------------
            try
            {
                destinationWorkbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Metadata successfully preserved in \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook with preserved metadata: {ex.Message}");
            }

            // Optional: preserve custom document properties similarly
            // foreach (var prop in originalWorkbook.CustomDocumentProperties)
            // {
            //     destinationWorkbook.CustomDocumentProperties.Add(prop.Name, prop.Value);
            // }
        }
    }
}
