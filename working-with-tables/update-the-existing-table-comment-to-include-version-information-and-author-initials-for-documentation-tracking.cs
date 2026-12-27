// Title: Append version number and author initials to an Excel table comment with Aspose.Cells for .NET (C#)
// Common Searches: C# code to add version and author information to an Excel table comment using Aspose.Cells | How to programmatically update ListObject comment in a workbook with Aspose.Cells for .NET | Appending metadata to existing table comment in an XLSX file with Aspose.Cells | Aspose.Cells example for modifying table comment and preserving existing text | Update Excel table comment with version tag and author initials in C#
// Tags: Aspose.Cells update ListObject comment | C# append metadata to Excel table comment | modify Excel table comment with version info | add author initials to Aspose.Cells table comment | programmatic table comment update .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableCommentUpdater
{
    // The sample loads an existing workbook (or creates one), ensures a ListObject (table) exists, reads its current comment, appends predefined version and author initials, updates the table's Comment property, and saves the workbook as a new XLSX file.
    class Program
    {
        // Path to the input workbook. Change as needed.
        private const string InputFilePath = "TableCommentDemo.xlsx";
        // Path to the output workbook.
        private const string OutputFilePath = "TableCommentUpdated.xlsx";

        // Version and author information to append.
        private const string VersionInfo = "Version: 1.0";
        private const string AuthorInitials = "Author: JD";

        static void Main(string[] args)
        {
            try
            {
                // Ensure Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                Workbook workbook;
                Worksheet worksheet;

                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(InputFilePath))
                {
                    Console.WriteLine($"Loading workbook from '{InputFilePath}'.");
                    workbook = new Workbook(InputFilePath);
                    worksheet = workbook.Worksheets[0];
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    worksheet = workbook.Worksheets[0];

                    // Populate sample data for the table.
                    worksheet.Cells["A1"].PutValue("ID");
                    worksheet.Cells["B1"].PutValue("Name");
                    worksheet.Cells["C1"].PutValue("Score");

                    for (int i = 2; i <= 6; i++)
                    {
                        worksheet.Cells[$"A{i}"].PutValue(i - 1);
                        worksheet.Cells[$"B{i}"].PutValue($"User{i - 1}");
                        worksheet.Cells[$"C{i}"].PutValue(50 + i);
                    }

                    // Add a ListObject (table) covering the data range.
                    int tableIndex = worksheet.ListObjects.Add(0, 0, 5, 2, true);
                    ListObject table = worksheet.ListObjects[tableIndex];
                    table.DisplayName = "SampleTable";
                    table.Comment = "Initial table comment.";
                }

                // Retrieve the first table in the worksheet.
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables found in the worksheet. Adding a default table.");
                    int tableIdx = worksheet.ListObjects.Add(0, 0, 5, 2, true);
                    ListObject newTable = worksheet.ListObjects[tableIdx];
                    newTable.DisplayName = "AutoCreatedTable";
                    newTable.Comment = "Auto-created table comment.";
                }

                ListObject targetTable = worksheet.ListObjects[0];

                // Existing comment (may be null or empty).
                string existingComment = targetTable.Comment ?? string.Empty;

                // Build the updated comment.
                string updatedComment = $"{existingComment} {VersionInfo}; {AuthorInitials}".Trim();

                // Update the comment property.
                targetTable.Comment = updatedComment;

                Console.WriteLine($"Updated table comment to: \"{targetTable.Comment}\"");

                // Save the workbook.
                workbook.Save(OutputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{OutputFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
