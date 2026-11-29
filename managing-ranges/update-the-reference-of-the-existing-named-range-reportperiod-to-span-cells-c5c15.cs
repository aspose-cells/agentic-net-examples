// Title: Update the existing named range "ReportPeriod" to refer to cells C5:C15 using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change existing named range reference to a new cell range | How to set the RefersTo property of a named range to C5:C15 with Aspose.Cells | Aspose.Cells .NET programmatically update a named range location | Modify a named range's sheet reference in an Excel workbook using Aspose.Cells C# | Set a named range to specific cells in Aspose.Cells without recreating it
// Tags: Aspose.Cells update named range RefersTo | C# set named range cell range Aspose.Cells | Aspose.Cells modify named range reference | Excel workbook named range manipulation Aspose.Cells | Aspose.Cells .NET change named range location

using System;
using Aspose.Cells;

namespace UpdateNamedRange
{
    // The example loads an existing workbook, retrieves the named range "ReportPeriod", determines its worksheet, builds a new reference string for cells C5:C15, updates the RefersTo property of the named range, and saves the workbook with the modified range.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook that already contains a named range "ReportPeriod"
            string inputPath = "input.xlsx";
            // Path where the updated workbook will be saved
            string outputPath = "output.xlsx";

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{inputPath}'. Error: {ex.Message}");
                return;
            }

            // Retrieve the named range object
            Name reportPeriodName = null;
            try
            {
                // The Names collection is accessed via the Worksheets collection
                reportPeriodName = workbook.Worksheets.Names["ReportPeriod"];
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error accessing Names collection: {ex.Message}");
                return;
            }

            if (reportPeriodName == null)
            {
                Console.WriteLine("Named range 'ReportPeriod' does not exist in the workbook.");
                return;
            }

            // Determine the worksheet that the named range should refer to.
            // If the existing RefersTo already contains a sheet name, reuse it; otherwise use the first worksheet.
            string targetSheetName = workbook.Worksheets[0].Name; // default
            if (!string.IsNullOrEmpty(reportPeriodName.RefersTo))
            {
                // RefersTo format examples:
                // =Sheet1!$A$1:$A$10   or   ='My Sheet'!$A$1:$A$10
                // Extract sheet name between the leading '=' and the first '!'
                string refers = reportPeriodName.RefersTo.TrimStart('=');
                int exclPos = refers.IndexOf('!');
                if (exclPos > 0)
                {
                    targetSheetName = refers.Substring(0, exclPos).Trim('\'');
                }
            }

            // Build the new reference string for cells C5:C15 on the target sheet
            string newRefersTo = $"='{targetSheetName}'!$C$5:$C$15";

            // Update the RefersTo property
            try
            {
                reportPeriodName.RefersTo = newRefersTo;
                Console.WriteLine($"Named range 'ReportPeriod' updated to refer to {newRefersTo}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to update RefersTo property: {ex.Message}");
                return;
            }

            // Save the workbook with the updated named range
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
