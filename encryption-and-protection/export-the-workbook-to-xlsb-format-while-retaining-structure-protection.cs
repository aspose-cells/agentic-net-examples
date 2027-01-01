// Title: How to export a protected Excel workbook to XLSB format using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# save workbook as XLSB while keeping structure protection | preserve workbook password when converting to XLSB with Aspose.Cells | set XlsbSaveOptions ExportAllColumnIndexes true in C# | apply structure protection to Excel file before saving as XLSB using Aspose.Cells | configure XLSB compression level in Aspose.Cells .NET
// Tags: export workbook to XLSB with structure protection | XlsbSaveOptions ExportAllColumnIndexes true | Aspose.Cells workbook protection preservation | C# XLSB compression Level6 Aspose.Cells | protect Excel workbook structure Aspose.Cells API

using System;
using Aspose.Cells;

// Demonstrates creating a workbook, adding data, applying structure protection with a password, configuring XlsbSaveOptions (including ExportAllColumnIndexes and Level6 compression), and saving the file as an XLSB while retaining the protection.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add some sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue("Alice");
            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B3"].PutValue("Bob");

            // -----------------------------------------------------------------
            // 2. Protect the workbook's structure with a password.
            //    This protection must survive the XLSB conversion.
            // -----------------------------------------------------------------
            const string workbookPassword = "Secret123";
            workbook.Protect(ProtectionType.Structure, workbookPassword);

            // Verify that the workbook is marked as protected.
            Console.WriteLine($"Workbook structure protected: {workbook.Settings.IsProtected}");

            // -----------------------------------------------------------------
            // 3. Configure XLSB save options.
            //    ExportAllColumnIndexes is often required for full fidelity.
            // -----------------------------------------------------------------
            XlsbSaveOptions xlsbOptions = new XlsbSaveOptions
            {
                ExportAllColumnIndexes = true,
                CompressionType = OoxmlCompressionType.Level6
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as an XLSB file.
            // -----------------------------------------------------------------
            string outputPath = "ProtectedWorkbook.xlsb";
            workbook.Save(outputPath, xlsbOptions);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}' with structure protection retained.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
