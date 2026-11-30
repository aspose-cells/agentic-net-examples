// Title: How to embed a custom XML part describing a worksheet protection policy into a password‑protected Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells add custom XML part to a protected .xlsx workbook in C# | store worksheet protection settings as XML in an Excel file using Aspose.Cells .NET | embed protection policy XML into an Excel workbook with Aspose.Cells API | C# Aspose.Cells create custom XML part for worksheet protection | save password‑protected Excel workbook with embedded custom XML using Aspose.Cells
// Tags: custom xml part embedding Aspose.Cells | worksheet protection policy XML Aspose.Cells | add custom xml to xlsx using Aspose.Cells | password protect worksheet Aspose.Cells | save protected workbook with embedded xml Aspose.Cells

using System;
using System.Text;
using Aspose.Cells;

namespace EmbedCustomXmlPartDemo
{
    // The example creates a workbook, fills it with sample data, applies full worksheet protection with a password, builds an XML document that mirrors the protection settings, adds this XML as a custom XML part via the CustomXmlParts.Add method, and saves the password‑protected workbook containing the embedded XML policy.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Quantity");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue(20);

                // -----------------------------------------------------------------
                // 2. Define the protection policy for the worksheet
                // -----------------------------------------------------------------
                Protection protection = worksheet.Protection;
                protection.AllowDeletingColumn = false;
                protection.AllowDeletingRow = false;
                protection.AllowFormattingCell = true;
                protection.AllowFormattingColumn = false;
                protection.AllowFormattingRow = false;
                protection.AllowInsertingColumn = false;
                protection.AllowInsertingRow = false;
                protection.AllowInsertingHyperlink = false;
                protection.AllowEditingObject = false;
                protection.AllowEditingScenario = false;
                protection.AllowFiltering = false;
                protection.AllowSorting = false;
                protection.AllowUsingPivotTable = false;
                protection.AllowSelectingLockedCell = true;
                protection.AllowSelectingUnlockedCell = true;

                // Set a password for the protection
                string password = "Secret123";
                protection.Password = password;

                // Apply protection to the worksheet (all protection types)
                worksheet.Protect(ProtectionType.All, password, null);

                // -----------------------------------------------------------------
                // 3. Create a custom XML part that describes the above policy
                // -----------------------------------------------------------------
                string protectionPolicyXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<ProtectionPolicy>
  <Password>Secret123</Password>
  <AllowDeletingColumn>false</AllowDeletingColumn>
  <AllowDeletingRow>false</AllowDeletingRow>
  <AllowFormattingCell>true</AllowFormattingCell>
  <AllowFormattingColumn>false</AllowFormattingColumn>
  <AllowFormattingRow>false</AllowFormattingRow>
  <AllowInsertingColumn>false</AllowInsertingColumn>
  <AllowInsertingRow>false</AllowInsertingRow>
  <AllowInsertingHyperlink>false</AllowInsertingHyperlink>
  <AllowEditingObject>false</AllowEditingObject>
  <AllowEditingScenario>false</AllowEditingScenario>
  <AllowFiltering>false</AllowFiltering>
  <AllowSorting>false</AllowSorting>
  <AllowUsingPivotTable>false</AllowUsingPivotTable>
  <AllowSelectingLockedCell>true</AllowSelectingLockedCell>
  <AllowSelectingUnlockedCell>true</AllowSelectingUnlockedCell>
</ProtectionPolicy>";

                // Add the custom XML part to the workbook.
                // The Add method requires the XML data as a byte array and an optional schema (null here).
                int customXmlPartIndex = workbook.CustomXmlParts.Add(Encoding.UTF8.GetBytes(protectionPolicyXml), null);
                Console.WriteLine($"Custom XML part added at index {customXmlPartIndex}.");

                // -----------------------------------------------------------------
                // 4. Save the protected workbook with the embedded custom XML part
                // -----------------------------------------------------------------
                string outputPath = "ProtectedWorkbook_WithCustomXml.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
