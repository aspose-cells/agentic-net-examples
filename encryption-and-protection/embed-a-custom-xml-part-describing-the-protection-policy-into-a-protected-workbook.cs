// Title: How to embed a custom XML part that defines a worksheet protection policy into an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# embed custom XML part in protected worksheet | store worksheet protection settings as XML in an XLSX file with Aspose.Cells | add SHA256 password hash to custom XML part of Excel workbook using Aspose.Cells .NET | save Excel workbook with embedded protection policy XML using Aspose.Cells | create custom XML part for worksheet protection in Aspose.Cells C# example
// Tags: custom xml part embedding Aspose.Cells | worksheet protection policy definition XML | add custom xml to xlsx with Aspose.Cells | sha256 password hash in custom xml part | protect worksheet and store policy Aspose.Cells

using System;
using System.Text;
using Aspose.Cells;

namespace EmbedCustomXmlPartDemo
{
    // Demonstrates creating a workbook, protecting a worksheet with a password, generating an XML document that describes the protection policy (including a SHA‑256 password hash), embedding this XML as a custom XML part, and saving the file as an .xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate a simple table
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(20);

                // -----------------------------------------------------------------
                // 2. Protect the worksheet with a password.
                // -----------------------------------------------------------------
                const string worksheetPassword = "Secure123!";
                sheet.Protect(ProtectionType.All, worksheetPassword, null);

                // -----------------------------------------------------------------
                // 3. Build the custom XML that describes the protection policy.
                // -----------------------------------------------------------------
                string protectionPolicyXml =
@"<?xml version=""1.0"" encoding=""UTF-8""?>
<ProtectionPolicy xmlns=""http://schemas.example.com/protection"">
    <AllowDeletingColumn>false</AllowDeletingColumn>
    <AllowDeletingRow>false</AllowDeletingRow>
    <AllowEditingObject>false</AllowEditingObject>
    <AllowEditingScenario>false</AllowEditingScenario>
    <AllowFiltering>false</AllowFiltering>
    <AllowFormattingCell>false</AllowFormattingCell>
    <AllowFormattingColumn>false</AllowFormattingColumn>
    <AllowFormattingRow>false</AllowFormattingRow>
    <AllowInsertingColumn>false</AllowInsertingColumn>
    <AllowInsertingHyperlink>false</AllowInsertingHyperlink>
    <AllowInsertingRow>false</AllowInsertingRow>
    <AllowSorting>false</AllowSorting>
    <AllowUsingPivotTable>false</AllowUsingPivotTable>
    <PasswordProtected>true</PasswordProtected>
    <PasswordHash>" + ComputePasswordHash(worksheetPassword) + @"</PasswordHash>
</ProtectionPolicy>";

                // -----------------------------------------------------------------
                // 4. Embed the custom XML part into the workbook.
                // -----------------------------------------------------------------
                // Convert the XML string to a UTF‑8 byte array.
                byte[] xmlBytes = Encoding.UTF8.GetBytes(protectionPolicyXml);

                // Add the custom XML part (schemaData is optional, pass null).
                int customXmlPartIndex = workbook.CustomXmlParts.Add(xmlBytes, null);
                Console.WriteLine($"Custom XML part added at index {customXmlPartIndex}.");

                // -----------------------------------------------------------------
                // 5. Save the protected workbook with the embedded policy.
                // -----------------------------------------------------------------
                const string outputPath = "ProtectedWorkbookWithPolicy.xlsx";

                // Ensure the directory for the output file exists.
                string outputDir = System.IO.Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !System.IO.Directory.Exists(outputDir))
                {
                    System.IO.Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static string ComputePasswordHash(string password)
        {
            if (string.IsNullOrEmpty(password))
                return string.Empty;

            using (var sha256 = System.Security.Cryptography.SHA256.Create())
            {
                byte[] bytes = Encoding.UTF8.GetBytes(password);
                byte[] hash = sha256.ComputeHash(bytes);
                return BitConverter.ToString(hash).Replace("-", string.Empty);
            }
        }
    }
}
