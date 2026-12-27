using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Set the write‑protection author
        workbook.Settings.WriteProtection.Author = "John Doe";

        // Set the write‑protection password
        workbook.Settings.WriteProtection.Password = "MySecretPassword";

        // Apply protection to the workbook with the same password
        workbook.Protect(ProtectionType.All, "MySecretPassword");

        // Save the protected workbook
        workbook.Save("ProtectedWorkbook.xlsx");
    }
}