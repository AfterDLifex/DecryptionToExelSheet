using System;
using System.Text;
using System.Text.Json;
using System.Security.Cryptography;
using Microsoft.Data.Sqlite;
using ClosedXML.Excel;
using System.IO;
using System.Globalization;

class Program
{
    static readonly byte[] Key = Encoding.UTF8.GetBytes("0123456789abcdef0123456789abcdef");
    static readonly byte[] IV = new byte[12];

    static void Main(string[] args)
    {
        if (args.Length < 1)
        {
            Console.WriteLine("Usage:");
            Console.WriteLine("dotnet run <OUTPUT_FOLDER> <DB_PATH> [DAYS] [NAME] [EMAIL]");
            return;
        }

        if (args.Length < 2)
        {
            Console.WriteLine("Usage:");
            Console.WriteLine("dotnet run <OUTPUT_FOLDER> <DB_PATH> [DAYS] [NAME] [EMAIL]");
            return;
        }

        // 1️⃣ Required arguments
        string outputFolder = args[0];
        string dbPath = args[1];

        // 2️⃣ Optional DAYS
        int days = 4; // default
        int argIndex = 2;
        if (args.Length > argIndex && int.TryParse(args[argIndex], out int d))
        {
            days = d;
            argIndex++;
        }

        // 3️⃣ Optional NAME + EMAIL
        string name = null;
        string email = null;
        if (args.Length >= argIndex + 2)
        {
            name = args[argIndex++];
            email = args[argIndex++];
        }
        else
        {
            ExtractNameEmailFromDbPath(dbPath, out name, out email);
        }

        // 4️⃣ Ensure output folder exists
        if (!Directory.Exists(outputFolder))
            Directory.CreateDirectory(outputFolder);

        string outputPath = Path.Combine(outputFolder, $"FormData_{email}.xlsx");

        // 5️⃣ Date range
        DateTime endDate = DateTime.Today;
        DateTime startDate = endDate.AddDays(-days);

        using var workbook = new XLWorkbook();
        var sheet = workbook.Worksheets.Add("Decrypted Data");

        // Header
        sheet.Cell(1, 1).Value = "Date";
        sheet.Cell(1, 2).Value = "TimeStamp";
        sheet.Cell(1, 3).Value = "HourSlot";
        sheet.Cell(1, 4).Value = "Name";
        sheet.Cell(1, 5).Value = "Email";
        sheet.Cell(1, 6).Value = "NASA Form Data";
        sheet.Cell(1, 7).Value = "UWES Form Data";
        sheet.Cell(1, 8).Value = "Activity";

        using var conn = new SqliteConnection($"Data Source={dbPath}");
        conn.Open();

        var cmd = conn.CreateCommand();
        cmd.CommandText = @"
            SELECT *
            FROM questionnaireResponses
            WHERE datetime(timestamp) >= datetime($start)
              AND datetime(timestamp) < datetime($end)
            ORDER BY datetime(timestamp)
        ";

        cmd.Parameters.AddWithValue("$start", startDate.ToString("yyyy-MM-dd"));
        cmd.Parameters.AddWithValue("$end", endDate.ToString("yyyy-MM-dd"));

        int row = 2;

        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            string timestamp = reader["timestamp"]?.ToString();
            DateTime.TryParse(timestamp, out DateTime date);

            sheet.Cell(row, 1).Value = date.Date;
            sheet.Cell(row, 2).Value = timestamp;
            sheet.Cell(row, 3).Value = reader["hourSlot"]?.ToString();
            sheet.Cell(row, 4).Value = name;
            sheet.Cell(row, 5).Value = email;
            sheet.Cell(row, 6).Value = Decrypt(reader["nasaTlx"]?.ToString());
            sheet.Cell(row, 7).Value = Decrypt(reader["uwes"]?.ToString());
            sheet.Cell(row, 8).Value = "";

            row++;
        }

        workbook.SaveAs(outputPath);
        Console.WriteLine($"✅ Excel exported: {outputPath}");
        Console.WriteLine($"📅 Data range: {startDate:dd MMM} → {endDate.AddDays(-1):dd MMM}");
    }

    static void ExtractNameEmailFromDbPath(string dbPath, out string name, out string email)
    {
        email = Path.GetFileNameWithoutExtension(dbPath);
        string local = email.Split('@')[0];

        var ti = CultureInfo.CurrentCulture.TextInfo;
        name = ti.ToTitleCase(local.Replace('.', ' '));
    }

    static string Decrypt(string encryptedBase64)
    {
        if (string.IsNullOrEmpty(encryptedBase64))
            return "";

        try
        {
            byte[] cipherText = Convert.FromBase64String(encryptedBase64);
            byte[] data = new byte[cipherText.Length - 16];
            byte[] tag = new byte[16];

            Array.Copy(cipherText, 0, data, 0, data.Length);
            Array.Copy(cipherText, data.Length, tag, 0, 16);

            using var aes = new AesGcm(Key);
            aes.Decrypt(IV, data, tag, data);

            return Encoding.UTF8.GetString(data);
        }
        catch
        {
            return "[DECRYPT FAILED]";
        }
    }
}
