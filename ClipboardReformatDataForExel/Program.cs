using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;namespace ClipboardReformatDataForExel
{
    static class Program
    {
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [STAThread]
        private static void Main(string[] args)
        {
            Console.WriteLine("Program çalışıyor...");
            Console.WriteLine("Excel ön plana geldiğinde ve panoda uygun veri olduğunda otomatik dönüştürecektir.");
            Console.WriteLine("Kapatmak için bu pencereyi kapatın.");

            while (true)
            {
                try
                {
                    if (IsExcelActive())
                    {
                        CheckAndConvertClipboard();
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Hata: " + ex.Message);
                }

                Thread.Sleep(500);
            }
        }

        private static bool IsExcelActive()
        {
            var hWnd = GetForegroundWindow();
            if (hWnd == IntPtr.Zero) return false;

            GetWindowThreadProcessId(hWnd, out var processId);
            
            try
            {
                var p = Process.GetProcessById((int)processId);
                return p.ProcessName.ToUpper() == "EXCEL";
            }
            catch
            {
                return false;
            }
        }

        private static void CheckAndConvertClipboard()
        {
            if (!Clipboard.ContainsText()) return;

            var rawText = Clipboard.GetText();

            if (!rawText.Contains("TC:") && !rawText.Contains("Vergi:")) return;

            var formattedText = ParseAndFormat(rawText);

            if (string.IsNullOrEmpty(formattedText)) return;
            
            Clipboard.SetText(formattedText);
            Console.WriteLine("Veri dönüştürüldü ve panoya kopyalandı!");
            Console.WriteLine($"Dönüştürülen Veri: {formattedText}");
                    
            System.Media.SystemSounds.Beep.Play();

        }

        private static string ParseAndFormat(string input)
        {
            try
            {
                var lines = input.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);

                if (lines.Length < 2) return null;
                
                var sb = new StringBuilder();
                
                if (lines[1].Contains("TC:"))
                {
                    var adSoyad = lines[0].Trim();
                    var tc = GetSafeValue(lines,1, "TC:");
                    var dt = GetSafeValue(lines,2, "DT:");
                    var plaka = GetSafeValue(lines,3, "Plaka:");
                    var seri = GetSafeValue(lines,4, "Seri:");
                    
                    sb.Append(adSoyad);
                    sb.Append("\t\t"); 
                    sb.Append(tc);
                    sb.Append("\t");
                    sb.Append(dt);
                    sb.Append("\t");
                    sb.Append(plaka);
                    sb.Append("\t");
                    sb.Append(seri);
                    sb.Append("\t");
                } 
                
                if (lines[1].Contains("Vergi:"))
                {
                    var firmaAdi = lines[0].Trim();
                    var vergi = GetSafeValue(lines,1, "Vergi:");
                    var plaka = GetSafeValue(lines,2, "Plaka:");
                    var seri = GetSafeValue(lines,3, "Seri:");
                    
                    sb.Append(firmaAdi);
                    sb.Append("\t\t"); 
                    sb.Append(vergi);
                    sb.Append("\t\t");
                    sb.Append(plaka);
                    sb.Append("\t");
                    sb.Append(seri);
                    sb.Append("\t");
                } 
                
                return sb.ToString();
            }
            catch
            {
                Console.WriteLine("Hatalı işlem");
                return null; 
            }
        }

        private static string GetSafeValue(string[] lines, int index, string prefix)
        {

            if (index >= lines.Length) return ""; 
            
            var line = lines[index];
            
            if (string.IsNullOrWhiteSpace(line)) return "";
            
            return line.Contains(prefix) ? line.Replace(prefix, "").Trim() : line.Trim();
        }
    }
}