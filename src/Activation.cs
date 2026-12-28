using System;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32;

namespace MyD {
    public static class Activation {
        internal const string FullLicense = "MyD-Converter/Full/1";
        private const string RequestPrefix = "MYD1";
        internal static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);

        public static string RequestCode {
            get {
                string machine = null;
                try {
                    using (RegistryKey key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography")) {
                        if (key != null) machine = key.GetValue("MachineGuid") as string;
                    }
                } catch (System.Security.SecurityException) { } catch (UnauthorizedAccessException) { }
                if (String.IsNullOrEmpty(machine)) machine = Environment.MachineName;
                using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
                using (SHA256 sha = SHA256.Create()) {
                    string source = "MyD-Converter/Request/1\n" + machine.Trim().ToUpperInvariant() + "\n" + identity.User.Value;
                    byte[] hash = sha.ComputeHash(Utf8.GetBytes(source));
                    StringBuilder result = new StringBuilder(RequestPrefix);
                    for (int i = 0; i < 16; i++) {
                        if (i % 2 == 0) result.Append('-');
                        result.Append(hash[i].ToString("X2", CultureInfo.InvariantCulture));
                    }
                    return result.ToString();
                }
            }
        }

        internal static string NormalizeRequest(string request) {
            if (request == null) return null;
            string normalized = request.Trim().ToUpperInvariant();
            if (normalized.Length != 44 || !normalized.StartsWith(RequestPrefix, StringComparison.Ordinal)) return null;
            for (int i = 4; i < normalized.Length; i++) {
                char ch = normalized[i];
                if ((i - 4) % 5 == 0) { if (ch != '-') return null; }
                else if (!(ch >= '0' && ch <= '9') && !(ch >= 'A' && ch <= 'F')) return null;
            }
            return normalized;
        }

        internal static bool IsCustomer(string name) {
            if (String.IsNullOrEmpty(name) || name.Length > 96 || name.Trim() != name) return false;
            foreach (char ch in name) {
                UnicodeCategory category = Char.GetUnicodeCategory(ch);
                if (Char.IsControl(ch) || category == UnicodeCategory.LineSeparator || category == UnicodeCategory.ParagraphSeparator || category == UnicodeCategory.Format) return false;
            }
            return true;
        }

        internal static RSACryptoServiceProvider NewRsa() {
            RSACryptoServiceProvider rsa = new RSACryptoServiceProvider(2048, new CspParameters(24));
            rsa.PersistKeyInCsp = false;
            return rsa;
        }

        internal static string PublicKeyXml() {
            using (Stream input = typeof(Activation).Assembly.GetManifestResourceStream("MyD.owner-public.xml")) {
                if (input == null) throw new InvalidDataException("The owner verification key is missing. Reinstall MyD Converter.");
                using (StreamReader reader = new StreamReader(input)) return reader.ReadToEnd().Trim();
            }
        }

        internal static string Encode(byte[] bytes) {
            return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        }

        private static byte[] Decode(string value) {
            string base64 = value.Replace('-', '+').Replace('_', '/');
            base64 += new string('=', (4 - base64.Length % 4) % 4);
            byte[] bytes = Convert.FromBase64String(base64);
            if (Encode(bytes) != value) throw new FormatException();
            return bytes;
        }

        public static bool Validate(string token, string requestCode, out string customer) {
            customer = String.Empty;
            string expected = NormalizeRequest(requestCode);
            if (expected == null || String.IsNullOrEmpty(token) || token.Length > 2048) return false;
            string[] parts = token.Trim().Split('.');
            if (parts.Length != 3 || parts[0] != "MYDF1") return false;
            try {
                byte[] payload = Decode(parts[1]), signature = Decode(parts[2]);
                using (RSACryptoServiceProvider key = NewRsa()) {
                    key.FromXmlString(PublicKeyXml());
                    if (signature.Length != key.KeySize / 8 || !key.VerifyData(payload, "SHA256", signature)) return false;
                }
                string[] fields = Utf8.GetString(payload).Split('\n');
                if (fields.Length != 3 || fields[0] != FullLicense || fields[1] != expected || !IsCustomer(fields[2])) return false;
                customer = fields[2];
                return true;
            } catch (FormatException) { return false; }
              catch (CryptographicException) { return false; }
              catch (DecoderFallbackException) { return false; }
              catch (InvalidDataException) { return false; }
        }
    }
}
