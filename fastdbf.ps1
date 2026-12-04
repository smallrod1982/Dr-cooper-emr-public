# Fast, compiled (C#) read-only VFP DBF scanner. Always does a full, correct table
# scan (no ordering assumptions) -- it is just much faster per record than the
# pure-PowerShell reader in dbflib.ps1, because the hot loop runs JIT-compiled
# instead of interpreted. Returns rows as string[] in the order of outFields.

if (-not ('FastDbf' -as [type])) {
$src = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

public static class FastDbf
{
    class FieldDef { public string Name; public char Type; public int Offset; public int Len; }

    static List<FieldDef> ReadHeader(BinaryReader br, out int recLen)
    {
        var hdr = br.ReadBytes(32);
        int hLen = BitConverter.ToUInt16(hdr, 8);
        recLen = BitConverter.ToUInt16(hdr, 10);
        var fields = new List<FieldDef>();
        int offset = 1; // record deleted-flag byte
        while (true)
        {
            var d = br.ReadBytes(32);
            if (d.Length < 32 || d[0] == 0x0D) break;
            var enc950 = Encoding.GetEncoding(950);
            string name = enc950.GetString(d, 0, 11).TrimEnd('\0', ' ');
            char type = (char)d[11];
            int len = d[16];
            fields.Add(new FieldDef { Name = name, Type = type, Offset = offset, Len = len });
            offset += len;
        }
        return fields;
    }

    static string DecodeField(byte[] rec, FieldDef f, Encoding enc950)
    {
        switch (f.Type)
        {
            case 'C':
                return enc950.GetString(rec, f.Offset, f.Len).TrimEnd();
            case 'N':
            case 'F':
                return Encoding.ASCII.GetString(rec, f.Offset, f.Len).Trim();
            case 'I':
                return BitConverter.ToInt32(rec, f.Offset).ToString();
            case 'L':
                char c = (char)rec[f.Offset];
                return c.ToString();
            case 'M':
                // VFP memo: the block number in the .FPT (0 = empty); read the text with ReadMemos.
                return f.Len == 4 ? BitConverter.ToInt32(rec, f.Offset).ToString() : Encoding.ASCII.GetString(rec, f.Offset, f.Len).Trim();
            default:
                return Encoding.ASCII.GetString(rec, f.Offset, f.Len).Trim();
        }
    }

    // Full scan; keeps a row if dateField's string value is within [minVal,maxVal] (inclusive, ordinal compare).
    // Pass dateField = null to disable date filtering (keep all rows, subject to keyFields/keySet if given).
    // Pass keyFields (one or two field names) + keySet (built as "f1" or "f1|f2") to additionally require
    // membership in keySet. Pass keySet = null to disable that filter.
    public static List<string[]> Scan(
        string path,
        string[] outFields,
        string dateField, string minVal, string maxVal,
        string[] keyFields, HashSet<string> keySet)
    {
        var enc950 = Encoding.GetEncoding(950);
        var results = new List<string[]>();

        // Read the whole file into memory in one shot -- far fewer, much larger reads
        // than one-small-read-per-record, which is what made the per-record version
        // slow over a network share (per-request latency dominated, not CPU).
        byte[] all;
        int nRecords, hLen, recLen;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 20))
        using (var br = new BinaryReader(fs))
        {
            var hdr = br.ReadBytes(32);
            nRecords = BitConverter.ToInt32(hdr, 4);
            hLen = BitConverter.ToUInt16(hdr, 8);
            recLen = BitConverter.ToUInt16(hdr, 10);

            fs.Seek(0, SeekOrigin.Begin);
            long total = fs.Length;
            all = new byte[total];
            int pos = 0;
            while (pos < total)
            {
                int n = fs.Read(all, pos, (int)Math.Min(1 << 20, total - pos));
                if (n <= 0) break;
                pos += n;
            }
        }

        List<FieldDef> fields;
        using (var ms = new MemoryStream(all))
        using (var br2 = new BinaryReader(ms))
        {
            fields = ReadHeader(br2, out recLen);
        }
        var byName = new Dictionary<string, FieldDef>();
        foreach (var f in fields) byName[f.Name] = f;

        FieldDef dateFld = (!string.IsNullOrEmpty(dateField) && byName.ContainsKey(dateField)) ? byName[dateField] : null;
        FieldDef[] keyFlds = null;
        if (keyFields != null)
        {
            keyFlds = new FieldDef[keyFields.Length];
            for (int k = 0; k < keyFields.Length; k++) keyFlds[k] = byName[keyFields[k]];
        }
        var outFlds = new FieldDef[outFields.Length];
        for (int k = 0; k < outFields.Length; k++) outFlds[k] = byName[outFields[k]];

        var rec = new byte[recLen];
        int offset = hLen;
        for (int r = 0; r < nRecords; r++)
        {
            if (offset + recLen > all.Length) break;
            Buffer.BlockCopy(all, offset, rec, 0, recLen);
            offset += recLen;

            if (rec[0] == 0x2A) continue; // deleted record

            if (dateFld != null)
            {
                string dv = DecodeField(rec, dateFld, enc950);
                if (string.CompareOrdinal(dv, minVal) < 0 || string.CompareOrdinal(dv, maxVal) > 0) continue;
            }

            if (keyFlds != null && keySet != null)
            {
                string key;
                if (keyFlds.Length == 1)
                {
                    key = DecodeField(rec, keyFlds[0], enc950);
                }
                else
                {
                    var sb = new StringBuilder();
                    for (int k = 0; k < keyFlds.Length; k++)
                    {
                        if (k > 0) sb.Append('|');
                        sb.Append(DecodeField(rec, keyFlds[k], enc950));
                    }
                    key = sb.ToString();
                }
                if (!keySet.Contains(key)) continue;
            }

            var row = new string[outFlds.Length];
            for (int k = 0; k < outFlds.Length; k++) row[k] = DecodeField(rec, outFlds[k], enc950);
            results.Add(row);
        }

        return results;
    }

    // Memo texts of a table's .FPT by block number (as Scan returns them for 'M' fields).
    // Reads the file once; block 0 and bad numbers give "".
    public static Dictionary<int, string> ReadMemos(string fptPath, IEnumerable<int> blocks)
    {
        var enc950 = Encoding.GetEncoding(950);
        var res = new Dictionary<int, string>();
        byte[] all;
        using (var fs = new FileStream(fptPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1 << 20))
        {
            all = new byte[fs.Length];
            int pos = 0;
            while (pos < all.Length) { int n = fs.Read(all, pos, Math.Min(1 << 20, all.Length - pos)); if (n <= 0) break; pos += n; }
        }
        if (all.Length < 8) return res;
        int bs = (all[6] << 8) | all[7];
        foreach (int b in blocks)
        {
            if (res.ContainsKey(b)) continue;
            string v = "";
            long p = (long)b * bs;
            if (b > 0 && p + 8 <= all.Length)
            {
                int len = (all[p + 4] << 24) | (all[p + 5] << 16) | (all[p + 6] << 8) | all[p + 7];
                if (len > 0 && p + 8 + len <= all.Length) v = enc950.GetString(all, (int)p + 8, len);
            }
            res[b] = v;
        }
        return res;
    }
}
'@
Add-Type -TypeDefinition $src -Language CSharp
}
