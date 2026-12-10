# dicomlib.ps1
# Minimal DICOM -> JPEG converter for EzDent-i panoramic films and Will-Master
# (HDX WILL) films, using only .NET (System.Drawing) -- no extra dependency.
# Compiled C# because looping over several million 16-bit pixels in plain
# PowerShell is far too slow.
#
# Supported: little-endian uncompressed grayscale (implicit or explicit VR),
# single-frame baseline JPEG, and -- what Will-Master writes -- lossless JPEG
# grayscale (transfer syntaxes ...4.57 and ...4.70) and uncompressed 8-bit RGB.
# Anything else throws with the transfer syntax in the message instead of
# writing a wrong-looking image.
#
# Patient-identifying tags are never read -- only the tags needed to render
# the pixels.

if (-not ('EzDentDicom.Converter' -as [type])) {
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.IO;
using System.Text;
using System.Globalization;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace EzDentDicom {
    public class Info {
        public string TransferSyntax = "1.2.840.10008.1.2";
        public string Photometric = "";
        public int Rows, Columns, BitsAllocated, BitsStored, PixelRepresentation;
        public int SamplesPerPixel = 1;
        public int PlanarConfiguration;
        public double WindowCenter, WindowWidth;
        public double Slope = 1.0, Intercept = 0.0;
        public long PixelOffset = -1;
        public long PixelLength = 0;   // -1 = encapsulated (compressed)
    }

    public static class Converter {
        const uint Undefined = 0xFFFFFFFF;

        static ushort U16(byte[] d, long p) { return BitConverter.ToUInt16(d, (int)p); }
        static uint U32(byte[] d, long p) { return BitConverter.ToUInt32(d, (int)p); }

        // Reads one element header at p; returns the header size.
        static int Header(byte[] d, long p, bool explicitVr, out ushort group, out ushort elem, out uint len) {
            group = U16(d, p);
            elem = U16(d, p + 2);
            if (group == 0xFFFE || !explicitVr) { len = U32(d, p + 4); return 8; }
            string vr = Encoding.ASCII.GetString(d, (int)p + 4, 2);
            switch (vr) {
                case "OB": case "OW": case "OF": case "OD": case "OL": case "OV":
                case "SQ": case "UT": case "UN": case "UC": case "UR": case "SV": case "UV":
                    len = U32(d, p + 8); return 12;
                default:
                    len = U16(d, p + 6); return 8;
            }
        }

        // Skips the content of an undefined-length sequence or item, returning
        // the position just after its delimiter.
        static long SkipUndefined(byte[] d, long p, bool explicitVr, ushort endElem) {
            while (p + 8 <= d.Length) {
                ushort g, e; uint len;
                int h = Header(d, p, explicitVr, out g, out e, out len);
                p += h;
                if (g == 0xFFFE && e == endElem) return p;
                if (len == Undefined) {
                    ushort inner = (g == 0xFFFE && e == 0xE000) ? (ushort)0xE00D : (ushort)0xE0DD;
                    p = SkipUndefined(d, p, explicitVr, inner);
                } else {
                    p += len;
                }
            }
            throw new InvalidDataException("DICOM sequence is not terminated.");
        }

        static string Text(byte[] d, long p, uint len) {
            return Encoding.ASCII.GetString(d, (int)p, (int)len).Trim('\0', ' ');
        }

        static double Number(byte[] d, long p, uint len, double fallback) {
            double v;
            string first = Text(d, p, len).Split('\\')[0];
            return double.TryParse(first, NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : fallback;
        }

        public static Info Parse(byte[] d) {
            if (d.Length < 140 || Encoding.ASCII.GetString(d, 128, 4) != "DICM")
                throw new InvalidDataException("Not a DICOM file (no DICM marker).");
            Info info = new Info();
            long p = 132;
            while (p + 8 <= d.Length) {
                bool meta = U16(d, p) == 0x0002;
                if (!meta && info.TransferSyntax == "1.2.840.10008.1.2.2")
                    throw new NotSupportedException("Big-endian DICOM is not supported.");
                bool explicitVr = meta || info.TransferSyntax != "1.2.840.10008.1.2";
                ushort g, e; uint len;
                int h = Header(d, p, explicitVr, out g, out e, out len);
                long v = p + h;
                if (g == 0x7FE0 && e == 0x0010) {
                    info.PixelOffset = v;
                    info.PixelLength = (len == Undefined) ? -1 : (long)len;
                    return info;
                }
                if (len == Undefined) { p = SkipUndefined(d, v, explicitVr, 0xE0DD); continue; }
                if (v + len > d.Length) throw new InvalidDataException("DICOM file is truncated.");
                uint tag = ((uint)g << 16) | e;
                switch (tag) {
                    case 0x00020010: info.TransferSyntax = Text(d, v, len); break;
                    case 0x00280002: info.SamplesPerPixel = U16(d, v); break;
                    case 0x00280004: info.Photometric = Text(d, v, len); break;
                    case 0x00280006: info.PlanarConfiguration = U16(d, v); break;
                    case 0x00280010: info.Rows = U16(d, v); break;
                    case 0x00280011: info.Columns = U16(d, v); break;
                    case 0x00280100: info.BitsAllocated = U16(d, v); break;
                    case 0x00280101: info.BitsStored = U16(d, v); break;
                    case 0x00280103: info.PixelRepresentation = U16(d, v); break;
                    case 0x00281050: info.WindowCenter = Number(d, v, len, 0); break;
                    case 0x00281051: info.WindowWidth = Number(d, v, len, 0); break;
                    case 0x00281052: info.Intercept = Number(d, v, len, 0); break;
                    case 0x00281053: info.Slope = Number(d, v, len, 1); break;
                }
                p = v + len;
            }
            throw new InvalidDataException("DICOM file has no pixel data.");
        }

        // The compressed stream of an encapsulated image: the first item is the
        // offset table; the remaining items are the fragments of the (single) frame.
        static byte[] Fragments(byte[] d, long p) {
            MemoryStream s = new MemoryStream();
            p += 8 + U32(d, p + 4);
            while (p + 8 <= d.Length && U16(d, p) == 0xFFFE && U16(d, p + 2) == 0xE000) {
                int n = (int)U32(d, p + 4);
                s.Write(d, (int)p + 8, n);
                p += 8 + n;
            }
            return s.ToArray();
        }

        // The grayscale pixel values as stored (before sign, slope and window),
        // one per pixel, row by row: read from uncompressed data or decoded from
        // lossless JPEG.
        public static int[] ReadStored(byte[] d, Info i) {
            int count = i.Rows * i.Columns;
            if (i.SamplesPerPixel != 1 || (i.BitsAllocated != 8 && i.BitsAllocated != 16))
                throw new NotSupportedException("Unsupported pixel layout: samples=" + i.SamplesPerPixel + " bits=" + i.BitsAllocated);
            if (i.PixelLength < 0) {
                if (i.TransferSyntax != "1.2.840.10008.1.2.4.57" && i.TransferSyntax != "1.2.840.10008.1.2.4.70")
                    throw new NotSupportedException("Unsupported compressed DICOM: " + i.TransferSyntax);
                int w, h;
                int[] decoded = LosslessJpeg.Decode(Fragments(d, i.PixelOffset), out w, out h);
                if (w != i.Columns || h != i.Rows)
                    throw new InvalidDataException("The compressed image is " + w + "x" + h + ", the DICOM header says " + i.Columns + "x" + i.Rows + ".");
                return decoded;
            }
            int bytesPer = i.BitsAllocated / 8;
            if (count <= 0 || i.PixelLength < (long)count * bytesPer || i.PixelOffset + (long)count * bytesPer > d.Length)
                throw new InvalidDataException("DICOM pixel data is shorter than Rows x Columns.");
            int[] stored = new int[count];
            for (int k = 0; k < count; k++) {
                long at = i.PixelOffset + (long)k * bytesPer;
                stored[k] = bytesPer == 2 ? U16(d, at) : d[at];
            }
            return stored;
        }

        public static void ToJpeg(string source, string target, int quality) {
            byte[] d = File.ReadAllBytes(source);
            Info i = Parse(d);

            if (i.PixelLength < 0 && i.TransferSyntax == "1.2.840.10008.1.2.4.50") {
                File.WriteAllBytes(target, Fragments(d, i.PixelOffset));
                return;
            }

            // Colour, uncompressed, 8 bits a channel (Will-Master's oldest films
            // are stored this way): the picture as it is, no window to apply.
            if (i.PixelLength >= 0 && i.SamplesPerPixel == 3 && i.BitsAllocated == 8) {
                int n = i.Rows * i.Columns;
                if (n <= 0 || i.PixelLength < (long)n * 3 || i.PixelOffset + (long)n * 3 > d.Length)
                    throw new InvalidDataException("DICOM pixel data is shorter than Rows x Columns.");
                if (i.Photometric != "RGB") throw new NotSupportedException("Unsupported colour layout: " + i.Photometric);
                using (Bitmap bmp = new Bitmap(i.Columns, i.Rows, PixelFormat.Format24bppRgb)) {
                    BitmapData bd = bmp.LockBits(new Rectangle(0, 0, i.Columns, i.Rows), ImageLockMode.WriteOnly, bmp.PixelFormat);
                    byte[] line = new byte[bd.Stride];
                    for (int y = 0; y < i.Rows; y++) {
                        for (int x = 0; x < i.Columns; x++) {
                            long k = (long)y * i.Columns + x;
                            // PlanarConfiguration 0: R G B per pixel; 1: all R, then all G, then all B.
                            long r = i.PlanarConfiguration == 1 ? i.PixelOffset + k : i.PixelOffset + k * 3;
                            long g = i.PlanarConfiguration == 1 ? i.PixelOffset + n + k : r + 1;
                            long b = i.PlanarConfiguration == 1 ? i.PixelOffset + 2L * n + k : r + 2;
                            line[x * 3] = d[b]; line[x * 3 + 1] = d[g]; line[x * 3 + 2] = d[r];
                        }
                        Marshal.Copy(line, 0, IntPtr.Add(bd.Scan0, y * bd.Stride), bd.Stride);
                    }
                    bmp.UnlockBits(bd);
                    SaveJpeg(bmp, target, quality);
                }
                return;
            }

            int[] stored = ReadStored(d, i);
            int count = stored.Length;
            int bits = i.BitsStored > 0 ? i.BitsStored : i.BitsAllocated;
            int mask = (1 << bits) - 1;
            double[] values = new double[count];
            double min = double.MaxValue, max = double.MinValue;
            for (int k = 0; k < count; k++) {
                int raw = stored[k] & mask;
                if (i.PixelRepresentation == 1 && (raw & (1 << (bits - 1))) != 0) raw -= (1 << bits);
                double m = raw * i.Slope + i.Intercept;
                values[k] = m;
                if (m < min) min = m;
                if (m > max) max = m;
            }

            // Prefer the window stored by the scanner; fall back to min/max.
            double low, span;
            if (i.WindowWidth > 1) {
                low = i.WindowCenter - 0.5 - (i.WindowWidth - 1) / 2.0;
                span = i.WindowWidth - 1;
            } else {
                low = min;
                span = Math.Max(1.0, max - min);
            }
            bool invert = i.Photometric == "MONOCHROME1";

            using (Bitmap bmp = new Bitmap(i.Columns, i.Rows, PixelFormat.Format24bppRgb)) {
                BitmapData bd = bmp.LockBits(new Rectangle(0, 0, i.Columns, i.Rows), ImageLockMode.WriteOnly, bmp.PixelFormat);
                byte[] line = new byte[bd.Stride];
                for (int y = 0; y < i.Rows; y++) {
                    for (int x = 0; x < i.Columns; x++) {
                        double s = (values[y * i.Columns + x] - low) / span * 255.0;
                        byte gray = (byte)(s <= 0 ? 0 : s >= 255 ? 255 : s + 0.5);
                        if (invert) gray = (byte)(255 - gray);
                        line[x * 3] = gray; line[x * 3 + 1] = gray; line[x * 3 + 2] = gray;
                    }
                    Marshal.Copy(line, 0, IntPtr.Add(bd.Scan0, y * bd.Stride), bd.Stride);
                }
                bmp.UnlockBits(bd);
                SaveJpeg(bmp, target, quality);
            }
        }

        public static void SaveJpeg(Image image, string target, int quality) {
            foreach (ImageCodecInfo codec in ImageCodecInfo.GetImageEncoders()) {
                if (codec.FormatID != ImageFormat.Jpeg.Guid) continue;
                using (EncoderParameters ps = new EncoderParameters(1)) {
                    ps.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                    image.Save(target, codec, ps);
                }
                return;
            }
            throw new InvalidOperationException("No JPEG encoder available.");
        }
    }

    // Lossless JPEG (ITU T.81 Annex H: SOF3, Huffman coded, one component),
    // the way DICOM transfer syntaxes 1.2.840.10008.1.2.4.57 and .70 carry
    // 16-bit grayscale. .NET's own JPEG decoder only reads 8-bit baseline.
    // Checked sample for sample against ffmpeg's decoder on Will-Master films
    // (2026-12-10).
    public static class LosslessJpeg {
        sealed class Table { public int[] Min = new int[18], Max = new int[18], Ptr = new int[18]; public byte[] Val; }

        public static int[] Decode(byte[] s, out int width, out int height) {
            if (s.Length < 4 || s[0] != 0xFF || s[1] != 0xD8) throw new InvalidDataException("Not a JPEG stream.");
            int p = 2, precision = 0, restart = 0;
            width = 0; height = 0;
            Table[] tables = new Table[4];
            while (true) {
                while (p < s.Length && s[p] != 0xFF) p++;
                while (p < s.Length && s[p] == 0xFF) p++;
                if (p + 2 >= s.Length) throw new InvalidDataException("JPEG stream ends before the image data.");
                int marker = s[p++];
                if (marker == 0xD8 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7)) continue;
                if (marker == 0xD9) throw new InvalidDataException("JPEG stream ends before the image data.");
                int len = (s[p] << 8) | s[p + 1];
                int q = p + 2, end = p + len;
                if (len < 2 || end > s.Length) throw new InvalidDataException("JPEG stream is truncated.");
                if (marker == 0xC3) {
                    precision = s[q]; height = (s[q + 1] << 8) | s[q + 2]; width = (s[q + 3] << 8) | s[q + 4];
                    if (s[q + 5] != 1) throw new NotSupportedException("Lossless JPEG with " + s[q + 5] + " components is not supported.");
                    if (precision < 2 || precision > 16 || width <= 0 || height <= 0) throw new InvalidDataException("Lossless JPEG header is not valid.");
                } else if (marker == 0xC4) {
                    while (q < end) {
                        int tc = s[q] >> 4, th = s[q] & 15; q++;
                        int[] bits = new int[17]; int total = 0;
                        for (int l = 1; l <= 16; l++) { bits[l] = s[q++]; total += bits[l]; }
                        if (th > 3 || q + total > end) throw new InvalidDataException("JPEG Huffman table is not valid.");
                        Table t = new Table(); t.Val = new byte[total];
                        Array.Copy(s, q, t.Val, 0, total); q += total;
                        int code = 0, k = 0;
                        for (int l = 1; l <= 16; l++) {
                            if (bits[l] == 0) { t.Max[l] = -1; }
                            else { t.Ptr[l] = k; t.Min[l] = code; code += bits[l]; k += bits[l]; t.Max[l] = code - 1; }
                            code <<= 1;
                        }
                        t.Max[17] = int.MaxValue;
                        if (tc == 0) tables[th] = t;
                    }
                } else if (marker == 0xDD) {
                    restart = (s[q] << 8) | s[q + 1];
                } else if (marker == 0xDA) {
                    if (precision == 0) throw new InvalidDataException("JPEG scan comes before its frame header.");
                    if (s[q] != 1) throw new NotSupportedException("Lossless JPEG with " + s[q] + " components in a scan is not supported.");
                    Table t = tables[s[q + 2] >> 4];
                    if (t == null) throw new InvalidDataException("JPEG scan uses a Huffman table that is not defined.");
                    return Scan(s, end, width, height, precision, s[q + 3], s[q + 5] & 15, restart, t);
                } else if (marker >= 0xC0 && marker <= 0xCF && marker != 0xC8 && marker != 0xCC) {
                    throw new NotSupportedException("JPEG process 0x" + marker.ToString("X2") + " is not the lossless Huffman one (0xC3).");
                }
                p = end;
            }
        }

        static int[] Scan(byte[] s, int pos, int width, int height, int precision, int predictor, int pt, int restart, Table t) {
            if (predictor < 1 || predictor > 7) throw new NotSupportedException("Lossless JPEG predictor " + predictor + " is not supported.");
            if (restart > 0 && restart % width != 0) throw new NotSupportedException("Lossless JPEG restart interval that is not whole lines is not supported.");
            int[] px = new int[width * height];
            int initial = 1 << (precision - pt - 1);
            uint buf = 0; int cnt = 0;
            bool firstLine = true;
            for (int y = 0; y < height; y++) {
                int row = y * width;
                if (restart > 0 && y > 0 && row % restart == 0) {
                    // RSTn: drop the padding bits, step over the marker, predict as at the start.
                    cnt = 0;
                    while (pos + 1 < s.Length && !(s[pos] == 0xFF && s[pos + 1] >= 0xD0 && s[pos + 1] <= 0xD7)) pos++;
                    pos += 2;
                    firstLine = true;
                }
                for (int x = 0; x < width; x++) {
                    // Huffman code of the difference's size category.
                    int code = 0, l = 0;
                    do {
                        if (cnt == 0) { buf = Next(s, ref pos); cnt = 8; }
                        cnt--; code = (code << 1) | (int)((buf >> cnt) & 1); l++;
                    } while (code > t.Max[l]);
                    if (l > 16) throw new InvalidDataException("JPEG image data is damaged (no such Huffman code).");
                    int size = t.Val[t.Ptr[l] + code - t.Min[l]];
                    int diff;
                    if (size == 0) diff = 0;
                    else if (size == 16) diff = 32768;
                    else {
                        int v = 0;
                        for (int n = size; n > 0; n--) {
                            if (cnt == 0) { buf = Next(s, ref pos); cnt = 8; }
                            cnt--; v = (v << 1) | (int)((buf >> cnt) & 1);
                        }
                        diff = v < (1 << (size - 1)) ? v - (1 << size) + 1 : v;
                    }
                    int pred;
                    if (firstLine) pred = x == 0 ? initial : px[row + x - 1];
                    else if (x == 0) pred = px[row - width];
                    else {
                        int ra = px[row + x - 1], rb = px[row - width + x], rc = px[row - width + x - 1];
                        switch (predictor) {
                            case 1: pred = ra; break;
                            case 2: pred = rb; break;
                            case 3: pred = rc; break;
                            case 4: pred = ra + rb - rc; break;
                            case 5: pred = ra + ((rb - rc) >> 1); break;
                            case 6: pred = rb + ((ra - rc) >> 1); break;
                            default: pred = (ra + rb) >> 1; break;
                        }
                    }
                    px[row + x] = (pred + diff) & 0xFFFF;
                }
                firstLine = false;
            }
            if (pt > 0) for (int k = 0; k < px.Length; k++) px[k] = (px[k] << pt) & 0xFFFF;
            return px;
        }

        // The next byte of entropy-coded data: FF 00 stands for FF; at a marker
        // (or the end) the data is over, and zeros are handed out instead.
        static uint Next(byte[] s, ref int pos) {
            if (pos >= s.Length) return 0;
            int b = s[pos];
            if (b != 0xFF) { pos++; return (uint)b; }
            if (pos + 1 < s.Length && s[pos + 1] == 0) { pos += 2; return 0xFF; }
            return 0;
        }
    }
}
'@
}

# Returns the rendering-related header fields of a DICOM file.
function Get-DicomInfo {
    param([Parameter(Mandatory)][string]$Path)
    return [EzDentDicom.Converter]::Parse([IO.File]::ReadAllBytes($Path))
}

# Converts an EzDent-i image file (.dcm or an older .bmp) to an 8-bit JPEG.
# $OutFile must be a full path: .NET resolves relative paths against the
# process directory, not PowerShell's current location.
function ConvertTo-PanoJpeg {
    param(
        [Parameter(Mandatory)][string]$SourceFile,
        [Parameter(Mandatory)][string]$OutFile,
        [int]$Quality = 92
    )
    switch ([IO.Path]::GetExtension($SourceFile).ToLowerInvariant()) {
        '.dcm' { [EzDentDicom.Converter]::ToJpeg($SourceFile, $OutFile, $Quality) }
        { $_ -in '.bmp', '.png', '.tif', '.tiff' } {
            $img = [System.Drawing.Image]::FromFile($SourceFile)
            try { [EzDentDicom.Converter]::SaveJpeg($img, $OutFile, $Quality) } finally { $img.Dispose() }
        }
        { $_ -in '.jpg', '.jpeg' } { Copy-Item -LiteralPath $SourceFile -Destination $OutFile -Force }
        default { throw "不支援的影像格式：$SourceFile" }
    }
}
