# dicomlib.ps1
# Minimal DICOM -> JPEG converter for EzDent-i panoramic films, using only
# .NET (System.Drawing) -- no extra dependency. Compiled C# because looping
# over several million 16-bit pixels in plain PowerShell is far too slow.
#
# Supported: little-endian uncompressed grayscale (implicit or explicit VR),
# and single-frame baseline JPEG. Anything else throws with the transfer
# syntax in the message instead of writing a wrong-looking image.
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

        public static void ToJpeg(string source, string target, int quality) {
            byte[] d = File.ReadAllBytes(source);
            Info i = Parse(d);

            if (i.PixelLength < 0) {
                if (i.TransferSyntax != "1.2.840.10008.1.2.4.50")
                    throw new NotSupportedException("Unsupported compressed DICOM: " + i.TransferSyntax);
                // First item is the offset table; the remaining items are the
                // fragments of the (single) frame.
                MemoryStream jpeg = new MemoryStream();
                long p = i.PixelOffset;
                p += 8 + U32(d, p + 4);
                while (p + 8 <= d.Length && U16(d, p) == 0xFFFE && U16(d, p + 2) == 0xE000) {
                    int n = (int)U32(d, p + 4);
                    jpeg.Write(d, (int)p + 8, n);
                    p += 8 + n;
                }
                File.WriteAllBytes(target, jpeg.ToArray());
                return;
            }

            if (i.SamplesPerPixel != 1 || (i.BitsAllocated != 8 && i.BitsAllocated != 16))
                throw new NotSupportedException("Unsupported pixel layout: samples=" + i.SamplesPerPixel + " bits=" + i.BitsAllocated);
            int bytesPer = i.BitsAllocated / 8;
            int count = i.Rows * i.Columns;
            if (count <= 0 || i.PixelLength < (long)count * bytesPer || i.PixelOffset + (long)count * bytesPer > d.Length)
                throw new InvalidDataException("DICOM pixel data is shorter than Rows x Columns.");

            int bits = i.BitsStored > 0 ? i.BitsStored : i.BitsAllocated;
            int mask = (1 << bits) - 1;
            double[] values = new double[count];
            double min = double.MaxValue, max = double.MinValue;
            for (int k = 0; k < count; k++) {
                long at = i.PixelOffset + (long)k * bytesPer;
                int raw = bytesPer == 2 ? U16(d, at) : d[at];
                raw &= mask;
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
