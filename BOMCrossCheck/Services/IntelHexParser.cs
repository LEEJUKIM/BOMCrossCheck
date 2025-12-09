using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;

namespace BOMCrossCheck
{
    public static class IntelHexParser
    {
        /// <summary>
        /// Intel HEX 라인을 파싱하여 절대 주소 순서로 병합된 바이트 리스트를 반환.
        /// 주소가 뛰는 구간은 0x00으로 채움.
        /// </summary>
        public static List<byte> Parse(IEnumerable<string> lines)
        {
            var buffer = new List<byte>(1024);
            uint upper = 0; // Extended Linear Address

            foreach (var rawLine in lines)
            {
                string line = rawLine.Trim();
                if (string.IsNullOrEmpty(line)) continue;
                if (line[0] != ':') throw new FormatException("Invalid record start");

                string payload = line.Substring(1);

                // 홀수 길이면 잘못된 16진수라 간주 → 파싱 종료
                if (payload.Length % 2 != 0)
                {
                    Console.WriteLine($"[INFO] Invalid hex length → parsing stopped at line: {line}");
                    break;
                }

                var rec = HexToBytes(payload);

                // 최소 4바이트(Length + AddrHi + AddrLo + Type) 미만이면 종료
                if (rec.Length < 4)
                {
                    Console.WriteLine($"[INFO] Incomplete record header → parsing stopped at line: {line}");
                    break;
                }

                int byteCount = rec[0];
                int addrHigh = rec[1];
                int addrLow = rec[2];
                int recordType = rec[3];

                // 데이터 길이 검증 (체크섬 유무 모두 허용)
                int expectedWithChecksum = 4 + byteCount + 1;
                int expectedWithoutChecksum = 4 + byteCount;

                if (rec.Length != expectedWithChecksum && rec.Length != expectedWithoutChecksum)
                {
                    Console.WriteLine($"[INFO] Record length mismatch → parsing stopped at line: {line}");
                    break;
                }

                // 데이터/체크섬 분리 (체크섬은 무시)
                var data = new byte[byteCount];
                Array.Copy(rec, 4, data, 0, byteCount);
                // byte checksumIgnored = (rec.Length == expectedWithChecksum) ? rec[4 + byteCount] : (byte)0; // 사용 안 함

                ushort offset = (ushort)((addrHigh << 8) | addrLow);
                uint absoluteBase = (upper << 16) | (uint)offset;

                switch (recordType)
                {
                    case 0x00: // Data
                        EnsureCapacity(buffer, (int)(absoluteBase + (uint)data.Length));
                        for (int i = 0; i < data.Length; i++)
                            buffer[(int)absoluteBase + i] = data[i];
                        break;

                    case 0x01: // EOF
                        Console.WriteLine("[INFO] EOF record found → parsing finished");
                        return buffer;

                    case 0x04: // Extended Linear Address
                        if (byteCount == 2)
                        {
                            upper = (uint)((data[0] << 8) | data[1]);
                        }
                        break;

                    default:
                        Console.WriteLine($"[INFO] Unsupported record type {recordType:X2} → parsing stopped");
                        return buffer;
                }
            }

            return buffer;
        }

        private static void EnsureCapacity(List<byte> buf, int size)
        {
            if (buf.Count >= size) return;
            int add = size - buf.Count;
            // 빈 구간은 0x00으로 채움
            buf.AddRange(Enumerable.Repeat((byte)0x00, add));
        }

        private static byte[] HexToBytes(string hex)
        {
            if (hex.Length % 2 != 0) throw new FormatException("Odd-length hex");

            var arr = new byte[hex.Length / 2];
            for (int i = 0; i < arr.Length; i++)
            {
                arr[i] = byte.Parse(hex.Substring(i * 2, 2),
                                    NumberStyles.HexNumber,
                                    CultureInfo.InvariantCulture);
            }
            return arr;
        }

        public static DataTable BuildHexDataTable(List<byte> bytes)
        {
            var table = new DataTable();
            table.Columns.Add("Byte", typeof(int));
            table.Columns.Add("Value (Hex)", typeof(string));

            for (int i = 0; i < bytes.Count; i++)
            {
                table.Rows.Add(i, bytes[i].ToString("X2"));
            }
            return table;
        }
    }
}

