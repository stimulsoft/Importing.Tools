#region Copyright (C) 2003-2026 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2026 Stimulsoft     							}
{	ALL RIGHTS RESERVED												}
{																	}
{	The entire contents of this file is protected by U.S. and		}
{	International Copyright Laws. Unauthorized reproduction,		}
{	reverse-engineering, and distribution of all or any portion of	}
{	the code contained in this file is strictly prohibited and may	}
{	result in severe civil and criminal penalties and will be		}
{	prosecuted to the maximum extent possible under the law.		}
{																	}
{	RESTRICTIONS													}
{																	}
{	THIS SOURCE CODE AND ALL RESULTING INTERMEDIATE FILES			}
{	ARE CONFIDENTIAL AND PROPRIETARY								}
{	TRADE SECRETS OF Stimulsoft										}
{																	}
{	CONSULT THE END USER LICENSE AGREEMENT FOR INFORMATION ON		}
{	ADDITIONAL RESTRICTIONS.										}
{																	}
{*******************************************************************}
*/
#endregion Copyright (C) 2003-2026 Stimulsoft

using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using STATSTG = System.Runtime.InteropServices.ComTypes.STATSTG;
using IStream = System.Runtime.InteropServices.ComTypes.IStream;

namespace Import.CrystalReports
{
    /// <summary>
    /// Crystal can return a DIB by object name, but it does not expose the corresponding OLE storage.
    /// Replace the embeddings in a disposable copy with distinct four-pixel bitmaps. Crystal resolves
    /// the object and subreport names. Only the original image bytes are passed to the importer.
    /// </summary>
    internal sealed class StiCrystalPictureReader : IDisposable
    {
        #region IDisposable
        public void Dispose()
        {
            try
            {
                if (job > 0)
                {
                    PEClosePrintJob(job);
                    job = 0;
                }
            }
            finally
            {
                try
                {
                    if (engineOpen)
                    {
                        PECloseEngine();
                        engineOpen = false;
                    }
                }
                finally
                {
                    if (copy != null)
                    {
                        try
                        {
                            File.Delete(copy);
                            copy = null;
                        }
                        catch (IOException)
                        {
                            // Crystal can keep a temporary report locked while the engine shuts down.
                        }
                        catch (UnauthorizedAccessException)
                        {
                        }
                    }
                }
            }
        }
        #endregion

        #region Consts
        private const string Engine = "crpe32.dll";
        private const string Cs = "cslibu-3-0.dll";
        private const string RasPrefix = "rassdk://";
        private const int ReadShared = 0x10040;
        private const int ReadExclusive = 0x10;
        private const int WriteExclusive = 0x12;
        private const int Create = 0x1000;
        private const int DibHeader = 40;
        private const int PixelBytes = 12;
        #endregion

        #region Fields
        private readonly Dictionary<string, byte[]> images = new Dictionary<string, byte[]>();
        private string copy;
        private bool initialized;
        private bool engineOpen;
        private short job;
        #endregion

        #region Methods
        internal byte[] Get(string path, string subreport, string name)
        {
            if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(path))
                return null;

            try
            {
                return ReadPicture(path, subreport, name);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                ex is COMException || ex is InvalidDataException || ex is DllNotFoundException ||
                ex is EntryPointNotFoundException || ex is BadImageFormatException)
            {
                // Keep the graphic location formula and the importer's existing missing-image warning.
                return null;
            }
        }

        private byte[] ReadPicture(string path, string subreport, string name)
        {
            if (!initialized)
            {
                initialized = true;
                if (path.StartsWith(RasPrefix, StringComparison.OrdinalIgnoreCase))
                    path = path.Substring(RasPrefix.Length);

                if (!File.Exists(path))
                    return null;

                PrepareCopy(path);
                engineOpen = PEOpenEngine() != 0;
                if (engineOpen)
                    job = PEOpenPrintJobW(copy);
            }

            if (job <= 0)
                return null;

            var main = string.IsNullOrEmpty(subreport);
            var scope = main ? job : PEOpenSubreportW(job, subreport);
            if (scope <= 0)
                return null;

            try
            {
                var handle = PEGetObjectByNameW(scope, name);
                return handle > 0 ? ReadMarker(scope, handle) : null;
            }
            finally
            {
                if (!main)
                    PECloseSubreport(scope);
            }
        }

        private byte[] ReadMarker(short scope, int handle)
        {
            var info = new PictureInfo();
            info.Initialize();
            try
            {
                if (PEGetPictureObjectInfo(scope, handle, ref info) == 0 || info.Kind != 1 ||
                    info.Data == IntPtr.Zero || info.Length < DibHeader + PixelBytes)
                    return null;

                var dib = new byte[DibHeader + PixelBytes];
                Marshal.Copy(info.Data, dib, 0, dib.Length);
                if (BitConverter.ToInt32(dib, 0) != DibHeader || BitConverter.ToInt32(dib, 4) != 4 ||
                    BitConverter.ToInt32(dib, 8) != 1 || BitConverter.ToInt16(dib, 14) != 24)
                    return null;

                var key = BitConverter.ToString(dib, DibHeader, PixelBytes);
                return images.TryGetValue(key, out var bytes) ? bytes : null;
            }
            finally
            {
                if (info.Data != IntPtr.Zero)
                    PEFreeEncapsulatedData(info.Data);
            }
        }

        private static int OpenStorage(string path, out IStorage file)
        {
            if (Environment.Is64BitProcess)
                return OpenStorage64(path, IntPtr.Zero, ReadShared, IntPtr.Zero, 0, out file);

            switch (StiCrystalVersion.Loaded.Major)
            {
                case StiCrystalVersion.XiR2:
                    return OpenStorageXi(path, IntPtr.Zero, ReadShared, IntPtr.Zero, 0, out file);

                case StiCrystalVersion.Crystal2008:
                    return OpenStorage2008(path, IntPtr.Zero, ReadShared, IntPtr.Zero, 0, out file);

                default:
                    return OpenStorage32(path, IntPtr.Zero, ReadShared, IntPtr.Zero, 0, out file);
            }
        }

        private void PrepareCopy(string path)
        {
            var hr = OpenStorage(path, out var source);
            Marshal.ThrowExceptionForHR(hr);
            try
            {
                var file = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".rpt");
                Marshal.ThrowExceptionForHR(StgCreateDocfile(file, WriteExclusive, 0, out var target));
                copy = file;
                try
                {
                    source.CopyTo(0, IntPtr.Zero, IntPtr.Zero, target);
                    ReplaceImages(source, target, true);
                    target.Commit(0);
                }
                finally
                {
                    Marshal.ReleaseComObject(target);
                }
            }
            finally
            {
                Marshal.ReleaseComObject(source);
            }
        }

        private void ReplaceImages(IStorage source, IStorage target, bool main)
        {
            foreach (var entry in Entries(source))
            {
                if (entry.type != 1)
                    continue;

                var name = entry.pwcsName;
                var sub = main && name.StartsWith("Subdocument ", StringComparison.Ordinal);
                if (!sub && !name.StartsWith("Embedding ", StringComparison.Ordinal))
                    continue;

                source.OpenStorage(name, IntPtr.Zero, ReadExclusive, IntPtr.Zero, 0, out var original);
                try
                {
                    if (sub)
                    {
                        target.OpenStorage(name, IntPtr.Zero, WriteExclusive, IntPtr.Zero, 0, out var child);
                        try
                        {
                            ReplaceImages(original, child, false);
                        }
                        finally
                        {
                            Marshal.ReleaseComObject(child);
                        }
                    }
                    else
                    {
                        var token = Guid.NewGuid().ToByteArray();
                        var key = BitConverter.ToString(token, 0, PixelBytes);
                        images.Add(key, ReadImage(original));
                        WriteMarker(target, name, token);
                    }
                }
                finally
                {
                    Marshal.ReleaseComObject(original);
                }
            }
        }

        private static void WriteMarker(IStorage parent, string name, byte[] token)
        {
            parent.CreateStorage(name, WriteExclusive | Create, 0, 0, out var storage);
            try
            {
                var staticDib = new Guid("00000316-0000-0000-C000-000000000046");
                storage.SetClass(ref staticDib);
                var ole = new byte[20];
                ole[0] = 1;
                ole[3] = 2;
                WriteStream(storage, "\u0001Ole", ole);

                // BITMAPFILEHEADER, BITMAPINFOHEADER and a single 24-bit row with no padding.
                const int Header = 14 + DibHeader;
                var bmp = new byte[Header + PixelBytes];
                bmp[0] = (byte)'B';
                bmp[1] = (byte)'M';
                bmp[2] = (byte)bmp.Length;
                bmp[10] = Header;
                bmp[14] = DibHeader;
                bmp[18] = 4;
                bmp[22] = 1;
                bmp[26] = 1;
                bmp[28] = 24;
                bmp[34] = PixelBytes;
                Buffer.BlockCopy(token, 0, bmp, Header, PixelBytes);
                WriteStream(storage, "CONTENTS", bmp);
            }
            finally
            {
                Marshal.ReleaseComObject(storage);
            }
        }

        private static void WriteStream(IStorage storage, string name, byte[] data)
        {
            storage.CreateStream(name, WriteExclusive, 0, 0, out var stream);
            try
            {
                stream.Write(data, data.Length, IntPtr.Zero);
            }
            finally
            {
                Marshal.ReleaseComObject(stream);
            }
        }

        private static byte[] ReadImage(IStorage storage)
        {
            var entries = Entries(storage);
            entries.Sort((x, y) => string.CompareOrdinal(x.pwcsName, y.pwcsName));
            foreach (var entry in entries)
            {
                if (entry.type != 2 || entry.cbSize < 26)
                    continue;

                if (entry.pwcsName == "CONTENTS")
                {
                    var data = Read(storage, entry);
                    if (BitConverter.ToUInt16(data, 0) == 0x4d42 || BitConverter.ToUInt32(data, 0) == 0x9ac6cdd7)
                        return data;
                }
                else if (entry.pwcsName == "\u0001Ole10Native")
                {
                    var raw = Read(storage, entry);
                    var size = BitConverter.ToInt32(raw, 6);
                    if (BitConverter.ToUInt16(raw, 4) != 0x4d42 || size < 26 ||
                        size > raw.Length - 4 || size > BitConverter.ToUInt32(raw, 0))
                        continue;

                    var bmp = new byte[size];
                    Buffer.BlockCopy(raw, 4, bmp, 0, size);
                    return bmp;
                }
            }

            // Some OLE objects store only a WMF presentation of the embedded document.
            foreach (var entry in entries)
            {
                if (entry.type != 2 || entry.cbSize < 58 ||
                    !entry.pwcsName.StartsWith("\u0002OlePres", StringComparison.Ordinal))
                    continue;

                var wmf = ReadPresentation(Read(storage, entry));
                if (wmf != null && BitConverter.ToUInt16(wmf, 2) == 9)
                    return wmf;
            }

            return null;
        }

        private static byte[] ReadPresentation(byte[] data)
        {
            if (data.Length < 40 || BitConverter.ToInt32(data, 0) != -1 || BitConverter.ToInt32(data, 4) != 3)
                return null;

            var target = BitConverter.ToInt32(data, 8);
            if (target < 4 || target > data.Length - 36)
                return null;

            var start = target + 36;
            var length = BitConverter.ToInt32(data, start - 4);
            if (length < 18 || length > data.Length - start)
                return null;

            var wmf = new byte[length];
            Buffer.BlockCopy(data, start, wmf, 0, length);
            return wmf;
        }

        private static List<STATSTG> Entries(IStorage storage)
        {
            storage.EnumElements(0, IntPtr.Zero, 0, out var all);
            var list = new List<STATSTG>();
            try
            {
                while (true)
                {
                    var hr = all.Next(1, out var entry, out var fetched);
                    Marshal.ThrowExceptionForHR(hr);
                    if (fetched != 1)
                        break;
                    list.Add(entry);
                }
                return list;
            }
            finally
            {
                Marshal.ReleaseComObject(all);
            }
        }

        private static byte[] Read(IStorage storage, STATSTG entry)
        {
            if (entry.cbSize <= 0 || entry.cbSize > int.MaxValue)
                throw new InvalidDataException();

            storage.OpenStream(entry.pwcsName, IntPtr.Zero, ReadExclusive, 0, out var stream);
            var length = Marshal.AllocHGlobal(4);
            try
            {
                var bytes = new byte[(int)entry.cbSize];
                stream.Read(bytes, bytes.Length, length);
                if (Marshal.ReadInt32(length) != bytes.Length)
                    throw new EndOfStreamException();
                return bytes;
            }
            finally
            {
                Marshal.FreeHGlobal(length);
                Marshal.ReleaseComObject(stream);
            }
        }
        #endregion

        #region Native methods
        [DllImport("ole32.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int StgCreateDocfile(string name, int mode, int reserved, out IStorage file);

        // The C++ name encodes the pointer width and the wchar_t type used by each SDK.
        [DllImport(Cs, EntryPoint = "?CSStgOpenStorage@CSLib300@@YAJPEB_WPEAUIStorage@@KPEAPEA_WKPEAPEAU2@@Z",
            CallingConvention = CallingConvention.Cdecl, ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int OpenStorage64(string path, IntPtr priority, int mode, IntPtr excluded, int reserved,
            out IStorage file);

        [DllImport(Cs, EntryPoint = "?CSStgOpenStorage@CSLib300@@YAJPB_WPAUIStorage@@KPAPA_WKPAPAU2@@Z",
            CallingConvention = CallingConvention.Cdecl, ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int OpenStorage32(string path, IntPtr priority, int mode, IntPtr excluded, int reserved,
            out IStorage file);

        [DllImport(Cs, EntryPoint = "?CSStgOpenStorage@CSLib300@@YAJPBGPAUIStorage@@KPAPAGKPAPAU2@@Z",
            CallingConvention = CallingConvention.Cdecl, ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int OpenStorage2008(string path, IntPtr priority, int mode, IntPtr excluded, int reserved,
            out IStorage file);

        [DllImport("cslibu-2-1.dll", EntryPoint = "?CSStgOpenStorage@CSLib210@@YAJPBGPAUIStorage@@KPAPAGKPAPAU2@@Z",
            CallingConvention = CallingConvention.Cdecl, ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int OpenStorageXi(string path, IntPtr priority, int mode, IntPtr excluded, int reserved,
            out IStorage file);

        [DllImport(Engine, ExactSpelling = true)]
        private static extern short PEOpenEngine();

        [DllImport(Engine, ExactSpelling = true)]
        private static extern void PECloseEngine();

        [DllImport(Engine, CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern short PEOpenPrintJobW(string path);

        [DllImport(Engine, ExactSpelling = true)]
        private static extern void PEClosePrintJob(short job);

        [DllImport(Engine, CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern short PEOpenSubreportW(short job, string name);

        [DllImport(Engine, ExactSpelling = true)]
        private static extern void PECloseSubreport(short sub);

        [DllImport(Engine, CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int PEGetObjectByNameW(short sub, string name);

        [DllImport(Engine, ExactSpelling = true)]
        private static extern short PEGetPictureObjectInfo(short sub, int handle, ref PictureInfo info);

        [DllImport(Engine, ExactSpelling = true)]
        private static extern void PEFreeEncapsulatedData(IntPtr data);

        #endregion

        #region Interop
        [StructLayout(LayoutKind.Sequential)]
        private struct PictureInfo
        {
            private short size;
            private short kind;
            private IntPtr data;
            private int length;

            public short Kind => kind;
            public IntPtr Data => data;
            public int Length => length;

            public void Initialize()
            {
                size = (short)Marshal.SizeOf(typeof(PictureInfo));
                kind = -1;
            }
        }

        [ComImport]
        [Guid("0000000B-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IStorage
        {
            void CreateStream([MarshalAs(UnmanagedType.LPWStr)] string name, int mode, int r1, int r2,
                out IStream stream);
            void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr reserved, int mode, int flag,
                out IStream stream);
            void CreateStorage([MarshalAs(UnmanagedType.LPWStr)] string name, int mode, int r1, int r2,
                out IStorage storage);
            void OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr priority, int mode,
                IntPtr exclude, int reserved, out IStorage child);
            void CopyTo(int count, IntPtr exclude, IntPtr names, IStorage target);
            void MoveElementTo();
            void Commit(int flags);
            void Revert();
            void EnumElements(int reserved, IntPtr pointer, int flag, out IEnumStat items);
            void DestroyElement();
            void RenameElement();
            void SetElementTimes();
            void SetClass(ref Guid clsid);
        }

        [ComImport]
        [Guid("0000000D-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IEnumStat
        {
            [PreserveSig]
            int Next(int count, out STATSTG stat, out int fetched);
        }
        #endregion
    }
}
