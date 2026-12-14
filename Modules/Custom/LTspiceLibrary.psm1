<#
Unpacks the LTspice component library (LTspiceLib.db) into the folder tree LTspice
itself would write under %LOCALAPPDATA%\LTspice on first start. Used by
Recipes/ltspiceconfig.yaml at packaging time; nothing here runs on clients.

LTspiceLib.db is a SQLite file. Each row of its nodes table is a file or folder,
versioned by the LTspice release it applies to (min_ltspice = major*1000000 +
minor*1000 + patch). A file's contents are a qCompress blob: a 4-byte big-endian
length, then a zlib stream. Windows ships SQLite as winsqlite3.dll, so this needs no
external tools.
#>

$script:LTspiceLibrarySource = @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;

public static class YardstickLTspiceLibrary {
    const string Sqlite = "winsqlite3.dll";
    // winsqlite3.dll exports __stdcall functions; the convention only matters in 32-bit processes.
    const CallingConvention Convention = CallingConvention.StdCall;
    const int SQLITE_OPEN_READONLY = 1;
    const int SQLITE_ROW = 100;
    const int SQLITE_DONE = 101;

    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_open_v2(byte[] filename, out IntPtr db, int flags, IntPtr vfs);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_close(IntPtr db);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern IntPtr sqlite3_errmsg(IntPtr db);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_prepare_v2(IntPtr db, byte[] sql, int n, out IntPtr st, IntPtr tail);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_step(IntPtr st);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_finalize(IntPtr st);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern long sqlite3_column_int64(IntPtr st, int i);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern IntPtr sqlite3_column_text(IntPtr st, int i);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern IntPtr sqlite3_column_blob(IntPtr st, int i);
    [DllImport(Sqlite, CallingConvention = Convention)] static extern int sqlite3_column_bytes(IntPtr st, int i);

    // SQLite takes and returns UTF-8, not the ANSI code page.
    static byte[] Utf8(string s) { return Encoding.UTF8.GetBytes(s + "\0"); }

    static string Text(IntPtr st, int i) {
        IntPtr p = sqlite3_column_text(st, i);
        if (p == IntPtr.Zero) return null;
        byte[] b = new byte[sqlite3_column_bytes(st, i)];
        Marshal.Copy(p, b, 0, b.Length);
        return Encoding.UTF8.GetString(b);
    }

    static byte[] Blob(IntPtr st, int i) {
        IntPtr p = sqlite3_column_blob(st, i);
        int n = sqlite3_column_bytes(st, i);
        byte[] b = new byte[n];
        if (n > 0 && p != IntPtr.Zero) Marshal.Copy(p, b, 0, n);
        return b;
    }

    static string Error(IntPtr db, string what) {
        IntPtr p = sqlite3_errmsg(db);
        return what + (p == IntPtr.Zero ? "" : ": " + Marshal.PtrToStringUTF8(p));
    }

    static List<object[]> Query(IntPtr db, string sql, Func<IntPtr, object[]> read) {
        IntPtr st;
        if (sqlite3_prepare_v2(db, Utf8(sql), -1, out st, IntPtr.Zero) != 0) throw new InvalidOperationException(Error(db, "Unexpected library database schema"));
        var rows = new List<object[]>();
        try {
            int rc;
            while ((rc = sqlite3_step(st)) == SQLITE_ROW) rows.Add(read(st));
            if (rc != SQLITE_DONE) throw new InvalidOperationException(Error(db, "Could not read the library database"));
        } finally { sqlite3_finalize(st); }
        return rows;
    }

    // qCompress: 4-byte big-endian length, then a zlib stream (2-byte header, deflate data, Adler-32).
    // Empty files are stored as nothing, or as the 4-byte length alone.
    static byte[] Inflate(byte[] blob, string relPath) {
        if (blob.Length == 0 || blob.Length == 4) return new byte[0];
        if (blob.Length < 6) throw new InvalidDataException("Truncated compressed data for " + relPath);
        using (var ms = new MemoryStream(blob, 6, blob.Length - 6))
        using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
        using (var outMs = new MemoryStream()) {
            ds.CopyTo(outMs);
            return outMs.ToArray();
        }
    }

    static uint[] table;
    static uint Crc32(byte[] data) {
        if (table == null) {
            var t = new uint[256];
            for (uint i = 0; i < 256; i++) { uint c = i; for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1; t[i] = c; }
            table = t;
        }
        uint crc = 0xFFFFFFFFu;
        foreach (byte b in data) crc = table[(crc ^ b) & 0xFF] ^ (crc >> 8);
        return ~crc;
    }

    // Writes the library tree for one LTspice release under root and returns the relative paths
    // (folders end in a backslash). Throws on any size or CRC-32 mismatch, or on a path that
    // would land outside root.
    public static string[] Extract(string dbPath, string root, long ltspiceVersion) {
        string rootFull = Path.GetFullPath(root).TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
        IntPtr db;
        if (sqlite3_open_v2(Utf8(dbPath), out db, SQLITE_OPEN_READONLY, IntPtr.Zero) != 0) {
            string message = Error(db, "Could not open " + dbPath);
            sqlite3_close(db);
            throw new InvalidOperationException(message);
        }
        var rel = new List<string>();
        try {
            // Every row, so a path resolves even through a folder row superseded for this release.
            var parent = new Dictionary<long, long>();
            var name = new Dictionary<long, string>();
            foreach (var r in Query(db, "SELECT id, COALESCE(parent_id, 0), name FROM nodes",
                    st => new object[] { sqlite3_column_int64(st, 0), sqlite3_column_int64(st, 1), Text(st, 2) })) {
                parent[(long)r[0]] = (long)r[1];
                name[(long)r[0]] = (string)r[2];
            }

            // The newest row for each path that applies to this release, unless it marks a removal.
            string sql = "SELECT n.id, n.is_directory, n.size, n.crc, n.created_at, n.bin FROM nodes n " +
                "WHERE n.Remove = 0 AND n.min_ltspice = (SELECT MAX(m.min_ltspice) FROM nodes m WHERE m.parent_id IS n.parent_id AND m.name = n.name AND m.min_ltspice <= " +
                ltspiceVersion.ToString(CultureInfo.InvariantCulture) + ") ORDER BY n.id";
            var rows = Query(db, sql, st => sqlite3_column_int64(st, 1) != 0
                ? new object[] { sqlite3_column_int64(st, 0), true, 0L, 0L, null, null }
                : new object[] { sqlite3_column_int64(st, 0), false, sqlite3_column_int64(st, 2), sqlite3_column_int64(st, 3), Text(st, 4), Blob(st, 5) });

            var cache = new Dictionary<long, string>();
            Func<long, int, string> pathOf = null;
            pathOf = (id, depth) => {
                string cached;
                if (cache.TryGetValue(id, out cached)) return cached;
                string own;
                if (depth > 256 || !name.TryGetValue(id, out own) || string.IsNullOrEmpty(own)) throw new InvalidDataException("Library row " + id + " has no usable name or parent chain.");
                long p = parent[id];
                string r = p == 0 ? own : pathOf(p, depth + 1) + "\\" + own;
                cache[id] = r;
                return r;
            };

            foreach (var row in rows) {
                string relPath = pathOf((long)row[0], 0);
                string full = Path.GetFullPath(Path.Combine(rootFull, relPath.Replace('\\', Path.DirectorySeparatorChar)));
                if (!full.StartsWith(rootFull, StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Library path leaves the destination: " + relPath);
                if ((bool)row[1]) { Directory.CreateDirectory(full); rel.Add(relPath + "\\"); continue; }
                long size = (long)row[2];
                byte[] data = Inflate((byte[])row[5], relPath);
                if (data.Length != size) throw new InvalidDataException("Size mismatch for " + relPath);
                if (Crc32(data) != (uint)(long)row[3]) throw new InvalidDataException("CRC-32 mismatch for " + relPath);
                Directory.CreateDirectory(Path.GetDirectoryName(full));
                File.WriteAllBytes(full, data);
                DateTime stamp;
                if (row[4] != null && DateTime.TryParse((string)row[4], CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out stamp)) File.SetLastWriteTimeUtc(full, stamp);
                rel.Add(relPath);
            }
        } finally { sqlite3_close(db); }
        return rel.ToArray();
    }
}
'@

function Expand-LTspiceLibrary {
    <#
    .SYNOPSIS
    Unpacks an LTspiceLib.db into the component tree for one LTspice release.

    .PARAMETER DatabasePath
    The unpacked (not .gz) LTspiceLib.db.

    .PARAMETER Destination
    Folder to write the tree into; created as needed.

    .PARAMETER LTspiceVersion
    The LTspice release as major*1000000 + minor*1000 + patch (26.2.1 is 26002001).

    .OUTPUTS
    The relative paths written, with folders ending in a backslash.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory)]
        [string]$DatabasePath,
        [Parameter(Mandatory)]
        [string]$Destination,
        [Parameter(Mandatory)]
        [long]$LTspiceVersion
    )

    # Compiled on first use, so importing Yardstick doesn't pay for it.
    if (-not ('YardstickLTspiceLibrary' -as [type])) {
        Add-Type -TypeDefinition $script:LTspiceLibrarySource
    }
    $database = (Resolve-Path -LiteralPath $DatabasePath -ErrorAction Stop).ProviderPath
    $root = $PSCmdlet.GetUnresolvedProviderPathFromPSPath($Destination)
    [YardstickLTspiceLibrary]::Extract($database, $root, $LTspiceVersion)
}

Export-ModuleMember -Function Expand-LTspiceLibrary
