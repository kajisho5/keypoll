using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Keypoll.Core;
using ComTypes = System.Runtime.InteropServices.ComTypes;

namespace Keypoll.Receiver;

/// <summary>
/// 通信部品が持つ機能の定義（名前、番号、引数）と、旧ソフトの設定ファイルの中身を、文字のファイルに書き出す。
/// 実機での投票の受け取りと LAN 接続を、推測ではなく定義に合わせて作るための調べ物。
/// 通信部品そのものは写さない。読むだけで、PC の設定は変えない。
/// </summary>
public static class VendorReport
{
    private const int RegKindNone = 2;
    private const int MaxListedFiles = 2000;
    private const long MaxSettingsFileBytes = 64 * 1024;
    private static readonly HashSet<string> Plumbing = new(StringComparer.Ordinal)
    {
        "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke",
    };

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void LoadTypeLibEx(string file, int regKind, out ComTypes.ITypeLib typeLib);

    public static bool IsExpected(Exception ex) =>
        ex is DeviceException or IOException or UnauthorizedAccessException or COMException;

    public static string DefaultPath() =>
        Path.Combine(CommLog.Folder, $"vendor-report-{DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)}.txt");

    /// <param name="folder">取り出した旧ソフトのファイルがあるフォルダ。</param>
    /// <param name="library">定義を読む部品。null ならフォルダの中の通信部品。</param>
    public static void Write(string folder, string? library, string outputPath)
    {
        if (!Directory.Exists(folder)) throw new DeviceException($"フォルダが見つかりません。（{folder}）");
        library ??= VendorLibrary.FindDll(folder)
            ?? throw new DeviceException($"通信部品（{VendorLibrary.DllName}）が見つかりません。先に「旧ソフトのインストーラーから通信部品を取り込む」を行ってください。");
        if (!File.Exists(library)) throw new DeviceException($"部品のファイルが見つかりません。（{library}）");

        var sb = new StringBuilder();
        sb.AppendLine("keypoll 通信部品の調べ書き");
        sb.AppendLine(CultureInfo.InvariantCulture, $"作った日時: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        sb.AppendLine(CultureInfo.InvariantCulture, $"フォルダ: {folder}");
        sb.AppendLine(CultureInfo.InvariantCulture, $"部品: {library}（{new FileInfo(library).Length} バイト）");
        sb.AppendLine();
        sb.AppendLine("==== 機能の定義 ====");
        sb.Append(DescribeTypeLibrary(library));
        sb.AppendLine();
        sb.AppendLine("==== ファイルの一覧 ====");
        AppendFileList(sb, folder);
        sb.AppendLine();
        sb.AppendLine("==== 設定ファイルの中身（.ini） ====");
        AppendSettingsFiles(sb, folder);

        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outputPath))!);
        File.WriteAllText(outputPath, sb.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
    }

    /// <summary>部品に埋め込まれた定義（タイプ ライブラリ）を読み、文字にする。</summary>
    public static string DescribeTypeLibrary(string path)
    {
        ComTypes.ITypeLib lib;
        try
        {
            LoadTypeLibEx(path, RegKindNone, out lib);
        }
        catch (COMException ex)
        {
            throw new DeviceException($"部品から機能の定義を読めませんでした。（0x{ex.HResult:X8} {ex.Message}）", ex);
        }
        try
        {
            var sb = new StringBuilder();
            lib.GetDocumentation(-1, out var libName, out var libDoc, out _, out _);
            lib.GetLibAttr(out var attrPtr);
            try
            {
                var attr = Marshal.PtrToStructure<ComTypes.TYPELIBATTR>(attrPtr);
                sb.AppendLine(CultureInfo.InvariantCulture, $"ライブラリ {libName} {{{attr.guid}}} {attr.wMajorVerNum}.{attr.wMinorVerNum} {libDoc}");
            }
            finally
            {
                lib.ReleaseTLibAttr(attrPtr);
            }
            var count = lib.GetTypeInfoCount();
            for (var i = 0; i < count; i++)
            {
                lib.GetTypeInfo(i, out var info);
                try
                {
                    DescribeType(sb, info);
                }
                finally
                {
                    Marshal.ReleaseComObject(info);
                }
            }
            return sb.ToString();
        }
        finally
        {
            Marshal.ReleaseComObject(lib);
        }
    }

    private static void DescribeType(StringBuilder sb, ComTypes.ITypeInfo info)
    {
        info.GetDocumentation(-1, out var name, out var doc, out _, out _);
        info.GetTypeAttr(out var attrPtr);
        try
        {
            var attr = Marshal.PtrToStructure<ComTypes.TYPEATTR>(attrPtr);
            sb.AppendLine();
            sb.AppendLine($"[{attr.typekind}] {name} {{{attr.guid}}} {doc}".TrimEnd());
            for (var i = 0; i < attr.cImplTypes; i++)
            {
                info.GetRefTypeOfImplType(i, out var href);
                info.GetImplTypeFlags(i, out var flags);
                sb.AppendLine(CultureInfo.InvariantCulture, $"  実装 {ReferencedName(info, href)} ({flags})");
            }
            for (var i = 0; i < attr.cFuncs; i++) DescribeFunction(sb, info, i);
            for (var i = 0; i < attr.cVars; i++) DescribeVariable(sb, info, i);
        }
        finally
        {
            info.ReleaseTypeAttr(attrPtr);
        }
    }

    private static void DescribeFunction(StringBuilder sb, ComTypes.ITypeInfo info, int index)
    {
        info.GetFuncDesc(index, out var descPtr);
        try
        {
            var desc = Marshal.PtrToStructure<ComTypes.FUNCDESC>(descPtr);
            var names = new string[desc.cParams + 1];
            info.GetNames(desc.memid, names, names.Length, out var got);
            var name = got > 0 ? names[0] : "?";
            if (Plumbing.Contains(name)) return;
            var parts = new List<string>();
            var size = Marshal.SizeOf<ComTypes.ELEMDESC>();
            for (var p = 0; p < desc.cParams; p++)
            {
                var elem = Marshal.PtrToStructure<ComTypes.ELEMDESC>(desc.lprgelemdescParam + p * size);
                var paramName = p + 1 < got ? names[p + 1] : $"arg{p + 1}";
                var flags = elem.desc.paramdesc.wParamFlags;
                var direction = flags == ComTypes.PARAMFLAG.PARAMFLAG_NONE ? "" : $"[{flags}] ";
                parts.Add($"{direction}{TypeName(info, elem.tdesc)} {paramName}");
            }
            sb.AppendLine(CultureInfo.InvariantCulture,
                $"  {desc.invkind} {name}({string.Join(", ", parts)}) : {TypeName(info, desc.elemdescFunc.tdesc)}　番号={desc.memid}");
        }
        finally
        {
            info.ReleaseFuncDesc(descPtr);
        }
    }

    private static void DescribeVariable(StringBuilder sb, ComTypes.ITypeInfo info, int index)
    {
        info.GetVarDesc(index, out var descPtr);
        try
        {
            var desc = Marshal.PtrToStructure<ComTypes.VARDESC>(descPtr);
            var names = new string[1];
            info.GetNames(desc.memid, names, 1, out var got);
            var name = got > 0 ? names[0] : "?";
            if (desc.varkind == ComTypes.VARKIND.VAR_CONST)
            {
                var value = Marshal.GetObjectForNativeVariant(desc.desc.lpvarValue);
                sb.AppendLine(CultureInfo.InvariantCulture, $"  {name} = {Convert.ToString(value, CultureInfo.InvariantCulture)}");
            }
            else
            {
                sb.AppendLine(CultureInfo.InvariantCulture, $"  {desc.varkind} {TypeName(info, desc.elemdescVar.tdesc)} {name}　番号={desc.memid}");
            }
        }
        finally
        {
            info.ReleaseVarDesc(descPtr);
        }
    }

    private static string TypeName(ComTypes.ITypeInfo info, ComTypes.TYPEDESC type)
    {
        var vt = (VarEnum)type.vt;
        switch (vt)
        {
            case VarEnum.VT_PTR:
                return TypeName(info, Marshal.PtrToStructure<ComTypes.TYPEDESC>(type.lpValue)) + "*";
            case VarEnum.VT_SAFEARRAY:
                return TypeName(info, Marshal.PtrToStructure<ComTypes.TYPEDESC>(type.lpValue)) + "[]";
            case VarEnum.VT_USERDEFINED:
                return ReferencedName(info, unchecked((int)type.lpValue.ToInt64()));
            default:
                return vt.ToString();
        }
    }

    private static string ReferencedName(ComTypes.ITypeInfo info, int href)
    {
        try
        {
            info.GetRefTypeInfo(href, out var referenced);
            try
            {
                referenced.GetDocumentation(-1, out var name, out _, out _, out _);
                return name;
            }
            finally
            {
                Marshal.ReleaseComObject(referenced);
            }
        }
        catch (COMException ex)
        {
            // ほかの部品にある型で、この PC ではたどれない物。名前の代わりに理由を書く
            return $"(たどれない型 0x{ex.HResult:X8})";
        }
    }

    private static void AppendFileList(StringBuilder sb, string folder)
    {
        var listed = 0;
        foreach (var file in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories).OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
        {
            if (listed == MaxListedFiles)
            {
                sb.AppendLine(CultureInfo.InvariantCulture, $"（{MaxListedFiles} 個を超えたため、ここまで）");
                break;
            }
            sb.AppendLine(CultureInfo.InvariantCulture, $"{Path.GetRelativePath(folder, file)}　{new FileInfo(file).Length}");
            listed++;
        }
    }

    private static void AppendSettingsFiles(StringBuilder sb, string folder)
    {
        var any = false;
        foreach (var file in Directory.EnumerateFiles(folder, "*.ini", SearchOption.AllDirectories).OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
        {
            any = true;
            var length = new FileInfo(file).Length;
            sb.AppendLine(CultureInfo.InvariantCulture, $"---- {Path.GetRelativePath(folder, file)}（{length} バイト） ----");
            if (length > MaxSettingsFileBytes)
            {
                sb.AppendLine("（大きいため、中身は省いた）");
                continue;
            }
            sb.AppendLine(Decode(File.ReadAllBytes(file)).TrimEnd());
        }
        if (!any) sb.AppendLine("（.ini のファイルは無かった）");
    }

    /// <summary>文字の種類が分からないファイルを読む。UTF-16 と UTF-8 を試し、だめなら1バイト1文字で読む（英数字の設定名は読める）。</summary>
    public static string Decode(byte[] bytes)
    {
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        try
        {
            var text = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
            return text.Length > 0 && text[0] == '﻿' ? text[1..] : text;
        }
        catch (DecoderFallbackException)
        {
            return "（UTF-8 ではないため、1バイトを1文字として読んだ。日本語などは崩れる）" + Environment.NewLine + Encoding.Latin1.GetString(bytes);
        }
    }
}
