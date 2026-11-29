using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Web.Script.Serialization;
using System.Xml.Serialization;
using Microsoft.Win32;
using MDL.Draw.Chemistry;
using MDL.Draw.Chemistry.IO;
using MDL.Draw.ClipboardAccess;
using MDL.Draw.HeadlessRenderer;
using MDL.Draw.Renderer.Preferences;

namespace BioviaDrawMcp
{
    class Program
    {
        [DllImport("ole32.dll")]
        static extern int OleInitialize(IntPtr pvReserved);

        [DllImport("ole32.dll")]
        static extern void OleUninitialize();

        [DllImport("ole32.dll")]
        static extern int OleGetClipboard(out IDataObject ppDataObj);

        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        static extern int StgCreateDocfile(string pwcsName, uint grfMode, uint reserved, out IntPtr ppstgOpen);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern ushort RegisterClipboardFormat(string lpszFormat);

        static readonly JavaScriptSerializer Json = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 };

        [STAThread]
        static int Main(string[] args)
        {
            Console.InputEncoding = Encoding.UTF8;
            Console.OutputEncoding = Encoding.UTF8;

            if (args.Length < 1)
            {
                WriteJson(new { ok = false, error = "Usage: BioviaEngine.exe <command> [request.json]" });
                return 1;
            }

            string cmd = args[0].ToLowerInvariant();
            var req = new Dictionary<string, object>();
            if (args.Length >= 2 && File.Exists(args[1]))
            {
                string raw = File.ReadAllText(args[1], Encoding.UTF8);
                req = Json.Deserialize<Dictionary<string, object>>(raw) ?? new Dictionary<string, object>();
            }

            OleInitialize(IntPtr.Zero);
            try
            {
                switch (cmd)
                {
                    case "health":
                        WriteJson(RunHealth());
                        return 0;
                    case "list_presets":
                        WriteJson(RunListPresets());
                        return 0;
                    case "build_structure":
                        WriteJson(RunBuildStructure(req));
                        return 0;
                    case "build_batch":
                        WriteJson(RunBuildBatch(req));
                        return 0;
                    case "build_reaction":
                        WriteJson(RunBuildReaction(req));
                        return 0;
                    case "read_structure":
                        WriteJson(RunReadStructure(req));
                        return 0;
                    case "read_clipboard":
                        WriteJson(RunReadClipboard(req));
                        return 0;
                    case "validate_structure":
                        WriteJson(RunValidateStructure(req));
                        return 0;
                    case "copy_to_clipboard":
                        WriteJson(RunCopyToClipboard(req));
                        return 0;
                    case "open_in_biovia":
                        WriteJson(RunOpenInBiovia(req));
                        return 0;
                    case "convert_docx_to_pdf":
                        WriteJson(RunConvertDocxToPdf(req));
                        return 0;
                    case "convert_pptx_to_pdf":
                        WriteJson(RunConvertPptxToPdf(req));
                        return 0;
                    default:
                        WriteJson(new { ok = false, error = "Unknown command: " + cmd });
                        return 1;
                }
            }
            catch (Exception ex)
            {
                WriteJson(new { ok = false, error = ex.Message, detail = ex.ToString() });
                return 1;
            }
            finally
            {
                OleUninitialize();
            }
        }

        static void WriteJson(object obj)
        {
            Console.WriteLine(Json.Serialize(obj));
        }

        static string GetStr(Dictionary<string, object> d, string key, string def = "")
        {
            if (d != null && d.ContainsKey(key) && d[key] != null)
                return d[key].ToString();
            return def;
        }

        static bool HasKey(Dictionary<string, object> d, string key)
        {
            return d != null && d.ContainsKey(key) && d[key] != null;
        }

        static bool GetBool(Dictionary<string, object> d, string key, bool def = false)
        {
            if (HasKey(d, key))
            {
                bool b;
                if (bool.TryParse(d[key].ToString(), out b)) return b;
            }
            return def;
        }

        static int GetInt(Dictionary<string, object> d, string key, int def = 0)
        {
            if (HasKey(d, key))
            {
                int v;
                if (int.TryParse(d[key].ToString(), out v)) return v;
            }
            return def;
        }

        static List<string> GetStrList(Dictionary<string, object> d, string key)
        {
            var res = new List<string>();
            if (!HasKey(d, key)) return res;
            var arr = d[key] as ArrayList;
            if (arr != null)
            {
                foreach (var item in arr)
                    if (item != null && !string.IsNullOrWhiteSpace(item.ToString()))
                        res.Add(item.ToString().Trim());
            }
            return res;
        }

        // Dynamic discovery across BIOVIA Draw versions (no hardcoded paths or versions)
        static string FindBioviaExe()
        {
            // 1. Registry: HKLM\SOFTWARE\Classes\Sketch\shell\Open\Command
            try
            {
                using (var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Classes\Sketch\shell\Open\Command"))
                {
                    if (key != null)
                    {
                        string val = key.GetValue("") as string;
                        string parsed = ExtractExeFromCommand(val);
                        if (!string.IsNullOrEmpty(parsed) && File.Exists(parsed))
                            return parsed;
                    }
                }
            }
            catch { }

            // 2. Registry: MDLDrawOLE.MDLDrawObject InprocServer32 -> parent of \bin\SymyxDrawOLE.dll
            try
            {
                using (var k1 = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Classes\MDLDrawOLE.MDLDrawObject\CLSID"))
                {
                    string clsid = k1 != null ? k1.GetValue("") as string : null;
                    if (!string.IsNullOrEmpty(clsid))
                    {
                        using (var k2 = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Classes\CLSID\" + clsid + @"\InprocServer32"))
                        {
                            string dllPath = k2 != null ? k2.GetValue("") as string : null;
                            if (!string.IsNullOrEmpty(dllPath))
                            {
                                string binDir = Path.GetDirectoryName(dllPath);
                                string rootDir = binDir != null ? Path.GetDirectoryName(binDir) : null;
                                if (!string.IsNullOrEmpty(rootDir))
                                {
                                    string exe = Path.Combine(rootDir, "BIOVIADraw.exe");
                                    if (File.Exists(exe)) return exe;
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            // 3. Fallback scan of Program Files\BIOVIA (newest version first)
            foreach (var pf in new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86) })
            {
                if (string.IsNullOrEmpty(pf)) continue;
                string bioviaRoot = Path.Combine(pf, "BIOVIA");
                if (Directory.Exists(bioviaRoot))
                {
                    try
                    {
                        var found = Directory.GetFiles(bioviaRoot, "BIOVIADraw.exe", SearchOption.AllDirectories)
                            .OrderByDescending(p => p, StringComparer.OrdinalIgnoreCase)
                            .FirstOrDefault();
                        if (!string.IsNullOrEmpty(found)) return found;
                    }
                    catch { }
                }
            }
            return "";
        }

        static string ExtractExeFromCommand(string cmd)
        {
            if (string.IsNullOrWhiteSpace(cmd)) return "";
            cmd = cmd.Trim();
            if (cmd.StartsWith("\""))
            {
                int end = cmd.IndexOf('"', 1);
                if (end > 1) return cmd.Substring(1, end - 1);
            }
            int sp = cmd.IndexOf(' ');
            return sp > 0 ? cmd.Substring(0, sp) : cmd;
        }

        static string FindJournalSettingsDir()
        {
            string exe = FindBioviaExe();
            if (string.IsNullOrEmpty(exe)) return "";
            string dir = Path.Combine(Path.GetDirectoryName(exe), "Journal Settings");
            return Directory.Exists(dir) ? dir : "";
        }

        static Dictionary<string, string> DiscoverPresets()
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string dir = FindJournalSettingsDir();
            if (string.IsNullOrEmpty(dir)) return map;
            foreach (var f in Directory.GetFiles(dir, "*.xml").OrderBy(x => x))
            {
                string name = Path.GetFileNameWithoutExtension(f);
                map[name] = f;
            }
            return map;
        }

        static object RunListPresets()
        {
            var presets = DiscoverPresets();
            return new
            {
                ok = true,
                journal_settings_dir = FindJournalSettingsDir(),
                presets = presets.Keys.ToList()
            };
        }

        static object RunHealth()
        {
            bool oleRegistered = Type.GetTypeFromProgID("MDLDrawOLE.MDLDrawObject") != null;
            bool wordRegistered = Type.GetTypeFromProgID("Word.Application") != null;
            bool pptRegistered = Type.GetTypeFromProgID("PowerPoint.Application") != null;
            string bioviaExe = FindBioviaExe();
            string assemblyVersion = typeof(MoleculeIO).Assembly.GetName().Version.ToString();

            bool ioWorks = false;
            bool inchiWorks = false;
            bool openEyeWorks = false;
            string ioError = null;
            try
            {
                var io = new MoleculeIO();
                var testMol = io.ReadMoleculeFromSmilesString("CCO");
                ioWorks = testMol != null;
                if (ioWorks)
                {
                    try { openEyeWorks = !string.IsNullOrEmpty(OpenEyeIO.MoleculeToIUPAC(testMol)); } catch { }
                    try { inchiWorks = !string.IsNullOrEmpty(PPChemAPIIO.MoleculeToInChIKey(testMol)); } catch { }
                }
            }
            catch (Exception ex)
            {
                ioError = ex.Message;
            }

            return new
            {
                ok = oleRegistered && ioWorks,
                biovia_exe = bioviaExe,
                biovia_exe_exists = !string.IsNullOrEmpty(bioviaExe) && File.Exists(bioviaExe),
                biovia_assembly_version = assemblyVersion,
                ole_progid_registered = oleRegistered,
                word_com_registered = wordRegistered,
                powerpoint_com_registered = pptRegistered,
                molecule_io_works = ioWorks,
                openeye_iupac_works = openEyeWorks,
                ppchemapi_inchi_helm_works = inchiWorks,
                journal_presets = DiscoverPresets().Keys.ToList(),
                molecule_io_error = ioError
            };
        }

        static DisplayPreferences CreatePreferences(Dictionary<string, object> req)
        {
            var hrndr = new HeadlessRenderer();
            DisplayPreferences prefs = hrndr.Preferences;

            // Optional Journal Settings preset (e.g. "ACS Document", "RSC Document", "Wiley Document", "Presentations")
            string presetQuery = GetStr(req, "style_preset").Trim();
            if (!string.IsNullOrEmpty(presetQuery))
            {
                var presets = DiscoverPresets();
                string matchedPath = null;
                if (presets.ContainsKey(presetQuery))
                {
                    matchedPath = presets[presetQuery];
                }
                else
                {
                    foreach (var kv in presets)
                    {
                        if (kv.Key.IndexOf(presetQuery, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            matchedPath = kv.Value;
                            break;
                        }
                    }
                }
                if (!string.IsNullOrEmpty(matchedPath) && File.Exists(matchedPath))
                {
                    try
                    {
                        var ser = new XmlSerializer(typeof(DisplayPreferences));
                        using (var fs = File.OpenRead(matchedPath))
                        {
                            var loaded = ser.Deserialize(fs) as DisplayPreferences;
                            if (loaded != null) prefs = loaded;
                        }
                    }
                    catch { }
                }
            }

            // Explicit overrides
            bool colorByElement = GetBool(req, "color_by_element", false);
            if (HasKey(req, "color_by_element") || string.IsNullOrEmpty(presetQuery))
            {
                prefs.ColorAtomsByType = colorByElement;
                prefs.ColorAtomsByTypeInSketch = colorByElement;
            }
            prefs.ForeColor = Color.Black;
            prefs.BackColor = Color.White;

            string hModeStr = GetStr(req, "hydrogen_mode", "HeteroOrTerminal");
            if (!string.IsNullOrWhiteSpace(hModeStr))
            {
                try
                {
                    prefs.HydrogenDisplayMode = (HydrogenDisplayMode)Enum.Parse(typeof(HydrogenDisplayMode), hModeStr, true);
                }
                catch { }
            }

            if (HasKey(req, "show_stereo_labels"))
            {
                bool showStereo = GetBool(req, "show_stereo_labels", false);
                prefs.DisplayRS = showStereo;
                prefs.DisplayEZ = showStereo;
            }

            if (HasKey(req, "force_v3000"))
            {
                prefs.ForceV3000 = GetBool(req, "force_v3000", false);
            }

            return prefs;
        }

        static string SerializePreferences(DisplayPreferences prefs)
        {
            using (var ms = new MemoryStream())
            {
                var ser = new XmlSerializer(typeof(DisplayPreferences));
                ser.Serialize(ms, prefs);
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }

        static Molecule ParseMolecule(MoleculeIO io, Dictionary<string, object> item)
        {
            string filePath = GetStr(item, "file_path").Trim();
            string molfile = GetStr(item, "molfile");
            string rxnfile = GetStr(item, "rxnfile");
            string smiles = GetStr(item, "smiles").Trim();
            string iupac = GetStr(item, "iupac_name").Trim();
            string inchi = GetStr(item, "inchi").Trim();
            string helm = GetStr(item, "helm").Trim();

            Molecule mol = null;

            if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
            {
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext == ".skc")
                {
                    mol = MoleculeIO.ReadSkc(File.ReadAllBytes(filePath));
                }
                else if (ext == ".cdx")
                {
                    using (var ms = new MemoryStream(File.ReadAllBytes(filePath)))
                        mol = io.ReadCDXMolecule(ms, false);
                }
                else if (ext == ".xml")
                {
                    mol = MoleculeIO.ReadXMLFile(filePath);
                }
                else
                {
                    mol = io.ReadMolecule(filePath);
                }
            }

            if (mol == null && !string.IsNullOrEmpty(rxnfile) && rxnfile.Contains("$RXN"))
            {
                mol = io.ReadMoleculeFromString(rxnfile);
            }
            if (mol == null && !string.IsNullOrEmpty(molfile) && molfile.Trim().Length > 10)
            {
                mol = io.ReadMoleculeFromString(molfile);
            }
            if (mol == null && !string.IsNullOrEmpty(helm))
            {
                string prevCwd = Directory.GetCurrentDirectory();
                string bioviaExe = FindBioviaExe();
                string bioviaDir = !string.IsNullOrEmpty(bioviaExe) ? Path.GetDirectoryName(bioviaExe) : "";
                Exception helmErr = null;
                try
                {
                    if (!string.IsNullOrEmpty(bioviaDir) && Directory.Exists(bioviaDir))
                        Directory.SetCurrentDirectory(bioviaDir);
                    try { PPChemAPIIO.ReInitializeHELMPaths(); } catch { }
                    try { mol = PPChemAPIIO.HelmToMolecule(helm); } catch (Exception ex) { helmErr = ex; }
                    if (mol == null)
                    {
                        try { mol = PPChemAPIIO.HelmToGranularMolecule(helm); } catch (Exception ex) { helmErr = ex; }
                    }
                    if (mol == null && !helm.EndsWith("V2.0", StringComparison.OrdinalIgnoreCase))
                    {
                        try { mol = PPChemAPIIO.HelmToMolecule(helm + "V2.0"); } catch { }
                        if (mol == null)
                        {
                            try { mol = PPChemAPIIO.HelmToGranularMolecule(helm + "V2.0"); } catch { }
                        }
                    }
                }
                finally
                {
                    try { Directory.SetCurrentDirectory(prevCwd); } catch { }
                }
                if (mol == null && helmErr != null)
                {
                    throw new Exception("HELM parsing failed: " + helmErr.Message, helmErr);
                }
            }
            if (mol == null && !string.IsNullOrEmpty(inchi))
            {
                try { mol = PPChemAPIIO.InChIStringToMolecule(inchi); } catch { }
            }
            if (mol == null && !string.IsNullOrEmpty(smiles))
            {
                if (smiles.Contains(">"))
                {
                    try { mol = PPChemAPIIO.SMILESToMolecule(smiles); } catch { }
                }
                if (mol == null)
                {
                    mol = io.ReadMoleculeFromSmilesString(smiles);
                }
            }
            if (mol == null && !string.IsNullOrEmpty(iupac))
            {
                mol = io.ReadMoleculeFromIUPACName(iupac);
            }

            return mol;
        }

        static Dictionary<string, object> ExtractMetadata(Molecule mol, DisplayPreferences prefs, bool isReaction)
        {
            string molStr = "";
            try { molStr = MoleculeIO.GenerateMolfileString(mol, prefs.molPrefs); } catch { }
            bool isV3000 = false;
            try { isV3000 = MoleculeIO.IsMoleculeV3000(mol); } catch { }

            string smiles = "";
            try
            {
                if (isReaction && !string.IsNullOrEmpty(molStr) && molStr.Contains("$RXN"))
                    smiles = PPChemAPIIO.RxnFileStringToSmilesString(molStr, true);
                else
                    smiles = PPChemAPIIO.MoleculeToSMILES(mol, true);
            }
            catch
            {
                try { smiles = SmilesIO.MoleculeToSmiles(mol); } catch { }
            }

            string iupac = "";
            if (!isReaction)
            {
                try { iupac = OpenEyeIO.MoleculeToIUPAC(mol); } catch { }
            }

            string inchi = "";
            string inchikey = "";
            try
            {
                if (isReaction && !string.IsNullOrEmpty(molStr) && molStr.Contains("$RXN"))
                {
                    inchi = PPChemAPIIO.RxnfileStringToInChIString(molStr, false, "", "");
                }
                else
                {
                    inchi = PPChemAPIIO.MoleculeToInChIString(mol, false, "", "");
                    inchikey = PPChemAPIIO.MoleculeToInChIKey(mol);
                }
            }
            catch { }

            string helm = "";
            try
            {
                if (mol.SequenceCount > 0)
                    helm = PPChemAPIIO.MoleculeToHelm(mol, false);
            }
            catch { }

            return new Dictionary<string, object>
            {
                { "smiles", smiles ?? "" },
                { "iupac_name", iupac ?? "" },
                { "inchi", inchi ?? "" },
                { "inchikey", inchikey ?? "" },
                { "helm", helm ?? "" },
                { "is_v3000", isV3000 },
                { "is_reaction", isReaction || (!string.IsNullOrEmpty(molStr) && molStr.Contains("$RXN")) },
                { "molfile", molStr ?? "" }
            };
        }

        static void RenderMetaAndPng(
            HeadlessRenderer hrndr,
            DisplayPreferences prefs,
            Molecule mol,
            int scale,
            string pngPath,
            out byte[] emfBytes,
            out byte[] wmfBytes,
            out int logicalW,
            out int logicalH)
        {
            int w = 0, h = 0;
            hrndr.GetMoleculeAutoSize(mol, prefs, out w, out h);
            if (w <= 0) w = 260;
            if (h <= 0) h = 160;
            int padW = w + 48;
            int padH = h + 48;

            using (var bmp = new Bitmap(padW, padH))
            using (var g = Graphics.FromImage(bmp))
            {
                IntPtr hdc = g.GetHdc();
                Metafile mf = null;
                Metafile mfClone = null;
                try
                {
                    mf = hrndr.PaintMolecule(mol, StructureType.StructureHandle, hdc, padW, padH, true);
                    mfClone = (Metafile)mf.Clone();
                    emfBytes = Clipboard.GetEnghancedMetafileBytes(mf);
                    wmfBytes = Clipboard.GetWindowsMetafileBytes(mfClone);
                }
                finally
                {
                    if (mfClone != null) mfClone.Dispose();
                    if (mf != null) mf.Dispose();
                    g.ReleaseHdc(hdc);
                }
            }

            logicalW = padW;
            logicalH = padH;

            if (!string.IsNullOrEmpty(pngPath))
            {
                // Cap raster size so huge reactions don't blow memory
                int targetW = Math.Min(padW * scale, 2600);
                int targetH = Math.Min(padH * scale, 2000);
                double effScale = Math.Min((double)targetW / padW, (double)targetH / padH);
                targetW = Math.Max(60, (int)Math.Round(padW * effScale));
                targetH = Math.Max(40, (int)Math.Round(padH * effScale));

                using (var hiBmp = hrndr.CopyMoleculeAsBitmap(mol, targetW, targetH, prefs))
                using (var flat = new Bitmap(hiBmp.Width, hiBmp.Height, PixelFormat.Format24bppRgb))
                {
                    using (var g = Graphics.FromImage(flat))
                    {
                        g.Clear(Color.White);
                        g.DrawImage(hiBmp, 0, 0, hiBmp.Width, hiBmp.Height);
                    }

                    // Tight ink crop with uniform margin so every structure fills Office cells crisply
                    int minX = flat.Width, minY = flat.Height, maxX = -1, maxY = -1;
                    for (int yy = 0; yy < flat.Height; yy++)
                    {
                        for (int xx = 0; xx < flat.Width; xx++)
                        {
                            Color px = flat.GetPixel(xx, yy);
                            if (px.R < 250 || px.G < 250 || px.B < 250)
                            {
                                if (xx < minX) minX = xx;
                                if (yy < minY) minY = yy;
                                if (xx > maxX) maxX = xx;
                                if (yy > maxY) maxY = yy;
                            }
                        }
                    }

                    if (maxX >= minX && maxY >= minY)
                    {
                        int margin = Math.Max(6, (int)Math.Round(6 * effScale));
                        int cx = Math.Max(0, minX - margin);
                        int cy = Math.Max(0, minY - margin);
                        int cw = Math.Min(flat.Width - cx, (maxX - minX + 1) + 2 * margin);
                        int ch = Math.Min(flat.Height - cy, (maxY - minY + 1) + 2 * margin);
                        using (var cropped = new Bitmap(cw, ch, PixelFormat.Format24bppRgb))
                        {
                            cropped.SetResolution(300, 300);
                            using (var gc = Graphics.FromImage(cropped))
                            {
                                gc.Clear(Color.White);
                                gc.DrawImage(flat, new Rectangle(0, 0, cw, ch), new Rectangle(cx, cy, cw, ch), GraphicsUnit.Pixel);
                            }
                            cropped.Save(pngPath, ImageFormat.Png);
                        }
                        logicalW = Math.Max(60, (int)Math.Round(cw / effScale));
                        logicalH = Math.Max(40, (int)Math.Round(ch / effScale));
                    }
                    else
                    {
                        flat.SetResolution(300, 300);
                        flat.Save(pngPath, ImageFormat.Png);
                    }
                }
            }
        }

        static void WriteOleStorageBin(
            dynamic oleObj,
            ushort cfEmbed,
            byte[] skcBytes,
            byte[] ctBytes,
            byte[] emfBytes,
            byte[] wmfBytes,
            byte[] objBytes,
            string olePath)
        {
            Exception lastEx = null;
            for (int attempt = 0; attempt < 20; attempt++)
            {
                IDataObject dataObj = null;
                IntPtr pStg = IntPtr.Zero;
                try
                {
                    oleObj.CopyObjectToClipboard(skcBytes, ctBytes, emfBytes, wmfBytes, objBytes);

                    int hrClip = OleGetClipboard(out dataObj);
                    if (hrClip != 0 || dataObj == null)
                        throw new COMException("OleGetClipboard failed", hrClip);

                    if (File.Exists(olePath)) File.Delete(olePath);
                    int hrStg = StgCreateDocfile(olePath, 0x00001012, 0, out pStg);
                    if (hrStg != 0 || pStg == IntPtr.Zero)
                        throw new Exception("StgCreateDocfile failed: 0x" + hrStg.ToString("X8"));

                    var fmt = new FORMATETC
                    {
                        cfFormat = unchecked((short)cfEmbed),
                        ptd = IntPtr.Zero,
                        dwAspect = DVASPECT.DVASPECT_CONTENT,
                        lindex = -1,
                        tymed = TYMED.TYMED_ISTORAGE
                    };
                    var medium = new STGMEDIUM
                    {
                        tymed = TYMED.TYMED_ISTORAGE,
                        unionmember = pStg,
                        pUnkForRelease = null
                    };
                    dataObj.GetDataHere(ref fmt, ref medium);
                    return;
                }
                catch (Exception ex)
                {
                    lastEx = ex;
                    string msg = ex.ToString();
                    if (ex is COMException || msg.Contains("CLIPBRD") || msg.Contains("OpenClipboard") || msg.Contains("0x800401D0"))
                    {
                        System.Threading.Thread.Sleep(100);
                        continue;
                    }
                    throw;
                }
                finally
                {
                    if (pStg != IntPtr.Zero) Marshal.Release(pStg);
                    if (dataObj != null) Marshal.ReleaseComObject(dataObj);
                    try { oleObj.ReleaseClipboardContainer(); } catch { }
                }
            }
            if (lastEx != null) throw lastEx;
        }

        static Dictionary<string, object> ExportMoleculeArtifacts(
            Molecule mol,
            HeadlessRenderer hrndr,
            DisplayPreferences prefs,
            string prefsXml,
            byte[] objBytes,
            dynamic oleObj,
            ushort cfEmbed,
            string outDir,
            string baseName,
            int scale,
            bool isReaction,
            bool writeV3000)
        {
            Directory.CreateDirectory(outDir);

            bool oldForceV3000 = prefs.molPrefs.ForceV3000;
            if (writeV3000) prefs.molPrefs.ForceV3000 = true;

            byte[] skcBytes = SkcWriter.GenerateSkcByteArray(mol, prefs.molPrefs, prefsXml);
            string molStr = MoleculeIO.GenerateMolfileString(mol, prefs.molPrefs);
            prefs.molPrefs.ForceV3000 = oldForceV3000;

            byte[] ctBytes = Clipboard.FileToBufferedFile(molStr).ToArray();
            bool actualRxn = isReaction || molStr.Contains("$RXN");

            string skcPath = Path.Combine(outDir, baseName + ".skc");
            string molExt = actualRxn ? ".rxn" : ".mol";
            string molPath = Path.Combine(outDir, baseName + molExt);
            string olePath = Path.Combine(outDir, baseName + ".bin");
            string pngPath = Path.Combine(outDir, baseName + ".png");

            File.WriteAllBytes(skcPath, skcBytes);
            File.WriteAllText(molPath, molStr, Encoding.ASCII);

            byte[] emfBytes, wmfBytes;
            int logicalW, logicalH;
            RenderMetaAndPng(hrndr, prefs, mol, scale, pngPath, out emfBytes, out wmfBytes, out logicalW, out logicalH);

            WriteOleStorageBin(oleObj, cfEmbed, skcBytes, ctBytes, emfBytes, wmfBytes, objBytes, olePath);

            var meta = ExtractMetadata(mol, prefs, actualRxn);
            return new Dictionary<string, object>
            {
                { "ok", true },
                { "file_stem", baseName },
                { "skc_path", skcPath },
                { "mol_path", molPath },
                { "ole_bin_path", olePath },
                { "png_path", pngPath },
                { "width_px", logicalW },
                { "height_px", logicalH },
                { "ole_bytes", new FileInfo(olePath).Length },
                { "skc_bytes", skcBytes.Length },
                { "smiles", meta["smiles"] },
                { "iupac_name", meta["iupac_name"] },
                { "inchi", meta["inchi"] },
                { "inchikey", meta["inchikey"] },
                { "helm", meta["helm"] },
                { "is_v3000", writeV3000 || (molStr != null && molStr.Contains("V3000")) },
                { "is_reaction", meta["is_reaction"] },
                { "molfile", molStr },
                { "prog_id", "MDLDrawOLE.MDLDrawObject.1" }
            };
        }

        static object RunBuildStructure(Dictionary<string, object> req)
        {
            string outDir = GetStr(req, "output_dir", Path.GetTempPath());
            string baseName = GetStr(req, "file_stem", "structure_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            int scale = Math.Max(1, Math.Min(6, GetInt(req, "scale", 3)));
            bool writeV3000 = GetBool(req, "write_v3000", false);

            var io = new MoleculeIO();
            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;
            string prefsXml = SerializePreferences(prefs);
            byte[] objBytes = Encoding.UTF8.GetBytes(prefsXml);

            Molecule mol = ParseMolecule(io, req);
            if (mol == null)
                throw new Exception("Could not parse chemical input. Provide valid smiles, iupac_name, inchi, helm, molfile, or file_path.");

            Type oleType = Type.GetTypeFromProgID("MDLDrawOLE.MDLDrawObject");
            dynamic oleObj = Activator.CreateInstance(oleType);
            ushort cfEmbed = RegisterClipboardFormat("Embedded Object");

            return ExportMoleculeArtifacts(mol, hrndr, prefs, prefsXml, objBytes, oleObj, cfEmbed, outDir, baseName, scale, false, writeV3000);
        }

        static object RunBuildBatch(Dictionary<string, object> req)
        {
            string defaultOutDir = GetStr(req, "output_dir", Path.GetTempPath());
            int defaultScale = Math.Max(1, Math.Min(6, GetInt(req, "scale", 3)));
            bool writeV3000 = GetBool(req, "write_v3000", false);

            var itemsObj = req.ContainsKey("items") ? req["items"] as ArrayList : null;
            if (itemsObj == null) throw new Exception("Missing 'items' array");

            var io = new MoleculeIO();
            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;
            string prefsXml = SerializePreferences(prefs);
            byte[] objBytes = Encoding.UTF8.GetBytes(prefsXml);

            Type oleType = Type.GetTypeFromProgID("MDLDrawOLE.MDLDrawObject");
            dynamic oleObj = Activator.CreateInstance(oleType);
            ushort cfEmbed = RegisterClipboardFormat("Embedded Object");

            var results = new List<object>();
            int idx = 0;
            foreach (var rawItem in itemsObj)
            {
                idx++;
                var item = rawItem as Dictionary<string, object>;
                if (item == null) continue;
                string stem = GetStr(item, "file_stem", "mol_" + idx);
                string outDir = GetStr(item, "output_dir", defaultOutDir);
                int scale = Math.Max(1, Math.Min(6, GetInt(item, "scale", defaultScale)));
                try
                {
                    Molecule mol = ParseMolecule(io, item);
                    if (mol == null) throw new Exception("Failed to parse molecule at index " + idx);
                    results.Add(ExportMoleculeArtifacts(mol, hrndr, prefs, prefsXml, objBytes, oleObj, cfEmbed, outDir, stem, scale, false, writeV3000));
                }
                catch (Exception ex)
                {
                    results.Add(new Dictionary<string, object>
                    {
                        { "ok", false },
                        { "index", idx },
                        { "error", ex.Message }
                    });
                }
            }

            return new { ok = true, count = results.Count, results = results };
        }

        static string BuildMdlRxnV2000(MoleculeIO io, List<string> reactants, List<string> products, string title)
        {
            var rMols = new List<string>();
            foreach (var r in reactants)
            {
                Molecule m = io.ReadMoleculeFromSmilesString(r) ?? io.ReadMoleculeFromIUPACName(r);
                if (m == null) throw new Exception("Could not parse reactant: " + r);
                rMols.Add(MoleculeIO.GenerateMolfileString(m).TrimEnd('\r', '\n'));
            }
            var pMols = new List<string>();
            foreach (var p in products)
            {
                Molecule m = io.ReadMoleculeFromSmilesString(p) ?? io.ReadMoleculeFromIUPACName(p);
                if (m == null) throw new Exception("Could not parse product: " + p);
                pMols.Add(MoleculeIO.GenerateMolfileString(m).TrimEnd('\r', '\n'));
            }

            var sb = new StringBuilder();
            sb.AppendLine("$RXN");
            sb.AppendLine(string.IsNullOrWhiteSpace(title) ? "Reaction" : title);
            sb.AppendLine("  BIOVIA Draw MCP");
            sb.AppendLine("");
            sb.AppendLine(string.Format("{0,3}{1,3}", rMols.Count, pMols.Count));
            foreach (var m in rMols)
            {
                sb.AppendLine("$MOL");
                sb.AppendLine(m);
            }
            foreach (var m in pMols)
            {
                sb.AppendLine("$MOL");
                sb.AppendLine(m);
            }
            return sb.ToString();
        }

        static object RunBuildReaction(Dictionary<string, object> req)
        {
            string outDir = GetStr(req, "output_dir", Path.GetTempPath());
            string baseName = GetStr(req, "file_stem", "reaction_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            int scale = Math.Max(1, Math.Min(6, GetInt(req, "scale", 3)));

            var io = new MoleculeIO();
            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;
            string prefsXml = SerializePreferences(prefs);
            byte[] objBytes = Encoding.UTF8.GetBytes(prefsXml);

            Molecule mol = null;
            string rxnSmiles = GetStr(req, "reaction_smiles").Trim();
            string rxnFile = GetStr(req, "rxnfile");
            var reactants = GetStrList(req, "reactants");
            var reagents = GetStrList(req, "reagents");
            var products = GetStrList(req, "products");

            if (!string.IsNullOrEmpty(rxnFile) && rxnFile.Contains("$RXN"))
            {
                mol = io.ReadMoleculeFromString(rxnFile);
            }
            else if (!string.IsNullOrEmpty(rxnSmiles))
            {
                try { mol = PPChemAPIIO.SMILESToMolecule(rxnSmiles); } catch { }
                if (mol == null && rxnSmiles.Contains(">"))
                {
                    // Parse A.B>reagent>C.D fallback
                    string[] parts = rxnSmiles.Split('>');
                    if (parts.Length >= 2)
                    {
                        var rList = parts[0].Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries).ToList();
                        var pList = parts[parts.Length - 1].Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries).ToList();
                        string builtRxn = BuildMdlRxnV2000(io, rList, pList, GetStr(req, "title"));
                        mol = io.ReadMoleculeFromString(builtRxn);
                    }
                }
            }
            else if (reactants.Count > 0 && products.Count > 0)
            {
                // Prefer Reaction SMILES via PPChemAPIIO when reagents are provided (places agents over arrow!)
                if (reagents.Count > 0)
                {
                    string composed = string.Join(".", reactants) + ">" + string.Join(".", reagents) + ">" + string.Join(".", products);
                    try { mol = PPChemAPIIO.SMILESToMolecule(composed); } catch { }
                }
                if (mol == null)
                {
                    string builtRxn = BuildMdlRxnV2000(io, reactants, products, GetStr(req, "title"));
                    mol = io.ReadMoleculeFromString(builtRxn);
                }
            }

            if (mol == null)
                throw new Exception("Could not build reaction. Provide 'reaction_smiles' (e.g. 'CC(=O)O.OCC>>CC(=O)OCC.O'), 'rxnfile', or 'reactants' + 'products'.");

            try { mol.CleanUpReaction(); } catch { }

            Type oleType = Type.GetTypeFromProgID("MDLDrawOLE.MDLDrawObject");
            dynamic oleObj = Activator.CreateInstance(oleType);
            ushort cfEmbed = RegisterClipboardFormat("Embedded Object");

            return ExportMoleculeArtifacts(mol, hrndr, prefs, prefsXml, objBytes, oleObj, cfEmbed, outDir, baseName, scale, true, false);
        }

        static Dictionary<string, object> ValidateMolecule(Molecule mol, DisplayPreferences prefs)
        {
            string molStr = "";
            try { molStr = MoleculeIO.GenerateMolfileString(mol, prefs.molPrefs); } catch { }
            bool isReaction = !string.IsNullOrEmpty(molStr) && molStr.Contains("$RXN");

            bool ppValid = false;
            try { ppValid = PPChemAPIIO.ValidPPChemAPIStructureCheck(mol); } catch { }

            bool hasAllenes = false;
            bool hasAtropisomers = false;
            try { hasAllenes = PPChemAPIIO.HasAnyAllenes(mol); } catch { }
            try { hasAtropisomers = PPChemAPIIO.HasAnyAtropisomers(mol); } catch { }

            int[] badStereos = new int[0];
            int[] badAxial = new int[0];
            try
            {
                string updated;
                badStereos = PPChemAPIIO.GetBadStereos(molStr, isReaction, true, true, out updated) ?? new int[0];
            }
            catch { }
            try
            {
                string updated;
                badAxial = PPChemAPIIO.GetBadAxialStereoAtoms(molStr, isReaction, true, out updated) ?? new int[0];
            }
            catch { }

            return new Dictionary<string, object>
            {
                { "valid_ppchem_check", ppValid },
                { "has_allenes", hasAllenes },
                { "has_atropisomers", hasAtropisomers },
                { "bad_stereo_atoms", badStereos },
                { "bad_axial_stereo_atoms", badAxial },
                { "has_stereo_issues", (badStereos.Length > 0 || badAxial.Length > 0) }
            };
        }

        static object RunReadStructure(Dictionary<string, object> req)
        {
            var io = new MoleculeIO();
            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;

            Molecule mol = ParseMolecule(io, req);
            if (mol == null)
                throw new Exception("Could not read structure from provided file_path or input.");

            var meta = ExtractMetadata(mol, prefs, false);
            var validation = ValidateMolecule(mol, prefs);

            string previewPath = GetStr(req, "render_png_path").Trim();
            int logicalW = 0, logicalH = 0;
            if (!string.IsNullOrEmpty(previewPath))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(previewPath)));
                byte[] emf, wmf;
                RenderMetaAndPng(hrndr, prefs, mol, 3, previewPath, out emf, out wmf, out logicalW, out logicalH);
            }

            return new
            {
                ok = true,
                smiles = meta["smiles"],
                iupac_name = meta["iupac_name"],
                inchi = meta["inchi"],
                inchikey = meta["inchikey"],
                helm = meta["helm"],
                is_v3000 = meta["is_v3000"],
                is_reaction = meta["is_reaction"],
                molfile = meta["molfile"],
                validation = validation,
                png_path = string.IsNullOrEmpty(previewPath) ? null : Path.GetFullPath(previewPath),
                width_px = logicalW,
                height_px = logicalH
            };
        }

        static object RunReadClipboard(Dictionary<string, object> req)
        {
            var io = new MoleculeIO();
            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;

            Molecule mol = null;
            string sourceFormat = "";

            try
            {
                byte[] skc = Clipboard.GetSketchFromClipboard();
                if (skc != null && skc.Length > 0)
                {
                    mol = MoleculeIO.ReadSkc(skc);
                    sourceFormat = "MDLSK";
                }
            }
            catch { }

            if (mol == null)
            {
                try
                {
                    string molfile = Clipboard.GetMolfileFromClipboard();
                    if (!string.IsNullOrEmpty(molfile))
                    {
                        mol = io.ReadMoleculeFromString(molfile);
                        sourceFormat = "MDLCT";
                    }
                }
                catch { }
            }

            if (mol == null)
                throw new Exception("No BIOVIA Draw structure (MDLSK/MDLCT) found on the Windows clipboard. Select a structure in BIOVIA Draw and press Ctrl+C first.");

            var meta = ExtractMetadata(mol, prefs, false);
            var validation = ValidateMolecule(mol, prefs);

            return new
            {
                ok = true,
                clipboard_format = sourceFormat,
                smiles = meta["smiles"],
                iupac_name = meta["iupac_name"],
                inchi = meta["inchi"],
                inchikey = meta["inchikey"],
                helm = meta["helm"],
                is_v3000 = meta["is_v3000"],
                is_reaction = meta["is_reaction"],
                molfile = meta["molfile"],
                validation = validation
            };
        }

        static object RunValidateStructure(Dictionary<string, object> req)
        {
            var io = new MoleculeIO();
            var prefs = CreatePreferences(req);
            Molecule mol = ParseMolecule(io, req);
            if (mol == null)
                throw new Exception("Could not parse structure for validation.");

            var meta = ExtractMetadata(mol, prefs, false);
            var validation = ValidateMolecule(mol, prefs);

            return new
            {
                ok = true,
                smiles = meta["smiles"],
                iupac_name = meta["iupac_name"],
                inchikey = meta["inchikey"],
                validation = validation
            };
        }

        static object RunCopyToClipboard(Dictionary<string, object> req)
        {
            var io = new MoleculeIO();
            Molecule mol = ParseMolecule(io, req);
            if (mol == null) throw new Exception("Could not parse molecule");

            var hrndr = new HeadlessRenderer();
            var prefs = CreatePreferences(req);
            hrndr.Preferences = prefs;
            string prefsXml = SerializePreferences(prefs);

            byte[] skcBytes = SkcWriter.GenerateSkcByteArray(mol, prefs.molPrefs, prefsXml);
            string molStr = MoleculeIO.GenerateMolfileString(mol, prefs.molPrefs);
            byte[] ctBytes = Clipboard.FileToBufferedFile(molStr).ToArray();

            byte[] emfBytes, wmfBytes;
            int w, h;
            RenderMetaAndPng(hrndr, prefs, mol, 2, null, out emfBytes, out wmfBytes, out w, out h);

            Clipboard.SendMolToClipboard(ctBytes, skcBytes, emfBytes, IntPtr.Zero);
            return new { ok = true, skc_bytes = skcBytes.Length, emf_bytes = emfBytes.Length };
        }

        static object RunOpenInBiovia(Dictionary<string, object> req)
        {
            string filePath = GetStr(req, "file_path");
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new Exception("File not found: " + filePath);

            string exe = FindBioviaExe();
            if (string.IsNullOrEmpty(exe))
                throw new Exception("BIOVIADraw.exe not found via Windows Registry or Program Files.");

            var psi = new ProcessStartInfo
            {
                FileName = exe,
                Arguments = "\"" + filePath + "\"",
                UseShellExecute = true
            };
            Process.Start(psi);
            return new { ok = true, launched = exe, file_path = filePath };
        }

        static object RunConvertDocxToPdf(Dictionary<string, object> req)
        {
            string docxPath = Path.GetFullPath(GetStr(req, "docx_path"));
            string pdfPath = GetStr(req, "pdf_path");
            if (string.IsNullOrWhiteSpace(pdfPath))
                pdfPath = Path.ChangeExtension(docxPath, ".pdf");
            pdfPath = Path.GetFullPath(pdfPath);

            if (!File.Exists(docxPath))
                throw new Exception("DOCX not found: " + docxPath);

            string pdfDir = Path.GetDirectoryName(pdfPath);
            if (!string.IsNullOrEmpty(pdfDir)) Directory.CreateDirectory(pdfDir);

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null) throw new Exception("Microsoft Word COM (Word.Application) is not registered");

            dynamic word = null;
            dynamic doc = null;
            var oleShapes = new List<object>();
            int pageCount = 0;

            try
            {
                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = 0;

                doc = word.Documents.Open(docxPath, false, true);

                int shapeCount = doc.InlineShapes.Count;
                for (int i = 1; i <= shapeCount; i++)
                {
                    dynamic sh = doc.InlineShapes[i];
                    int sType = (int)sh.Type;
                    string progId = "";
                    string classType = "";
                    if (sType == 1)
                    {
                        try { progId = sh.OLEFormat.ProgID; } catch { }
                        try { classType = sh.OLEFormat.ClassType; } catch { }
                    }
                    oleShapes.Add(new
                    {
                        index = i,
                        type = sType,
                        is_embedded_ole = (sType == 1),
                        prog_id = progId,
                        class_type = classType,
                        width_pt = Math.Round((double)sh.Width, 1),
                        height_pt = Math.Round((double)sh.Height, 1)
                    });
                }

                try { pageCount = (int)doc.ComputeStatistics(2); } catch { }

                if (File.Exists(pdfPath)) File.Delete(pdfPath);
                doc.ExportAsFixedFormat(pdfPath, 17);
            }
            finally
            {
                if (doc != null) { try { doc.Close(false); } catch { } }
                if (word != null) { try { word.Quit(false); } catch { } }
            }

            return new
            {
                ok = true,
                docx_path = docxPath,
                pdf_path = pdfPath,
                pdf_bytes = new FileInfo(pdfPath).Length,
                page_count = pageCount,
                inline_shapes_count = oleShapes.Count,
                embedded_ole_count = oleShapes.Count(x => (bool)x.GetType().GetProperty("is_embedded_ole").GetValue(x, null)),
                shapes = oleShapes
            };
        }

        static object RunConvertPptxToPdf(Dictionary<string, object> req)
        {
            string pptxPath = Path.GetFullPath(GetStr(req, "pptx_path"));
            string pdfPath = GetStr(req, "pdf_path");
            if (string.IsNullOrWhiteSpace(pdfPath))
                pdfPath = Path.ChangeExtension(pptxPath, ".pdf");
            pdfPath = Path.GetFullPath(pdfPath);

            if (!File.Exists(pptxPath))
                throw new Exception("PPTX not found: " + pptxPath);

            Type pptType = Type.GetTypeFromProgID("PowerPoint.Application");
            if (pptType == null) throw new Exception("Microsoft PowerPoint COM (PowerPoint.Application) is not registered");

            dynamic ppt = null;
            dynamic pres = null;
            int slideCount = 0;
            int oleCount = 0;

            try
            {
                ppt = Activator.CreateInstance(pptType);
                // WithWindow = 0 (msoFalse)
                pres = ppt.Presentations.Open(pptxPath, -1, 0, 0);
                slideCount = (int)pres.Slides.Count;
                for (int s = 1; s <= slideCount; s++)
                {
                    dynamic slide = pres.Slides[s];
                    int sc = (int)slide.Shapes.Count;
                    for (int k = 1; k <= sc; k++)
                    {
                        dynamic sh = slide.Shapes[k];
                        // msoEmbeddedOLEObject = 7
                        if ((int)sh.Type == 7) oleCount++;
                    }
                }
                if (File.Exists(pdfPath)) File.Delete(pdfPath);
                // ppSaveAsPDF = 32
                pres.SaveAs(pdfPath, 32);
            }
            finally
            {
                if (pres != null) { try { pres.Close(); } catch { } }
                if (ppt != null) { try { ppt.Quit(); } catch { } }
            }

            return new
            {
                ok = true,
                pptx_path = pptxPath,
                pdf_path = pdfPath,
                pdf_bytes = new FileInfo(pdfPath).Length,
                slide_count = slideCount,
                embedded_ole_count = oleCount
            };
        }
    }
}
