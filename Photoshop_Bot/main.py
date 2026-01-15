# ps_batch_from_excel_filename_fix.py
# pip install pywin32 pandas openpyxl
import sys
import time
import re
from pathlib import Path

# ==== KULLANICI AYARLARI ====
FOLDER      = r"C:\Users\\mbsum\Downloads\products"               # PSD klasörü
EXCEL_PATH  = r"C:\Users\\mbsum\Downloads\Renk_Kodları.xlsx"      # Excel dosyası
SHEET_NAME  = 0   # 0: ilk sayfa
OUTPUT_DIR  = r"C:\Users\\mbsum\Downloads\photoshop_output"       # Çıktı klasörü (oluşturulur)
LOWERCASE_OUTPUT = False

# ==== PHOTOSHOP COM ====
try:
    from win32com.client import gencache, Dispatch
except ImportError:
    print("pywin32 kurulu değil. Kurulum:  pip install pywin32")
    sys.exit(1)

# ==== EXCEL OKUMA ====
def load_colors(excel_path: str, sheet_name=0):
    try:
        import pandas as pd
    except ImportError:
        print("pandas/openpyxl eksik. Kurulum: pip install pandas openpyxl")
        sys.exit(1)

    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    if isinstance(df, dict):
        df = next(iter(df.values()))

    cols = {str(c).strip().lower(): c for c in df.columns}

    def pick(*cands):
        for key in cols:
            for c in cands:
                cl = str(c).strip().lower()
                if key == cl or cl in key:
                    return cols[key]
        return None

    col_name = pick("renk adı", "renk", "color name", "color")
    col_h    = pick("ton", "hue", "h")
    col_s    = pick("doygunluk", "saturation", "sat", "s")
    col_l    = pick("açıklık", "lightness", "light", "l", "brightness", "value", "v", "b", "parlaklık")

    missing = [n for n, v in [
        ("Renk Adı", col_name),
        ("Ton/Hue", col_h),
        ("Doygunluk/Sat", col_s),
        ("Açıklık/Light", col_l),
    ] if v is None]
    if missing:
        raise ValueError(
            "Excel sütunları bulunamadı: " + ", ".join(missing)
        )

    def to_int(pd, v):
        if pd.isna(v):
            return None
        try:
            return int(round(float(str(v).replace(",", "."))))
        except Exception:
            return None

    colors = []
    for _, row in df.iterrows():
        try:
            import pandas as pd
            name = str(row[col_name]).strip()
            h = to_int(pd, row[col_h])
            s = to_int(pd, row[col_s])
            l = to_int(pd, row[col_l])
        except Exception:
            continue

        if name and h is not None and s is not None and l is not None:
            colors.append({"name": name, "h": h, "s": s, "l": l})

    if not colors:
        raise ValueError("Excel içinde geçerli satır bulunamadı.")
    return colors

# Windows için güvenli dosya adı
INVALID_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
def sanitize_filename(text: str) -> str:
    text = INVALID_RE.sub(" ", text).strip()
    return re.sub(r"\s+", " ", text)

# ==== JSX BLOK: MODEL ADINI PYTHON'DAN AL, doc.name KULLANMA ====
JS_APPLY_AND_EXPORT = r"""
// === PARAMETRELER ===
var MODEL_NAME = MODEL_NAME_JS;   // Python'dan gelen gerçek model adı (örn. "KALEMLİK MODEL 77")
var COLOR_NAME = COLOR_NAME_JS;   // Excel'den renk adı (örn. "AÇIK-TURKUAZ")
var HUE_UI     = HUE_JS;
var SAT_UI     = SAT_JS;
var LGT_UI     = LIGHT_JS;
var OUT_DIR    = OUT_DIR_JS;
var LOWERCASE  = LOWERCASE_JS;

function c2t(c){return charIDToTypeID(c);} function s2t(s){return stringIDToTypeID(s);}
function norm(s){ return s.replace(/\s+/g,' ').replace(/^\s+|\s+$/g,''); }
function makeUniquePath(folderFsPath, base, ext){
    var f = new File(folderFsPath + "/" + base + ext);
    if (!f.exists) return f;
    var i = 1, nf;
    while (true){
        nf = new File(folderFsPath + "/" + base + " (" + i + ")" + ext);
        if (!nf.exists) return nf;
        i++;
    }
}

if (app.documents.length === 0) throw new Error("Açık belge yok.");
var doc = app.activeDocument;
var lyr = doc.activeLayer;

// 1) Arka plan ise dönüştür
if (lyr.isBackgroundLayer) {
    var d = new ActionDescriptor();
    var r = new ActionReference();
    r.putClass(c2t('Lyr '));
    d.putReference(c2t('null'), r);
    var r2 = new ActionReference();
    r2.putProperty(c2t('Lyr '), c2t('Bckg'));
    d.putReference(c2t('Usng'), r2);
    executeAction(c2t('Mk  '), d, DialogModes.NO);
    lyr = doc.activeLayer;
}

// 2) Aktif katmanın şeffaf olmayan piksellerini seç
var d1 = new ActionDescriptor();
var r1 = new ActionReference();
r1.putProperty(c2t('Chnl'), c2t('fsel'));
d1.putReference(c2t('null'), r1);
var r2 = new ActionReference();
r2.putEnumerated(c2t('Chnl'), c2t('Chnl'), c2t('Trsp'));
d1.putReference(c2t('T   '), r2);
executeAction(c2t('setd'), d1, DialogModes.NO);

// 3) Hue/Saturation ayar katmanı oluştur
var desc1 = new ActionDescriptor();
var ref1  = new ActionReference();
ref1.putClass(c2t("AdjL"));
desc1.putReference(c2t("null"), ref1);

var desc2 = new ActionDescriptor();
var desc3 = new ActionDescriptor();
// presetKind → default
desc3.putEnumerated(s2t("presetKind"), s2t("presetKindType"), s2t("presetKindDefault"));
desc2.putObject(c2t("Type"), c2t("HStr"), desc3);
desc1.putObject(c2t("Usng"), c2t("AdjL"), desc2);
executeAction(c2t("Mk  "), desc1, DialogModes.NO);

// 4) Maske yerine katman küçük resmine odaklan (RGB)
try {
    var selRGB = new ActionDescriptor();
    var selRef = new ActionReference();
    selRef.putEnumerated(c2t('Chnl'), c2t('Chnl'), c2t('RGB '));
    selRGB.putReference(c2t('null'), selRef);
    executeAction(c2t('slct'), selRGB, DialogModes.NO);
} catch(e){}

// 5) Değerler + Colorize ON (HStr/Hst2)
var descSet   = new ActionDescriptor();
var refLayer  = new ActionReference();
refLayer.putEnumerated(c2t("AdjL"), c2t("Ordn"), c2t("Trgt"));
descSet.putReference(c2t("null"), refLayer);

var descHueSat = new ActionDescriptor();
descHueSat.putEnumerated(s2t("presetKind"), s2t("presetKindType"), s2t("presetKindCustom"));
descHueSat.putBoolean(c2t("Clrz"), true); // Renklendir: ON

var adjustmentList = new ActionList();
var singleAdj = new ActionDescriptor();
singleAdj.putEnumerated(c2t("Chnl"), c2t("Chnl"), c2t("Cmps"));
singleAdj.putInteger(c2t("H   "), HUE_UI);
singleAdj.putInteger(c2t("Strt"), SAT_UI);
singleAdj.putInteger(c2t("Lght"), LGT_UI);
adjustmentList.putObject(c2t("Hst2"), singleAdj);
descHueSat.putList(c2t("Adjs"), adjustmentList);
descSet.putObject(c2t("T   "), c2t("HStr"), descHueSat);
executeAction(c2t("setd"), descSet, DialogModes.NO);

// 6) DIŞA AKTAR / KAYDET — isim tam: "<MODEL_NAME> <COLOR_NAME>"
var outFolder = OUT_DIR ? Folder(OUT_DIR) : File(doc.fullName).parent;
if (!outFolder.exists) outFolder.create();

var baseName = norm(MODEL_NAME);
var colorPart = norm(COLOR_NAME);
var finalBase = baseName + " " + colorPart;
if (LOWERCASE) { finalBase = finalBase.toLowerCase(); }

// PNG (benzersiz isim)
var pngFile = makeUniquePath(outFolder.fsName, finalBase, ".png");
var expOpt = new ExportOptionsSaveForWeb();
expOpt.format = SaveDocumentType.PNG;
expOpt.PNG8 = false;
expOpt.transparency = true;
expOpt.interlaced = false;
expOpt.includeProfile = false;
doc.exportDocument(pngFile, ExportType.SAVEFORWEB, expOpt);

// PSD (benzersiz isim)
var psdFile = makeUniquePath(outFolder.fsName, finalBase, ".psd");
var psdOpt = new PhotoshopSaveOptions();
psdOpt.layers = true;
psdOpt.embedColorProfile = true;
doc.saveAs(psdFile, psdOpt, false, Extension.LOWERCASE);
"""

def list_psds(folder: str):
    p = Path(folder)
    if not p.is_dir():
        raise FileNotFoundError(f"Klasör bulunamadı: {folder}")
    psds = sorted([f for f in p.iterdir() if f.is_file() and f.suffix.lower() == ".psd"])
    if not psds:
        raise FileNotFoundError(f"Klasörde .psd dosyası yok: {folder}")
    return psds

def main():
    # 0) Çıktı klasörü
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # 1) Renkleri Excel'den yükle
    colors = load_colors(EXCEL_PATH, SHEET_NAME)
    print(f"🎨 Excel'den {len(colors)} renk okundu.")

    # 2) PSD listesini al
    psd_files = list_psds(FOLDER)
    print(f"🗂️ {len(psd_files)} PSD bulundu.")

    # 3) Photoshop bağlan
    try:
        app = gencache.EnsureDispatch("Photoshop.Application")
    except Exception:
        app = Dispatch("Photoshop.Application")
    try: app.Visible = True
    except Exception: pass
    try: app.DisplayDialogs = 3  # psDisplayNoDialogs
    except Exception: pass

    # 4) Her PSD × Excel rengi
    for psd_path in psd_files:
        model_name = sanitize_filename(psd_path.stem)  # <— MODEL ADINI BURADAN AL
        print(f"\n📂 Model: {psd_path.name}")
        for i, c in enumerate(colors, 1):
            color_name = sanitize_filename(str(c["name"]))
            if LOWERCASE_OUTPUT:
                color_name = color_name.lower()
                model_name_js = model_name.lower()
            else:
                model_name_js = model_name

            h = int(c["h"]); s = int(c["s"]); l = int(c["l"])
            print(f"  [{i:02d}/{len(colors)}] {model_name} → {color_name} (H={h}, S={s}, L={l})")

            # PSD'yi aç
            doc = app.Open(str(psd_path))

            # JS parametreleri
            out_dir_js   = "'" + OUTPUT_DIR.replace("\\", "/") + "'"
            color_js     = color_name.replace("'", "\\'")
            model_js     = model_name_js.replace("'", "\\'")
            lower_js     = "true" if LOWERCASE_OUTPUT else "false"

            js = (JS_APPLY_AND_EXPORT
                  .replace("MODEL_NAME_JS", f"'{model_js}'")
                  .replace("COLOR_NAME_JS", f"'{color_js}'")
                  .replace("HUE_JS", str(h))
                  .replace("SAT_JS", str(s))
                  .replace("LIGHT_JS", str(l))
                  .replace("OUT_DIR_JS", out_dir_js)
                  .replace("LOWERCASE_JS", lower_js)
            )

            try:
                app.DoJavaScript(js)
            except Exception as e:
                print(f"    ❌ Hata (renk uygulanamadı): {e}")
            finally:
                # Belgeyi kaydetmeden kapat (2 = psDoNotSaveChanges)
                try:
                    doc.Close(2)
                except Exception:
                    pass

            time.sleep(0.15)

    print("\n✅ Tamamlandı. Çıktılar klasörü:", OUTPUT_DIR)

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"❌ Hata: {e}")
        sys.exit(1)
