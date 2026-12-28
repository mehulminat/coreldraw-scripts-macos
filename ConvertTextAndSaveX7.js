// ConvertTextAndSaveX7.js  (CorelDRAW JavaScript)
// 1. Converts ALL text to curves (pages, master layers, groups, PowerClips)
// 2. Saves a copy in Downloads as  name-c2c-x7.cdr  in X7 format (version 17)
// 3. Restores the open document so the text stays editable

// ================= SETTINGS =================
// Version: 17 = X7, 16 = X6, 15 = X5, 14 = X4, 13 = X3
const SAVE_VERSION = 17;
const SUFFIX = "-c2c-x7";
const DOWNLOADS_FOLDER = "/Users/mehul/Downloads/";
// true = undo the conversion in the open file after saving the copy
const RESTORE_ORIGINAL = true;
const INCLUDE_POWERCLIP = true;
const INCLUDE_MASTER = true;
// ============================================

const cdrTextShape = 6;
const cdrGroupShape = 7;

const app = host;
const doc = app.ActiveDocument;

function readProp(obj, name) {
  try {
    const v = obj[name];
    if (v === undefined || v === null) return "";
    return String(v);
  } catch (e) {
    return "";
  }
}

function collectText(shapes, list) {
  for (let i = 1; i <= shapes.Count; i++) {
    const s = shapes.Item(i);
    if (s.Type === cdrTextShape) list.push(s);
    if (s.Type === cdrGroupShape) collectText(s.Shapes, list);
    if (INCLUDE_POWERCLIP) {
      let pc = null;
      try { pc = s.PowerClip; } catch (e) { pc = null; }
      if (pc) collectText(pc.Shapes, list);
    }
  }
}

function processLayers(layers, list, unlocked) {
  for (let i = 1; i <= layers.Count; i++) {
    const layer = layers.Item(i);
    if (!layer.Editable) {
      layer.Editable = true;
      unlocked.push(layer);
    }
    collectText(layer.Shapes, list);
  }
}

function main() {
  if (!doc) {
    alert("No document is open.");
    return;
  }

  // Document name, without any folder part
  let fileName = readProp(doc, "FileName");
  if (!fileName) fileName = readProp(doc, "Title");
  if (!fileName) fileName = readProp(doc, "Name");
  const slashPos = fileName.lastIndexOf("/");
  if (slashPos >= 0) fileName = fileName.substring(slashPos + 1);
  if (!fileName) fileName = "Untitled";

  // logo.cdr  becomes  logo-c2c-x7.cdr
  const dot = fileName.lastIndexOf(".");
  const baseName = dot > 0 ? fileName.substring(0, dot) : fileName;
  const newPath = DOWNLOADS_FOLDER + baseName + SUFFIX + ".cdr";

  const textShapes = [];
  const unlockedLayers = [];
  let converted = 0;
  let failed = 0;

  app.Optimization = true;
  doc.BeginCommandGroup("Convert Text To Curves");
  try {
    for (let p = 1; p <= doc.Pages.Count; p++) {
      processLayers(doc.Pages.Item(p).Layers, textShapes, unlockedLayers);
    }
    if (INCLUDE_MASTER) processLayers(doc.MasterPage.Layers, textShapes, unlockedLayers);

    for (const s of textShapes) {
      try {
        if (s.Locked) s.Locked = false;
        s.ConvertToCurves();
        converted++;
      } catch (e) {
        failed++;
      }
    }
    for (const layer of unlockedLayers) layer.Editable = false;
  } catch (e) {
    alert("Convert error: " + e.message);
  }
  doc.EndCommandGroup();
  app.Optimization = false;
  app.Refresh();

  // Save the converted copy in the older version
  let saved = false;
  try {
    const opt = app.CreateStructSaveAsOptions();
    opt.Version = SAVE_VERSION;
    opt.Overwrite = true;
    doc.SaveAsCopy(newPath, opt);
    saved = true;
  } catch (e) {
    alert("Save failed: " + e.message + "\nPath: " + newPath);
  }

  // Bring back the editable text in the open document
  if (RESTORE_ORIGINAL && converted > 0) {
    try {
      doc.Undo(1);
      app.Refresh();
    } catch (e) {
      alert("Copy saved, but undo failed. Press Cmd+Z to restore the text.");
    }
  }

  if (saved) {
    let msg = "Done!\nText converted: " + converted;
    if (failed) msg += "\nFailed: " + failed;
    msg += "\n\nSaved as version " + SAVE_VERSION + ":\n" + newPath;
    alert(msg);
  }
}

main();
