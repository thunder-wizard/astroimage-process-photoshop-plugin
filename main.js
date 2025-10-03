/* Updated UXP Plugin for Correct Group Creation and TIFF Layer Movement */

const fs = require("uxp").storage.localFileSystem;
const photoshop = require("photoshop");
const { app, action, core } = photoshop;
const batchPlay = action.batchPlay;

const logEl = document.getElementById("log");
const runBtn = document.getElementById("runBtn");

function log(...args) {
  console.log(...args);
  logEl.textContent += args.join(" ") + "\n";
  logEl.scrollTop = logEl.scrollHeight;
}

/** Group definitions and required base filenames */
const GROUP_ORDER = [
  {
    key: "rgb_combined",
    name: "RGB Combined",
    required: "Starless_RGB_Combined",
    blend: "normal"
  },
  {
    key: "rgb",
    name: "RGB",
    required: "Starless_L_RGB",
    blend: "normal"
  },
  {
    key: "lum",
    name: "Luminosity",
    required: "Starless_L",
    blend: "luminosity"
  },
  {
    key: "nb_rgb",
    name: "Narrowband RGB",
    required: "Starless_NB_RGB",
    blend: "screen"
  },
  {
    key: "hoo",
    name: "HOO",
    required: "Starless_HOO_Combined",
    blend: "screen"
  },
  {
    key: "sulfur",
    name: "Sulfur",
    required: "Starless_SII",
    blend: "screen"
  },
  {
    key: "oxygen",
    name: "Oxygen",
    required: "Starless_OIII",
    blend: "screen"
  },
  {
    key: "hydrogen",
    name: "Hydrogen",
    required: "Starless_Ha",
    blend: "passThrough"
  },
  {
    key: "global",
    name: "Global Adjustments",
    required: null,
    blend: "passThrough"
  },
  {
    key: "stars",
    name: "Stars",
    required: ["Stars_RGB_Combined", "Stars_HOO_Combined"],
    blend: "screen"
  },
  {
    key: "annotation",
    name: "Annotation",
    required: "Annotation",
    blend: "screen"
  },
];

const LAYER_BLEND = [
  {
    name: "Starless_RGB_Combined",
    blend: "normal"
  },
  {
    name: "Starless_L_RGB",
    blend: "normal"
  },
  {
    name: "Starless_L",
    blend: "normal"
  },
  {
    name: "Starless_NB_RGB",
    blend: "normal"
  },
  {
    name: "Starless_HOO_Combined",
    blend: "normal"
  },
  {
    name: "Starless_SII",
    blend: "normal"
  },
  {
    name: "Starless_OIII",
    blend: "normal"
  },
  {
    name: "Starless_Ha",
    blend: "normal"
  },
  {
    name: "Stars_HOO_Combined",
    blend: "normal"
  },
  {
    name: "Stars_RGB_Combined",
    blend: "color"
  },
  {
    name: "Annotation",
    blend: "normal"
  }
]

const FILTER_LIST = {
  // "Color Fill", "Hue/Saturation", "Color Balance", "Levels", "Burn and Dodge", "End Points"
  "rgb_combined": [false, true, true, true, true, true],
  "rgb": [false, true, true, true, true, true],
  "lum": [false, false, false, true, true, true],
  "nb_rgb": [false, true, true, true, true, true],
  "hoo": [false, true, true, true, false, true],
  "sulfur": [false, true, false, true, true, true],
  "oxygen": [false, true, false, true, true, true],
  "hydrogen": [false, true, false, true, true, true],
  "global": [true, true, true, false, true, true],
  "stars": [false, true, false, true, false, false],
  "annotation": [false, false, false, false, false, false],
}

/** Normalize filename for matching (lowercase, strip version suffixes) */
function normalizeName(name) {
  return (name || "").toLowerCase().replace(/[\s_-]+/g, "_");
}

/** Pick TIFF files from selected folder */
// async function pickTiffFiles() {
//   const folder = await fs.getFolder();
//   if (!folder) throw new Error("No folder selected");
//   const entries = await folder.getEntries();
//   const tiffs = entries.filter(e => e.isFile && /\.(tif|tiff)$/i.test(e.name));

//   // Sort according to LAYER_BLEND order
//   const sorted = tiffs.sort((a, b) => {
//     const aName = a.name.replace(/\.(tif|tiff)$/i, "");
//     const bName = b.name.replace(/\.(tif|tiff)$/i, "");
//     const aIndex = LAYER_BLEND.findIndex(l => l.name === aName);
//     const bIndex = LAYER_BLEND.findIndex(l => l.name === bName);

//     // Any file not in LAYER_BLEND goes to the end
//     return (aIndex === -1 ? 999 : aIndex) - (bIndex === -1 ? 999 : bIndex);
//   });
//   return sorted;
// }

async function pickTiffFiles() {
  const folder = await fs.getFolder();
  if (!folder) throw new Error("No folder selected");

  const entries = await folder.getEntries();

  // Map for quick lookup of files in folder (without extension)
  const fileMap = new Map(
    entries
      .filter(e => e.isFile && /\.(tif|tiff)$/i.test(e.name))
      .map(e => [e.name.replace(/\.(tif|tiff)$/i, ""), e])
  );

  // Keep only files that exist in folder, in LAYER_BLEND order
  const sorted = LAYER_BLEND
    .map(layer => fileMap.get(layer.name))   // lookup by name
    .filter(Boolean);                        // drop missing ones

  return sorted;
}

/** Import TIFFs into a single new document */
async function importTiffsAsLayers(tiffFiles) {
  if (tiffFiles.length === 0) throw new Error("No TIFF files found");

  const firstFile = tiffFiles[0];
  const tiffLayers = {};
  await app.open(firstFile);
  let targetDoc = app.activeDocument;
  targetDoc.title = "Astro_Stack_import";

  // Rename first layer
  try {
    const firstLayer = targetDoc.activeLayers[0] || targetDoc.layers[0];
    if (!firstLayer.isBackgroundLayer) {
      firstLayer.name = firstFile.name.replace(/\.(tif|tiff)$/i, "");
    }
    tiffLayers[firstLayer.name] = firstLayer;

    let config = LAYER_BLEND.find(l => l.name === firstLayer.name);
    if (config) {
      await batchPlay(
        [{
          _obj: "set",
          _target: [{ _ref: "layer", _id: firstLayer._id }],
          to: { _obj: "layer", mode: { _enum: "blendMode", _value: config.blend } },
          _options: { dialogOptions: "dontDisplay" }
        }],
        { synchronousExecution: false, modalBehavior: "execute" }
      );
    }
  } catch (err) {
    log("Warning: couldn't rename first layer:", err.message);
  }

  // Import remaining
  for (let i = 1; i < tiffFiles.length; i++) {
    await core.executeAsModal(async () => {
      const token = await fs.createSessionToken(tiffFiles[i]);

      // Place the image into activeDocument
      await batchPlay(
        [{
          _obj: "placeEvent",
          null: { _path: token, _kind: "local" },
          freeTransformCenterState: { _enum: "quadCenterState", _value: "QCSAverage" },
          offset: { _obj: "offset", horizontal: { _unit: "pixelsUnit", _value: 0 }, vertical: { _unit: "pixelsUnit", _value: 0 } },
          _options: { dialogOptions: "dontDisplay" }
        }],
        { synchronousExecution: false, modalBehavior: "execute" }
      );

      // Get the active (newly placed) layer
      const activeLayer = app.activeDocument.activeLayers[0];

      // Rename it (strip .tif/.tiff extension)
      const layerName = tiffFiles[i].name.replace(/\.(tif|tiff)$/i, "");
      activeLayer.name = layerName;

      tiffLayers[layerName] = activeLayer;

      // Find matching blend mode from your list
      let config = LAYER_BLEND.find(l => l.name === layerName);
      if (config) {
        await batchPlay(
          [{
            _obj: "set",
            _target: [{ _ref: "layer", _id: activeLayer._id }],
            to: { _obj: "layer", mode: { _enum: "blendMode", _value: config.blend } },
            _options: { dialogOptions: "dontDisplay" }
          }],
          { synchronousExecution: false, modalBehavior: "execute" }
        );
      }
    }, { commandName: "Import Image as Layer" });
  }

  targetDoc.rasterizeAllLayers()
  // targetDoc = app.activeDocument;
  log("Imported", tiffFiles.length, "TIFFs into document:", targetDoc.title);
  return [targetDoc, tiffLayers];
}

/** Create a group (layerSection) and return it */
async function createGroup(groupName, blendMode) {
  await batchPlay(
    [
      {
        _obj: "make",
        _target: [{ _ref: "layerSection" }],
        using: { _obj: "layerSection", name: groupName },
        _options: { dialogOptions: "dontDisplay" }
      },
      {
        _obj: "set",
        _target: [{ _ref: "layer", _enum: "ordinal", _value: "targetEnum" }],
        to: { _obj: "layer", mode: { _enum: "blendMode", _value: blendMode } },
        _options: { dialogOptions: "dontDisplay" }
      }
    ],
    { synchronousExecution: true }
  );

  // Newly created group is active
  return app.activeDocument.activeLayers[0];
}

/** Create groups and place pixel layers into them */
async function buildGroupsFromImportedDoc(doc) {
  const layerMap = {};
  for (const layer of doc.layers) {
    const name = layer.name || "";
    if (name) {
      layerMap[normalizeName(name)] = layer;
    }
  }

  const createdGroups = {};

  for (const groupDef of GROUP_ORDER) {
    let baseFound = false;
    const required = groupDef.required;

    if (!required) {
      baseFound = true;
    } else if (Array.isArray(required)) {
      baseFound = required.every(r => {
        return Object.keys(layerMap).some(k => k.includes(normalizeName(r)));
      });
    } else {
      baseFound = Object.keys(layerMap).some(k => k.includes(normalizeName(required)));
    }

    if (!baseFound) {
      // log(`Skipping group ${groupDef.name} — required file(s) not found.`);
      continue;
    }

    // log(`Creating group: ${groupDef.name}`);

    // Create group and capture reference
    const newGroup = await createGroup(groupDef.name, groupDef.blend);

    if (!required) {
      continue
    }
    
    // Move layers into group
    const moveTargets = Array.isArray(required) ? required : [required];
    for (const req of moveTargets) {
      const matchKey = Object.keys(layerMap).find(k => k.includes(normalizeName(req)));
      if (!matchKey) continue;
      const layer = layerMap[matchKey];
      try {
        log("Moving", layer.name, "(", layer._id, ")", newGroup.name, "(", newGroup._id, ")");
        await layer.move(newGroup, "placeAfter");
        // await moveLayerToGroup(layer, newGroup);
      } catch (e) {
        log("Error moving layer", layer.name, e.message || e);
      }
    }

    createdGroups[groupDef.key] = newGroup;
  }

  log("Finished building groups. Created groups:", Object.keys(createdGroups).join(", "));
  return createdGroups;
}

/** Add filters for each group */
async function addFilters(group, groupKey) {
  const createdFilterLayers = {};
  let tempName = "";

  if (FILTER_LIST[groupKey] === undefined) {
    log(`No filter configuration for group key: ${groupKey}`);
    return createdFilterLayers;
  }

  if (FILTER_LIST[groupKey][5] === true) {
    try {
      // Levels for end points
      tempName = group ? `${group.name} End Points` : "End Points";
      await batchPlay(
        [
          {
            _obj: "make",
            _target: [{ _ref: "adjustmentLayer" }],
            using: {
              _obj: "adjustmentLayer",
              type: { _obj: "levels" }
            },
            name: tempName,
            _options: { dialogOptions: "dontDisplay" }
          },
          {
            "_obj": "set",
            "_target": [
              {
                "_enum": "ordinal",
                "_ref": "adjustmentLayer"
              }
            ],
            "to": {
              "_obj": "levels",
              "adjustment": [
                {
                  "_obj": "levelsAdjustment",
                  "autoBlackWhite": true,
                  "channel": {
                    "_enum": "channel",
                    "_ref": "channel",
                    "_value": "composite"
                  }
                }
              ],
              "presetKind": {
                "_enum": "presetKindType",
                "_value": "presetKindDefault"
              }
            }
          }
        ],
        { synchronousExecution: true }
      );
      app.activeDocument.activeLayers[0].name = tempName;
      app.activeDocument.activeLayers[0].move(group, "placeInside");
      createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
    } catch (err) {
      log("Error adding star adjustments:", err.message || err);
    }
  }

  if (FILTER_LIST[groupKey][4] === true) {
    try {
      // Burn and Dodge Layer
      tempName = group ? `${group.name} Burn and Dodge` : "Burn and Dodge";
      await batchPlay(
        [{
          _obj: "make",
          _target: [{ _ref: "layer" }],
          using: {
            _obj: "layer",
            name: tempName,
            mode: { _enum: "blendMode", _value: "softLight" }
          },
          _options: { dialogOptions: "dontDisplay" }
        }],
        { synchronousExecution: true, modalBehavior: "execute" }
      );
      app.activeDocument.activeLayers[0].name = tempName;
      app.activeDocument.activeLayers[0].move(group, "placeInside");
      createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
    } catch (err) {
      log("Error adding star adjustments:", err.message || err);
    }
  }

  if (FILTER_LIST[groupKey][3] === true) {
    try {
      // Levels
      tempName = group ? `${group.name} Levels` : "Levels";
      await batchPlay(
        [
          {
            _obj: "make",
            _target: [{ _ref: "adjustmentLayer" }],
            using: {
              _obj: "adjustmentLayer",
              type: { _obj: "levels" }
            },
            name: tempName,
            _options: { dialogOptions: "dontDisplay" }
          }
        ],
        { synchronousExecution: true, modalBehavior: "execute" }
      );
      app.activeDocument.activeLayers[0].name = tempName;
      app.activeDocument.activeLayers[0].move(group, "placeInside");
      createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
    } catch (err) {
      log("Error adding star adjustments:", err.message || err);
    }
  }

  if (FILTER_LIST[groupKey][2] === true) {
    try {
      // Color Balance
      tempName = group ? `${group.name} Color Balance` : "Color Balance";
      await batchPlay(
        [
          {
            _obj: "make",
            _target: [{ _ref: "adjustmentLayer" }],
            using: {
              _obj: "adjustmentLayer",
              type: { _obj: "colorBalance" }
            },
            name: tempName,
            _options: { dialogOptions: "dontDisplay" }
          }
        ],
        { synchronousExecution: true, modalBehavior: "execute" }
      );
      app.activeDocument.activeLayers[0].name = tempName;
      app.activeDocument.activeLayers[0].move(group, "placeInside");
      createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
    } catch (err) {
      log("Error adding star adjustments:", err.message || err);
    }
  }

  if (FILTER_LIST[groupKey][1] === true) {
    if (["hydrogen", "sulfur", "oxygen"].includes(groupKey)) {
      let hueValue = groupKey === "hydrogen" ? 180 : groupKey === "sulfur" ? 0 : 240;
      let lightnessValue = groupKey === "hydrogen" ? -50 : groupKey === "sulfur" ? -50 : -50;
      let saturationValue = groupKey === "hydrogen" ? 100 : groupKey === "sulfur" ? 100 : 100;
      log(groupKey, hueValue, lightnessValue, saturationValue)
      try {
        // HueSaturation for setting
        tempName = group ? `${group.name} Color` : "Color";
        await batchPlay([
          {
            _obj: "make",
            _target: [{ _ref: "adjustmentLayer" }],
            using: {
              _obj: "adjustmentLayer",
              type: {
                _obj: "hueSaturation",
                adjustment: [
                  {
                    _obj: "hueSatAdjustmentV2",
                    channel: {
                      _enum: "channel",
                      _value: "composite"
                    },
                    hue: hueValue,
                    lightness: lightnessValue,
                    saturation: saturationValue
                  }
                ],
                colorize: true,
                presetKind: {
                  _enum: "presetKindType",
                  _value: "presetKindCustom"
                }
              }
            },
            name: tempName,
            _options: { dialogOptions: "dontDisplay" }
          }
        ], { synchronousExecution: true, modalBehavior: "execute" });
        app.activeDocument.activeLayers[0].name = tempName;
        app.activeDocument.activeLayers[0].move(group, "placeInside");
        createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
      } catch (err) {
        log("Error adding star adjustments:", err.message || err);
      }
    } else {
      try {
        // Hue/Saturation
        tempName = group ? `${group.name} Hue/Saturation` : "Hue/Saturation";
        await batchPlay(
          [
            {
              _obj: "make",
              _target: [{ _ref: "adjustmentLayer" }],
              using: {
                _obj: "adjustmentLayer",
                type: { _obj: "hueSaturation" }
              },
              name: tempName,
              _options: { dialogOptions: "dontDisplay" }
            }
          ],
          { synchronousExecution: true, modalBehavior: "execute" }
        );
        app.activeDocument.activeLayers[0].name = tempName;
        app.activeDocument.activeLayers[0].move(group, "placeInside");
        createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
      } catch (err) {
        log("Error adding star adjustments:", err.message || err);
      }
    }
  }

  if (FILTER_LIST[groupKey][0] === true) {
    try {
      // Color Fill + Hydrogen Adjustments
      tempName = group ? `${group.name} Color Fill` : "Color Fill";
      await batchPlay(
        [{
          _obj: "make",
          _target: [{ _ref: "contentLayer" }],
          using: {
            _obj: "contentLayer",
            type: {
              _obj: "solidColorLayer",
              color: {
                _obj: "RGBColor",
                red: 0,
                green: 0,
                blue: 0
              }
            }
          },
          _options: { dialogOptions: "dontDisplay" }
        }],
        { synchronousExecution: true, modalBehavior: "execute" }
      );
      app.activeDocument.activeLayers[0].name = tempName;
      app.activeDocument.activeLayers[0].blendMode = "lighten";
      app.activeDocument.activeLayers[0].move(group, "placeInside");
      createdFilterLayers[tempName] = app.activeDocument.activeLayers[0];
    } catch (err) {
      log("Error adding star adjustments:", err.message || err);
    }
  }

  return createdFilterLayers;
}

/** Main Processing Flow */
async function runProcessor() {
  try {
    logEl.textContent = "";
    log("Select folder with TIFF images...");
    const tiffs = await pickTiffFiles();
    if (!tiffs || tiffs.length === 0) {
      log("No TIFFs found in that folder. Exiting.");
      return;
    }

    tiffs.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));

    await core.executeAsModal(async () => {
      const [doc, tiffLayers] = await importTiffsAsLayers(tiffs);
      const groups = await buildGroupsFromImportedDoc(doc);
      for (let groupkey in groups) {
        await addFilters(groups[groupkey], groupkey);
      }
      log("Processing complete.");
    }, { commandName: "Astro Layer Processor" });
  } catch (err) {
    log("ERROR:", err.message || err);
  }
}

runBtn.addEventListener("click", runProcessor);
