/**
 * Randomize Selection on Active Artboard
 * Version: 1.12
 * --------------------------------------
 * Randomizes selected Illustrator objects within the bounds
 * of the currently active artboard.
 *
 * Features:
 * - Optional random position
 * - Keeps objects fully inside the active artboard
 * - Uses visibleBounds
 * - Treats grouped objects as a single unit
 * - Optional random rotation
 * - Optional random scaling
 * - Optional overlap avoidance
 *
 * Notes:
 * - Overlap avoidance is best-effort, based on visible-bounds rectangles.
 * - If overlap avoidance cannot find a clean placement, the object will
 *   still be placed with overlap.
 * - Items that are too large to fit the artboard after scaling/rotation
 *   will be skipped and reported.
 * - Uses visible bounds, which is usually what users expect visually.
 */

(function randomizeSelectionOnActiveArtboard() {
    if (app.documents.length === 0) {
        alert("No open document found.");
        return;
    }

    var doc = app.activeDocument;

    if (!doc.selection || doc.selection.length === 0) {
        alert("Please select at least one object.");
        return;
    }

    showOptionsDialog(doc);

    // ------------------------------------------------------------
    // UI
    // ------------------------------------------------------------

    function showOptionsDialog(doc) {
        var w = new Window("dialog", "Randomize on Active Artboard");
        w.orientation = "column";
        w.alignChildren = "fill";

        // Position panel
        var posPanel = w.add("panel", undefined, "Position Options");
        posPanel.orientation = "column";
        posPanel.alignChildren = "left";
        posPanel.margins = 12;

        var positionChk = posPanel.add("checkbox", undefined, "Randomize Position");
        positionChk.value = true;

        var overlapChk = posPanel.add("checkbox", undefined, "Avoid Overlapping Objects");
        overlapChk.value = false;

        var overlapGroup = posPanel.add("group");
        overlapGroup.orientation = "row";
        overlapGroup.add("statictext", undefined, "Placement attempts per item:");
        var attemptsField = overlapGroup.add("edittext", undefined, "250");
        attemptsField.characters = 6;

        var paddingGroup = posPanel.add("group");
        paddingGroup.orientation = "row";
        paddingGroup.add("statictext", undefined, "Padding between objects (pt):");
        var paddingField = paddingGroup.add("edittext", undefined, "0");
        paddingField.characters = 6;

        var fallbackNote = posPanel.add(
            "statictext",
            undefined,
            "If no clean position is found, objects will be placed with overlap."
        );
        fallbackNote.characters = 52;

        // Rotation panel
        var rotPanel = w.add("panel", undefined, "Rotation Options");
        rotPanel.orientation = "column";
        rotPanel.alignChildren = "left";
        rotPanel.margins = 12;

        var rotateChk = rotPanel.add("checkbox", undefined, "Randomize Rotation");
        rotateChk.value = false;

        var rotRangeGroup = rotPanel.add("group");
        rotRangeGroup.orientation = "row";
        rotRangeGroup.add("statictext", undefined, "Min angle:");
        var minRotateField = rotRangeGroup.add("edittext", undefined, "-30");
        minRotateField.characters = 6;
        rotRangeGroup.add("statictext", undefined, "Max angle:");
        var maxRotateField = rotRangeGroup.add("edittext", undefined, "30");
        maxRotateField.characters = 6;

        // Scale panel
        var scalePanel = w.add("panel", undefined, "Scale Options");
        scalePanel.orientation = "column";
        scalePanel.alignChildren = "left";
        scalePanel.margins = 12;

        var scaleChk = scalePanel.add("checkbox", undefined, "Randomize Scale");
        scaleChk.value = false;

        var scaleRangeGroup = scalePanel.add("group");
        scaleRangeGroup.orientation = "row";
        scaleRangeGroup.add("statictext", undefined, "Min scale %:");
        var minScaleField = scaleRangeGroup.add("edittext", undefined, "80");
        minScaleField.characters = 6;
        scaleRangeGroup.add("statictext", undefined, "Max scale %:");
        var maxScaleField = scaleRangeGroup.add("edittext", undefined, "120");
        maxScaleField.characters = 6;

        // Buttons
        var btnGroup = w.add("group");
        btnGroup.alignment = "right";
        var randomizeBtn = btnGroup.add("button", undefined, "Randomize");
        var closeBtn = btnGroup.add("button", undefined, "Close", {name: "cancel"});

        togglePositionFields();
        toggleRotationFields();
        toggleScaleFields();

        positionChk.onClick = togglePositionFields;
        overlapChk.onClick = togglePositionFields;
        rotateChk.onClick = toggleRotationFields;
        scaleChk.onClick = toggleScaleFields;

        function togglePositionFields() {
            var positionEnabled = positionChk.value;
            overlapChk.enabled = positionEnabled;
            overlapGroup.enabled = positionEnabled && overlapChk.value;
            paddingGroup.enabled = positionEnabled && overlapChk.value;
            fallbackNote.enabled = positionEnabled;
        }

        function toggleRotationFields() {
            rotRangeGroup.enabled = rotateChk.value;
        }

        function toggleScaleFields() {
            scaleRangeGroup.enabled = scaleChk.value;
        }

        function getDialogValues() {
            var result = {
                enablePosition: positionChk.value,
                overlapAvoidance: positionChk.value ? overlapChk.value : false,
                overlapAttempts: parseInt(attemptsField.text, 10),
                padding: parseFloat(paddingField.text),

                enableRotate: rotateChk.value,
                minRotate: parseFloat(minRotateField.text),
                maxRotate: parseFloat(maxRotateField.text),

                enableScale: scaleChk.value,
                minScale: parseFloat(minScaleField.text),
                maxScale: parseFloat(maxScaleField.text)
            };

            if (!result.enablePosition && !result.enableRotate && !result.enableScale) {
                alert("Please enable at least one randomization option.");
                return null;
            }

            if (result.enablePosition && result.overlapAvoidance) {
                if (isNaN(result.overlapAttempts) || result.overlapAttempts < 1) {
                    alert("Placement attempts must be a whole number greater than 0.");
                    return null;
                }

                if (isNaN(result.padding) || result.padding < 0) {
                    alert("Padding must be 0 or greater.");
                    return null;
                }
            }

            if (result.enableRotate) {
                if (isNaN(result.minRotate) || isNaN(result.maxRotate)) {
                    alert("Rotation values must be valid numbers.");
                    return null;
                }
                if (result.minRotate > result.maxRotate) {
                    alert("Minimum rotation cannot be greater than maximum rotation.");
                    return null;
                }
            }

            if (result.enableScale) {
                if (isNaN(result.minScale) || isNaN(result.maxScale)) {
                    alert("Scale values must be valid numbers.");
                    return null;
                }
                if (result.minScale <= 0 || result.maxScale <= 0) {
                    alert("Scale percentages must be greater than 0.");
                    return null;
                }
                if (result.minScale > result.maxScale) {
                    alert("Minimum scale cannot be greater than maximum scale.");
                    return null;
                }
            }

            return result;
        }

        randomizeBtn.onClick = function () {
            var settings = getDialogValues();
            if (!settings) {
                return;
            }

            runRandomize(doc, settings);
        };

        closeBtn.onClick = function () {
            w.close();
        };

        w.show();
    }

    // ------------------------------------------------------------
    // Core randomize logic
    // ------------------------------------------------------------

    function runRandomize(doc, settings) {
        var selectedItems = getTopLevelSelection(doc.selection);
        if (selectedItems.length === 0) {
            alert("No valid selectable page items were found.");
            return;
        }

        var artboardIndex = doc.artboards.getActiveArtboardIndex();
        var artboardRect = doc.artboards[artboardIndex].artboardRect;
        var artboardBounds = normalizeRect(artboardRect);

        var skippedItems = [];
        var placedRects = [];
        var maxPlacementAttempts = (settings.enablePosition && settings.overlapAvoidance) ? settings.overlapAttempts : 1;

        for (var i = 0; i < selectedItems.length; i++) {
            var item = selectedItems[i];

            if (!isMovablePageItem(item)) {
                skippedItems.push(getItemLabel(item) + " (not movable)");
                continue;
            }

            try {
                if (settings.enableScale) {
                    var scalePct = randomInRange(settings.minScale, settings.maxScale);
                    resizeItemFromCenter(item, scalePct);
                }

                if (settings.enableRotate) {
                    var angle = randomInRange(settings.minRotate, settings.maxRotate);
                    rotateItemFromCenter(item, angle);
                }

                var bounds = getVisibleBoundsRect(item);
                if (!bounds) {
                    skippedItems.push(getItemLabel(item) + " (could not read bounds)");
                    continue;
                }

                var itemWidth = bounds.width;
                var itemHeight = bounds.height;

                if ((settings.enablePosition || settings.enableRotate || settings.enableScale) &&
                    (itemWidth > artboardBounds.width || itemHeight > artboardBounds.height)) {
                    skippedItems.push(getItemLabel(item) + " (too large to fit on artboard)");
                    continue;
                }

                if (settings.enablePosition) {
                    var placed = false;
                    var candidate = null;

                    for (var attempt = 0; attempt < maxPlacementAttempts; attempt++) {
                        candidate = getRandomPlacementRect(artboardBounds, itemWidth, itemHeight);

                        if (settings.overlapAvoidance) {
                            if (rectIntersectsAny(candidate, placedRects, settings.padding)) {
                                continue;
                            }
                        }

                        moveItemToRect(item, candidate);
                        placedRects.push(candidate);
                        placed = true;
                        break;
                    }

                    if (!placed) {
                        candidate = getRandomPlacementRect(artboardBounds, itemWidth, itemHeight);
                        moveItemToRect(item, candidate);
                        placedRects.push(candidate);
                    }
                } else {
                    placedRects.push(bounds);
                }

            } catch (err) {
                skippedItems.push(getItemLabel(item) + " (" + err.message + ")");
            }
        }

        redraw();

        if (skippedItems.length > 0) {
            alert(
                "Randomize finished with some skipped items:\n\n" +
                skippedItems.join("\n")
            );
        }
    }

    // ------------------------------------------------------------
    // Selection helpers
    // ------------------------------------------------------------

    function getTopLevelSelection(selection) {
        var result = [];
        var i, j, item, parent, isNestedSelected;

        for (i = 0; i < selection.length; i++) {
            item = selection[i];

            if (!isPageItemLike(item)) {
                continue;
            }

            isNestedSelected = false;
            parent = item.parent;

            while (parent && parent.typename !== "Document") {
                for (j = 0; j < selection.length; j++) {
                    if (selection[j] === parent) {
                        isNestedSelected = true;
                        break;
                    }
                }

                if (isNestedSelected) {
                    break;
                }

                parent = parent.parent;
            }

            if (!isNestedSelected) {
                result.push(item);
            }
        }

        return result;
    }

    function isPageItemLike(item) {
        if (!item || !item.typename) {
            return false;
        }

        var allowed = {
            PathItem: true,
            GroupItem: true,
            CompoundPathItem: true,
            TextFrame: true,
            PlacedItem: true,
            RasterItem: true,
            SymbolItem: true,
            MeshItem: true,
            PluginItem: true,
            GraphItem: true,
            NonNativeItem: true
        };

        return !!allowed[item.typename];
    }

    function isMovablePageItem(item) {
        if (!isPageItemLike(item)) {
            return false;
        }

        try {
            if (item.locked || item.hidden) {
                return false;
            }
        } catch (e) {}

        return true;
    }

    function getItemLabel(item) {
        try {
            if (item.name && item.name !== "") {
                return item.name;
            }
        } catch (e) {}

        return item.typename;
    }

    // ------------------------------------------------------------
    // Bounds and geometry
    // ------------------------------------------------------------

    function normalizeRect(rect) {
        var left = rect[0];
        var top = rect[1];
        var right = rect[2];
        var bottom = rect[3];

        return {
            left: left,
            top: top,
            right: right,
            bottom: bottom,
            width: right - left,
            height: top - bottom
        };
    }

    function getVisibleBoundsRect(item) {
        try {
            var b = item.visibleBounds;
            return normalizeRect(b);
        } catch (e) {
            return null;
        }
    }

    function getRandomPlacementRect(containerRect, width, height) {
        var minLeft = containerRect.left;
        var maxLeft = containerRect.right - width;
        var maxTop = containerRect.top;
        var minTop = containerRect.bottom + height;

        var left = randomInRange(minLeft, maxLeft);
        var top = randomInRange(minTop, maxTop);

        return {
            left: left,
            top: top,
            right: left + width,
            bottom: top - height,
            width: width,
            height: height
        };
    }

    function rectIntersectsAny(testRect, rectArray, padding) {
        for (var i = 0; i < rectArray.length; i++) {
            if (rectsIntersect(testRect, rectArray[i], padding)) {
                return true;
            }
        }
        return false;
    }

    function rectsIntersect(a, b, padding) {
        var aLeft = a.left - padding;
        var aRight = a.right + padding;
        var aTop = a.top + padding;
        var aBottom = a.bottom - padding;

        var bLeft = b.left;
        var bRight = b.right;
        var bTop = b.top;
        var bBottom = b.bottom;

        if (aRight <= bLeft) return false;
        if (aLeft >= bRight) return false;
        if (aBottom >= bTop) return false;
        if (aTop <= bBottom) return false;

        return true;
    }

    // ------------------------------------------------------------
    // Transform helpers
    // ------------------------------------------------------------

    function moveItemToRect(item, targetRect) {
        var currentBounds = getVisibleBoundsRect(item);
        if (!currentBounds) {
            throw new Error("Unable to determine current bounds.");
        }

        var deltaX = targetRect.left - currentBounds.left;
        var deltaY = targetRect.top - currentBounds.top;

        item.translate(deltaX, deltaY);
    }

    function resizeItemFromCenter(item, scalePct) {
        item.resize(
            scalePct,
            scalePct,
            true,
            true,
            true,
            true,
            scalePct,
            Transformation.CENTER
        );
    }

    function rotateItemFromCenter(item, angle) {
        item.rotate(
            angle,
            true,
            true,
            true,
            true,
            Transformation.CENTER
        );
    }

    // ------------------------------------------------------------
    // Utility helpers
    // ------------------------------------------------------------

    function randomInRange(min, max) {
        return min + (Math.random() * (max - min));
    }

})();