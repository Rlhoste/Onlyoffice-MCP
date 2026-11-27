(function (window) {
  "use strict";

  var socket = null;
  var reconnectTimer = null;
  var reconnectDelay = 1000;
  var MAX_RECONNECT_DELAY = 10000;
  var bridgeHistory = [];

  function send(id, result, error) {
    if (!socket || socket.readyState !== WebSocket.OPEN) return;
    socket.send(JSON.stringify({ id: id, result: result, error: error || null }));
  }

  function connect() {
    if (socket && (socket.readyState === WebSocket.OPEN || socket.readyState === WebSocket.CONNECTING)) return;
    clearTimeout(reconnectTimer);
    var url = "ws://127.0.0.1:2021/plugin?token=" + encodeURIComponent(window.ONLYOFFICE_BRIDGE_TOKEN || "");
    socket = new WebSocket(url);

    socket.onopen = function () {
      reconnectDelay = 1000;
      console.log("[OpenCode bridge] connected");
    };
    socket.onmessage = function (event) {
      try {
        handle(JSON.parse(event.data));
      } catch (error) {
        console.error("[OpenCode bridge] invalid command", error);
      }
    };
    socket.onerror = function () {
      if (socket) socket.close();
    };
    socket.onclose = function () {
      socket = null;
      reconnectTimer = setTimeout(connect, reconnectDelay);
      reconnectDelay = Math.min(reconnectDelay * 2, MAX_RECONNECT_DELAY);
    };
  }

  function inspectPresentation(id) {
    window.Asc.plugin.callCommand(function () {
      try {
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        var current = presentation.GetCurSlideIndex ? presentation.GetCurSlideIndex() : null;
        var summaries = [];
        for (var i = 0; i < slides.length; i++) {
          var drawings = slides[i].GetAllDrawings ? slides[i].GetAllDrawings() : [];
          summaries.push({ index: i, drawingCount: drawings.length });
        }
        return {
          ok: true,
          editorType: "slide",
          slideCount: slides.length,
          currentSlideIndex: current,
          slides: summaries,
          capabilities: {
            getAllSlides: Boolean(presentation.GetAllSlides),
            getCurrentSlideIndex: Boolean(presentation.GetCurSlideIndex),
            createSlide: Boolean(presentation.CreateSlide),
            addSlide: Boolean(presentation.AddSlide),
            duplicateSlide: Boolean(slides.length && slides[0].Duplicate),
            removeSlide: Boolean(presentation.RemoveSlide || presentation.RemoveSlides)
          }
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      send(id, result || { ok: false, error: "ONLYOFFICE returned no result" });
    });
  }

  function inspectSlide(id, params) {
    window.Asc.scope.bridgeSlideIndex = (typeof params.slideIndex === "number") ? params.slideIndex : null;
    window.Asc.plugin.callCommand(function () {
      function safeCall(object, method, fallback) {
        try {
          return object && typeof object[method] === "function" ? object[method]() : fallback;
        } catch (_) {
          return fallback;
        }
      }
      function finiteOrNull(value) {
        return typeof value === "number" && isFinite(value) ? value : null;
      }
      function sanitizeJson(value, depth, seen) {
        if (value === null || typeof value === "boolean") return value;
        if (typeof value === "number") return isFinite(value) ? value : null;
        if (typeof value === "string") return value.length > 500 ? value.substring(0, 500) + "…" : value;
        if (typeof value !== "object" || depth >= 6) return null;
        if (seen.indexOf(value) !== -1) return "[circular]";
        seen.push(value);
        if (Array.isArray(value)) {
          var arrayResult = [];
          for (var a = 0; a < value.length && a < 40; a++) arrayResult.push(sanitizeJson(value[a], depth + 1, seen));
          return arrayResult;
        }
        var objectResult = {};
        var keys = Object.keys(value);
        for (var k = 0; k < keys.length && k < 80; k++) objectResult[keys[k]] = sanitizeJson(value[keys[k]], depth + 1, seen);
        return objectResult;
      }
      function extractText(value) {
        var parts = [];
        var seen = [];
        function walk(item, key, depth) {
          if (parts.join(" ").length >= 500 || depth > 10) return;
          if (typeof item === "string" && /^(text|t|value|content)$/i.test(key) && item.replace(/\s/g, "")) {
            parts.push(item.replace(/^\s+|\s+$/g, ""));
            return;
          }
          if (!item || typeof item !== "object" || seen.indexOf(item) !== -1) return;
          seen.push(item);
          if (Array.isArray(item)) {
            for (var i = 0; i < item.length; i++) walk(item[i], key, depth + 1);
          } else {
            var keys = Object.keys(item);
            for (var j = 0; j < keys.length; j++) walk(item[keys[j]], keys[j], depth + 1);
          }
        }
        walk(value, "", 0);
        var text = parts.join(" ").replace(/\s+/g, " ").replace(/^\s+|\s+$/g, "");
        return text ? (text.length > 500 ? text.substring(0, 500) + "…" : text) : null;
      }
      function getDrawingText(drawing, fallbackJson) {
        try {
          var content = drawing && typeof drawing.GetContent === "function"
            ? drawing.GetContent()
            : (drawing && typeof drawing.GetDocContent === "function" ? drawing.GetDocContent() : null);
          if (content && typeof content.GetText === "function") {
            var text = content.GetText();
            if (typeof text === "string" && text.replace(/\s/g, "")) {
              return text.length > 500 ? text.substring(0, 500) + "…" : text;
            }
          }
        } catch (_) {}
        return extractText(fallbackJson);
      }
      function findNumber(value, acceptedKeys) {
        var seen = [];
        function walk(item, depth) {
          if (!item || typeof item !== "object" || depth > 8 || seen.indexOf(item) !== -1) return null;
          seen.push(item);
          var keys = Object.keys(item);
          for (var i = 0; i < keys.length; i++) {
            if (acceptedKeys.indexOf(keys[i]) !== -1 && typeof item[keys[i]] === "number" && isFinite(item[keys[i]])) return item[keys[i]];
          }
          for (var j = 0; j < keys.length; j++) {
            var found = walk(item[keys[j]], depth + 1);
            if (found !== null) return found;
          }
          return null;
        }
        return walk(value, 0);
      }
      try {
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        var index = Asc.scope.bridgeSlideIndex;
        if (index === null || index === undefined) {
          index = presentation.GetCurSlideIndex ? presentation.GetCurSlideIndex() : 0;
        }
        if (index < 0 || index >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        var slide = slides[index];
        var drawings = slide.GetAllDrawings ? slide.GetAllDrawings() : [];
        var items = [];
        for (var i = 0; i < drawings.length; i++) {
          var drawing = drawings[i];
          var rawJson = null;
          try {
            rawJson = drawing.ToJSON ? drawing.ToJSON() : null;
            if (typeof rawJson === "string") {
              try { rawJson = JSON.parse(rawJson); } catch (_) {}
            }
          } catch (_) {}
          var safeJson = sanitizeJson(rawJson, 0, []);
          var jsonPreview = null;
          try {
            jsonPreview = safeJson === null ? null : JSON.stringify(safeJson);
            if (jsonPreview && jsonPreview.length > 3000) jsonPreview = jsonPreview.substring(0, 3000) + "…";
          } catch (_) {}
          items.push({
            index: i,
            classType: safeCall(drawing, "GetClassType", null),
            name: safeCall(drawing, "GetName", null),
            description: safeCall(drawing, "GetDescription", null),
            rotation: finiteOrNull(safeCall(drawing, "GetRotation", null)),
            x: findNumber(safeJson, ["offX", "posX", "x", "X"]),
            y: findNumber(safeJson, ["offY", "posY", "y", "Y"]),
            width: finiteOrNull(safeCall(drawing, "GetWidth", null)),
            height: finiteOrNull(safeCall(drawing, "GetHeight", null)),
            text: getDrawingText(drawing, safeJson),
            jsonPreview: jsonPreview
          });
        }
        return { ok: true, slideIndex: index, slideCount: slides.length, drawingCount: items.length, drawings: items };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      send(id, result || { ok: false, error: "ONLYOFFICE returned no result" });
    });
  }

  function activateSlide(id, params) {
    var slideIndex = Number(params.slideIndex);
    if (!isFinite(slideIndex) || slideIndex < 0 || Math.floor(slideIndex) !== slideIndex) {
      send(id, null, "Slide index must be a non-negative integer");
      return;
    }
    window.Asc.scope.bridgeActivateSlideIndex = slideIndex;
    window.Asc.plugin.callCommand(function () {
      try {
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        var index = Asc.scope.bridgeActivateSlideIndex;
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (index < 0 || index >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        return { ok: true, slideIndex: index, slideCount: slides.length };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (validation) {
      if (!validation || !validation.ok) {
        send(id, null, validation && validation.error ? validation.error : "Slide activation validation failed");
        return;
      }
      // The plugin method uses human slide numbers (1..N), while the MCP uses
      // zero-based indexes consistently with the Office API collection.
      window.Asc.plugin.executeMethod("GoToSlide", [slideIndex + 1], function () {
        window.Asc.plugin.callCommand(function () {
          try {
            var presentation = Api.GetPresentation();
            return {
              ok: true,
              requestedSlideIndex: Asc.scope.bridgeActivateSlideIndex,
              currentSlideIndex: presentation && presentation.GetCurSlideIndex ? presentation.GetCurSlideIndex() : null
            };
          } catch (error) {
            return { ok: false, error: String(error && error.message ? error.message : error) };
          }
        }, false, true, function (result) {
          if (result && result.ok) send(id, result);
          else send(id, null, result && result.error ? result.error : "Slide activation failed");
        });
      });
    });
  }

  function copyDrawing(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Copy refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeCopyDrawing = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      function findNumber(value, acceptedKeys) {
        var seen = [];
        function walk(item, depth) {
          if (!item || typeof item !== "object" || depth > 8 || seen.indexOf(item) !== -1) return null;
          seen.push(item);
          var keys = Object.keys(item);
          for (var i = 0; i < keys.length; i++) {
            if (acceptedKeys.indexOf(keys[i]) !== -1 && typeof item[keys[i]] === "number" && isFinite(item[keys[i]])) return item[keys[i]];
          }
          for (var j = 0; j < keys.length; j++) {
            var found = walk(item[keys[j]], depth + 1);
            if (found !== null) return found;
          }
          return null;
        }
        return walk(value, 0);
      }
      try {
        var p = Asc.scope.bridgeCopyDrawing;
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (p.sourceSlideIndex < 0 || p.sourceSlideIndex >= slides.length) {
          return { ok: false, error: "Source slide index out of range", slideCount: slides.length };
        }
        if (p.targetSlideIndex < 0 || p.targetSlideIndex >= slides.length) {
          return { ok: false, error: "Target slide index out of range", slideCount: slides.length };
        }
        var sourceDrawings = slides[p.sourceSlideIndex].GetAllDrawings ? slides[p.sourceSlideIndex].GetAllDrawings() : [];
        if (p.sourceDrawingIndex < 0 || p.sourceDrawingIndex >= sourceDrawings.length) {
          return { ok: false, error: "Source drawing index out of range", drawingCount: sourceDrawings.length };
        }
        var source = sourceDrawings[p.sourceDrawingIndex];
        var raw = source.ToJSON ? source.ToJSON() : null;
        if (typeof raw === "string") { try { raw = JSON.parse(raw); } catch (_) { raw = null; } }
        var actual = {
          x: findNumber(raw, ["offX", "posX", "x", "X"]),
          y: findNumber(raw, ["offY", "posY", "y", "Y"]),
          width: source.GetWidth ? source.GetWidth() : null,
          height: source.GetHeight ? source.GetHeight() : null
        };
        if (actual.x !== p.expectedX || actual.y !== p.expectedY || actual.width !== p.expectedWidth || actual.height !== p.expectedHeight) {
          return { ok: false, error: "Source drawing safety fingerprint changed", actual: actual };
        }
        if (typeof source.Copy !== "function") return { ok: false, error: "This drawing cannot be copied by ONLYOFFICE" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var copy = source.Copy();
        if (!copy) return { ok: false, error: "ONLYOFFICE did not create the drawing copy" };
        var mm = 36000;
        var x = typeof p.targetXMm === "number" ? p.targetXMm * mm : actual.x;
        var y = typeof p.targetYMm === "number" ? p.targetYMm * mm : actual.y;
        if (copy.SetPosition) copy.SetPosition(x, y);
        if (p.name && copy.SetName) copy.SetName(String(p.name));
        slides[p.targetSlideIndex].AddObject(copy);
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var targetDrawings = slides[p.targetSlideIndex].GetAllDrawings ? slides[p.targetSlideIndex].GetAllDrawings() : [];
        return {
          ok: true,
          sourceSlideIndex: p.sourceSlideIndex,
          sourceDrawingIndex: p.sourceDrawingIndex,
          targetSlideIndex: p.targetSlideIndex,
          drawingIndex: targetDrawings.length - 1,
          x: x,
          y: y,
          width: actual.width,
          height: actual.height,
          copiedClassType: copy.GetClassType ? copy.GetClassType() : null,
          copiedName: copy.GetName ? copy.GetName() : null
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) {
        bridgeHistory.push({
          type: "copy_drawing",
          slideIndex: result.targetSlideIndex,
          drawingIndex: result.drawingIndex,
          width: result.width,
          height: result.height
        });
        send(id, result);
      } else {
        send(id, null, result && result.error ? result.error : "Drawing copy failed");
      }
    });
  }

  function addTextbox(id, params) {
    var styled = {
      confirm: params.confirm,
      slideIndex: params.slideIndex,
      shapeType: "rect",
      xMm: params.xMm,
      yMm: params.yMm,
      widthMm: params.widthMm,
      heightMm: params.heightMm,
      fillColorHex: null,
      fillTransparency: 0,
      strokeColorHex: null,
      strokeWidthPt: 0,
      rotationDeg: 0,
      verticalAlign: params.verticalAlign || "top",
      paddingLeftMm: params.paddingLeftMm || 0,
      paddingTopMm: params.paddingTopMm || 0,
      paddingRightMm: params.paddingRightMm || 0,
      paddingBottomMm: params.paddingBottomMm || 0,
      paragraphs: [{
        text: String(params.text || ""),
        fontSizePt: Number(params.fontSizePt),
        fontColorHex: String(params.fontColorHex || "111111"),
        fontFamily: String(params.fontFamily || "Calibri"),
        bold: params.bold === true,
        italic: params.italic === true,
        align: params.align || "left",
        spacingBeforePt: 0,
        spacingAfterPt: 0,
        lineSpacing: 1
      }],
      name: "OpenCode text box"
    };
    addStyledShape(id, styled);
  }

  function addStyledShape(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeStyledShape = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      function color(hex) {
        return Api.RGB(
          parseInt(hex.substring(0, 2), 16),
          parseInt(hex.substring(2, 4), 16),
          parseInt(hex.substring(4, 6), 16)
        );
      }
      function makeFill(hex, transparency) {
        if (!hex) return Api.CreateNoFill();
        var result = Api.CreateSolidFill(color(hex));
        if (result.SetTransparent && typeof transparency === "number") result.SetTransparent(transparency);
        return result;
      }
      function applyParagraphs(shape, paragraphs) {
        var content = shape.GetDocContent ? shape.GetDocContent() : (shape.GetContent ? shape.GetContent() : null);
        if (!content || !content.RemoveAllElements) return false;
        content.RemoveAllElements();
        for (var i = 0; i < paragraphs.length; i++) {
          var spec = paragraphs[i];
          var paragraph = Api.CreateParagraph();
          if (paragraph.SetJc) paragraph.SetJc(spec.align || "left");
          if (spec.bulletChar && paragraph.SetBullet && Api.CreateBullet) paragraph.SetBullet(Api.CreateBullet(spec.bulletChar));
          if (paragraph.SetSpacingBefore) paragraph.SetSpacingBefore(Number(spec.spacingBeforePt || 0) * 20);
          if (paragraph.SetSpacingAfter) paragraph.SetSpacingAfter(Number(spec.spacingAfterPt || 0) * 20);
          if (paragraph.SetSpacingLine) paragraph.SetSpacingLine(Number(spec.lineSpacing || 1) * 240);
          var run = Api.CreateRun();
          run.SetFontSize(Number(spec.fontSizePt || 18) * 2);
          if (run.SetFontFamily) run.SetFontFamily(String(spec.fontFamily || "Calibri"));
          if (run.SetBold) run.SetBold(spec.bold === true);
          if (run.SetItalic) run.SetItalic(spec.italic === true);
          run.SetFill(makeFill(String(spec.fontColorHex || "111111"), 0));
          run.AddText(String(spec.text || ""));
          paragraph.AddElement(run);
          content.Push(paragraph);
        }
        return true;
      }
      try {
        var p = Asc.scope.bridgeStyledShape;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        var index = p.slideIndex;
        if (index === null || index === undefined) {
          index = presentation.GetCurSlideIndex ? presentation.GetCurSlideIndex() : 0;
        }
        if (index < 0 || index >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var mm = 36000;
        var fill = makeFill(p.fillColorHex, Number(p.fillTransparency || 0));
        var strokeFill = p.strokeColorHex ? makeFill(p.strokeColorHex, 0) : Api.CreateNoFill();
        var stroke = Api.CreateStroke(Number(p.strokeWidthPt || 0) * 12700, strokeFill);
        var shape = Api.CreateShape(String(p.shapeType || "rect"), p.widthMm * mm, p.heightMm * mm, fill, stroke);
        if (!shape) return { ok: false, error: "ONLYOFFICE could not create shape type: " + String(p.shapeType) };
        shape.SetPosition(p.xMm * mm, p.yMm * mm);
        if (shape.SetSize) shape.SetSize(p.widthMm * mm, p.heightMm * mm);
        if (shape.SetRotation && Number(p.rotationDeg || 0) !== 0) shape.SetRotation(Number(p.rotationDeg));
        if (shape.SetVerticalTextAlign) shape.SetVerticalTextAlign(p.verticalAlign || "top");
        if (shape.SetPaddings) shape.SetPaddings(
          Number(p.paddingLeftMm || 0) * mm,
          Number(p.paddingTopMm || 0) * mm,
          Number(p.paddingRightMm || 0) * mm,
          Number(p.paddingBottomMm || 0) * mm
        );
        if (shape.SetName) shape.SetName(String(p.name || "OpenCode styled shape"));
        var metadata = {
          bridge: "OpenCode",
          shapeType: p.shapeType || "rect",
          fillColorHex: p.fillColorHex || null,
          fillTransparency: Number(p.fillTransparency || 0),
          strokeColorHex: p.strokeColorHex || null,
          strokeWidthPt: Number(p.strokeWidthPt || 0),
          rotationDeg: Number(p.rotationDeg || 0),
          verticalAlign: p.verticalAlign || "top",
          paragraphs: p.paragraphs || []
        };
        if (shape.SetDescription) shape.SetDescription(JSON.stringify(metadata));
        applyParagraphs(shape, p.paragraphs || []);
        slides[index].AddObject(shape);
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var drawings = slides[index].GetAllDrawings ? slides[index].GetAllDrawings() : [];
        return {
          ok: true,
          slideIndex: index,
          drawingCount: drawings.length,
          drawingIndex: drawings.length - 1,
          width: p.widthMm * mm,
          height: p.heightMm * mm,
          addedName: String(p.name || "OpenCode styled shape"),
          style: metadata
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) {
        bridgeHistory.push({
            type: "add_styled_shape",
          slideIndex: result.slideIndex,
          drawingIndex: result.drawingIndex,
          width: result.width,
          height: result.height
        });
      }
      send(id, result || { ok: false, error: "ONLYOFFICE returned no result" });
    });
  }

  function nativeTableHelpers() {
    function color(hex) {
      return Api.RGB(
        parseInt(hex.substring(0, 2), 16),
        parseInt(hex.substring(2, 4), 16),
        parseInt(hex.substring(4, 6), 16)
      );
    }
    function fill(hex) {
      return Api.CreateSolidFill(color(hex));
    }
    function validateData(data) {
      if (!Array.isArray(data) || data.length === 0 || !Array.isArray(data[0]) || data[0].length === 0) {
        return { ok: false, error: "Table data must contain at least one row and one column" };
      }
      var columns = data[0].length;
      for (var i = 0; i < data.length; i++) {
        if (!Array.isArray(data[i]) || data[i].length !== columns) {
          return { ok: false, error: "Table data must be rectangular" };
        }
      }
      return { ok: true, rows: data.length, columns: columns };
    }
    function apply(table, p) {
      var dimensions = validateData(p.data);
      if (!dimensions.ok) return dimensions;
      var rows = dimensions.rows;
      var columns = dimensions.columns;
      if (p.columnWidthsMm && p.columnWidthsMm.length !== columns) {
        return { ok: false, error: "columnWidthsMm must contain exactly one width per column" };
      }
      if (p.rowHeightsMm && p.rowHeightsMm.length !== rows) {
        return { ok: false, error: "rowHeightsMm must contain exactly one height per row" };
      }
      var headerRows = Math.min(Number(p.headerRows || 0), rows);
      var highlights = {};
      var highlightRows = p.highlightRows || [];
      for (var h = 0; h < highlightRows.length; h++) highlights[Number(highlightRows[h])] = true;
      var borderFill = fill(String(p.borderColorHex || "D9DCE6"));
      var borderWidth = Number(p.borderWidthMm || 0);
      var paddingTwips = Math.round(Number(p.cellPaddingMm || 0) * 56.692913);
      if (p.columnWidthsMm && table.SetColumnWidth) {
        for (var columnIndex = 0; columnIndex < columns; columnIndex++) {
          table.SetColumnWidth(columnIndex, Number(p.columnWidthsMm[columnIndex]) * 36000);
        }
      }
      for (var rowIndex = 0; rowIndex < rows; rowIndex++) {
        var row = table.GetRow(rowIndex);
        if (!row) return { ok: false, error: "ONLYOFFICE could not access table row " + rowIndex };
        if (p.rowHeightsMm && row.SetHeight) row.SetHeight(Number(p.rowHeightsMm[rowIndex]) * 36000);
        for (var cellIndex = 0; cellIndex < columns; cellIndex++) {
          var cell = row.GetCell(cellIndex);
          if (!cell) return { ok: false, error: "ONLYOFFICE could not access table cell " + rowIndex + "," + cellIndex };
          var isHeader = rowIndex < headerRows;
          var isHighlight = !isHeader && highlights[rowIndex] === true;
          var cellFill = isHeader
            ? String(p.headerFillColorHex || "B56A10")
            : (isHighlight ? String(p.highlightFillColorHex || "F8EBCF") : String(p.bodyFillColorHex || "FFFFFF"));
          var fontColor = isHeader
            ? String(p.headerFontColorHex || "FFFFFF")
            : (isHighlight ? String(p.highlightFontColorHex || "B56A10") : String(p.bodyFontColorHex || "202433"));
          if (cell.SetShd) cell.SetShd(fill(cellFill));
          if (cell.SetVerticalAlign) cell.SetVerticalAlign("center");
          if (cell.SetCellMarginLeft) cell.SetCellMarginLeft(paddingTwips);
          if (cell.SetCellMarginRight) cell.SetCellMarginRight(paddingTwips);
          if (cell.SetCellMarginTop) cell.SetCellMarginTop(paddingTwips);
          if (cell.SetCellMarginBottom) cell.SetCellMarginBottom(paddingTwips);
          if (cell.SetCellBorderTop) cell.SetCellBorderTop("single", borderWidth, borderFill);
          if (cell.SetCellBorderBottom) cell.SetCellBorderBottom("single", borderWidth, borderFill);
          if (cell.SetCellBorderLeft) cell.SetCellBorderLeft("single", borderWidth, borderFill);
          if (cell.SetCellBorderRight) cell.SetCellBorderRight("single", borderWidth, borderFill);
          var content = cell.GetContent ? cell.GetContent() : null;
          if (!content || !content.RemoveAllElements || !content.Push) {
            return { ok: false, error: "ONLYOFFICE table cell content is not editable" };
          }
          content.RemoveAllElements();
          var paragraph = Api.CreateParagraph();
          var alignment = cellIndex === 0
            ? String(p.firstColumnAlign || "left")
            : String(p.otherColumnsAlign || "center");
          if (paragraph.SetJc) paragraph.SetJc(alignment);
          var run = Api.CreateRun();
          if (run.SetFontFamily) run.SetFontFamily(String(p.fontFamily || "Arial"));
          if (run.SetFontSize) run.SetFontSize(Number(isHeader ? p.headerFontSizePt : p.bodyFontSizePt) * 2);
          if (run.SetBold) run.SetBold(isHeader || isHighlight);
          if (run.SetFill) run.SetFill(fill(fontColor));
          run.AddText(String(p.data[rowIndex][cellIndex]));
          paragraph.AddElement(run);
          content.Push(paragraph);
        }
      }
      var metadata = {
        bridge: "OpenCode",
        objectType: "nativeTable",
        rows: rows,
        columns: columns,
        headerRows: headerRows,
        highlightRows: highlightRows,
        columnWidthsMm: p.columnWidthsMm || null,
        rowHeightsMm: p.rowHeightsMm || null,
        fontFamily: p.fontFamily || "Arial"
      };
      if (table.SetDescription) table.SetDescription(JSON.stringify(metadata));
      if (p.name && table.SetName) table.SetName(String(p.name));
      return { ok: true, rows: rows, columns: columns, metadata: metadata };
    }
    return { validateData: validateData, apply: apply };
  }

  function addNativeTable(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeNativeTable = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      function createHelpers() {
        function color(hex) {
          return Api.RGB(parseInt(hex.substring(0, 2), 16), parseInt(hex.substring(2, 4), 16), parseInt(hex.substring(4, 6), 16));
        }
        function fill(hex) {
          return Api.CreateSolidFill(color(hex));
        }
        function validateData(data) {
          if (!Array.isArray(data) || data.length === 0 || !Array.isArray(data[0]) || data[0].length === 0) {
            return { ok: false, error: "Table data must contain at least one row and one column" };
          }
          var columns = data[0].length;
          for (var i = 0; i < data.length; i++) {
            if (!Array.isArray(data[i]) || data[i].length !== columns) {
              return { ok: false, error: "Table data must be rectangular" };
            }
          }
          return { ok: true, rows: data.length, columns: columns };
        }
        function apply(table, p) {
          var dimensions = validateData(p.data);
          if (!dimensions.ok) return dimensions;
          var rows = dimensions.rows;
          var columns = dimensions.columns;
          if (p.columnWidthsMm && p.columnWidthsMm.length !== columns) {
            return { ok: false, error: "columnWidthsMm must contain exactly one width per column" };
          }
          if (p.rowHeightsMm && p.rowHeightsMm.length !== rows) {
            return { ok: false, error: "rowHeightsMm must contain exactly one height per row" };
          }
          var headerRows = Math.min(Number(p.headerRows || 0), rows);
          var highlights = {};
          var highlightRows = p.highlightRows || [];
          for (var h = 0; h < highlightRows.length; h++) highlights[Number(highlightRows[h])] = true;
          var borderFill = fill(String(p.borderColorHex || "D9DCE6"));
          var borderWidth = Number(p.borderWidthMm || 0);
          var paddingTwips = Math.round(Number(p.cellPaddingMm || 0) * 56.692913);
          if (p.columnWidthsMm && table.SetColumnWidth) {
            for (var columnIndex = 0; columnIndex < columns; columnIndex++) {
              table.SetColumnWidth(columnIndex, Number(p.columnWidthsMm[columnIndex]) * 36000);
            }
          }
          for (var rowIndex = 0; rowIndex < rows; rowIndex++) {
            var row = table.GetRow(rowIndex);
            if (!row) return { ok: false, error: "ONLYOFFICE could not access table row " + rowIndex };
            if (p.rowHeightsMm && row.SetHeight) row.SetHeight(Number(p.rowHeightsMm[rowIndex]) * 36000);
            for (var cellIndex = 0; cellIndex < columns; cellIndex++) {
              var cell = row.GetCell(cellIndex);
              if (!cell) return { ok: false, error: "ONLYOFFICE could not access table cell " + rowIndex + "," + cellIndex };
              var isHeader = rowIndex < headerRows;
              var isHighlight = !isHeader && highlights[rowIndex] === true;
              var cellFill = isHeader ? String(p.headerFillColorHex || "B56A10") : (isHighlight ? String(p.highlightFillColorHex || "F8EBCF") : String(p.bodyFillColorHex || "FFFFFF"));
              var fontColor = isHeader ? String(p.headerFontColorHex || "FFFFFF") : (isHighlight ? String(p.highlightFontColorHex || "B56A10") : String(p.bodyFontColorHex || "202433"));
              if (cell.SetShd) cell.SetShd(fill(cellFill));
              if (cell.SetVerticalAlign) cell.SetVerticalAlign("center");
              if (cell.SetCellMarginLeft) cell.SetCellMarginLeft(paddingTwips);
              if (cell.SetCellMarginRight) cell.SetCellMarginRight(paddingTwips);
              if (cell.SetCellMarginTop) cell.SetCellMarginTop(paddingTwips);
              if (cell.SetCellMarginBottom) cell.SetCellMarginBottom(paddingTwips);
              if (cell.SetCellBorderTop) cell.SetCellBorderTop("single", borderWidth, borderFill);
              if (cell.SetCellBorderBottom) cell.SetCellBorderBottom("single", borderWidth, borderFill);
              if (cell.SetCellBorderLeft) cell.SetCellBorderLeft("single", borderWidth, borderFill);
              if (cell.SetCellBorderRight) cell.SetCellBorderRight("single", borderWidth, borderFill);
              var content = cell.GetContent ? cell.GetContent() : null;
              if (!content || !content.RemoveAllElements || !content.Push) return { ok: false, error: "ONLYOFFICE table cell content is not editable" };
              content.RemoveAllElements();
              var paragraph = Api.CreateParagraph();
              var alignment = cellIndex === 0 ? String(p.firstColumnAlign || "left") : String(p.otherColumnsAlign || "center");
              if (paragraph.SetJc) paragraph.SetJc(alignment);
              var run = Api.CreateRun();
              if (run.SetFontFamily) run.SetFontFamily(String(p.fontFamily || "Arial"));
              if (run.SetFontSize) run.SetFontSize(Number(isHeader ? p.headerFontSizePt : p.bodyFontSizePt) * 2);
              if (run.SetBold) run.SetBold(isHeader || isHighlight);
              if (run.SetFill) run.SetFill(fill(fontColor));
              run.AddText(String(p.data[rowIndex][cellIndex]));
              paragraph.AddElement(run);
              content.Push(paragraph);
            }
          }
          var metadata = { bridge: "OpenCode", objectType: "nativeTable", rows: rows, columns: columns, headerRows: headerRows, highlightRows: highlightRows, columnWidthsMm: p.columnWidthsMm || null, rowHeightsMm: p.rowHeightsMm || null, fontFamily: p.fontFamily || "Arial" };
          if (table.SetDescription) table.SetDescription(JSON.stringify(metadata));
          if (p.name && table.SetName) table.SetName(String(p.name));
          return { ok: true, rows: rows, columns: columns, metadata: metadata };
        }
        return { validateData: validateData, apply: apply };
      }
      try {
        var p = Asc.scope.bridgeNativeTable;
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        var helpers = createHelpers();
        var dimensions = helpers.validateData(p.data);
        if (!dimensions.ok) return dimensions;
        if (!Api.CreateTable) return { ok: false, error: "Native table creation is unavailable in this editor version" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var table = Api.CreateTable(dimensions.rows, dimensions.columns);
        if (!table) return { ok: false, error: "ONLYOFFICE did not create the native table" };
        var mm = 36000;
        table.SetPosition(Number(p.xMm) * mm, Number(p.yMm) * mm);
        if (table.SetSize) table.SetSize(Number(p.widthMm) * mm, Number(p.heightMm) * mm);
        var applied = helpers.apply(table, p);
        if (!applied.ok) return applied;
        slides[p.slideIndex].AddObject(table);
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var drawings = slides[p.slideIndex].GetAllDrawings ? slides[p.slideIndex].GetAllDrawings() : [];
        return {
          ok: true,
          slideIndex: p.slideIndex,
          drawingIndex: drawings.length - 1,
          drawingCount: drawings.length,
          x: Number(p.xMm) * mm,
          y: Number(p.yMm) * mm,
          width: Number(p.widthMm) * mm,
          height: Number(p.heightMm) * mm,
          rows: applied.rows,
          columns: applied.columns,
          metadata: applied.metadata
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) {
        bridgeHistory.push({
          type: "add_native_table",
          slideIndex: result.slideIndex,
          drawingIndex: result.drawingIndex,
          width: result.width,
          height: result.height
        });
        send(id, result);
      } else {
        send(id, null, result && result.error ? result.error : "Native table creation failed");
      }
    });
  }

  function updateNativeTable(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeUpdateNativeTable = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      function createHelpers() {
        function color(hex) {
          return Api.RGB(parseInt(hex.substring(0, 2), 16), parseInt(hex.substring(2, 4), 16), parseInt(hex.substring(4, 6), 16));
        }
        function fill(hex) {
          return Api.CreateSolidFill(color(hex));
        }
        function validateData(data) {
          if (!Array.isArray(data) || data.length === 0 || !Array.isArray(data[0]) || data[0].length === 0) {
            return { ok: false, error: "Table data must contain at least one row and one column" };
          }
          var columns = data[0].length;
          for (var i = 0; i < data.length; i++) {
            if (!Array.isArray(data[i]) || data[i].length !== columns) return { ok: false, error: "Table data must be rectangular" };
          }
          return { ok: true, rows: data.length, columns: columns };
        }
        function apply(table, p) {
          var dimensions = validateData(p.data);
          if (!dimensions.ok) return dimensions;
          var rows = dimensions.rows;
          var columns = dimensions.columns;
          if (p.columnWidthsMm && p.columnWidthsMm.length !== columns) return { ok: false, error: "columnWidthsMm must contain exactly one width per column" };
          if (p.rowHeightsMm && p.rowHeightsMm.length !== rows) return { ok: false, error: "rowHeightsMm must contain exactly one height per row" };
          var headerRows = Math.min(Number(p.headerRows || 0), rows);
          var highlights = {};
          var highlightRows = p.highlightRows || [];
          for (var h = 0; h < highlightRows.length; h++) highlights[Number(highlightRows[h])] = true;
          var borderFill = fill(String(p.borderColorHex || "D9DCE6"));
          var borderWidth = Number(p.borderWidthMm || 0);
          var paddingTwips = Math.round(Number(p.cellPaddingMm || 0) * 56.692913);
          if (p.columnWidthsMm && table.SetColumnWidth) {
            for (var columnIndex = 0; columnIndex < columns; columnIndex++) table.SetColumnWidth(columnIndex, Number(p.columnWidthsMm[columnIndex]) * 36000);
          }
          for (var rowIndex = 0; rowIndex < rows; rowIndex++) {
            var row = table.GetRow(rowIndex);
            if (!row) return { ok: false, error: "ONLYOFFICE could not access table row " + rowIndex };
            if (p.rowHeightsMm && row.SetHeight) row.SetHeight(Number(p.rowHeightsMm[rowIndex]) * 36000);
            for (var cellIndex = 0; cellIndex < columns; cellIndex++) {
              var cell = row.GetCell(cellIndex);
              if (!cell) return { ok: false, error: "ONLYOFFICE could not access table cell " + rowIndex + "," + cellIndex };
              var isHeader = rowIndex < headerRows;
              var isHighlight = !isHeader && highlights[rowIndex] === true;
              var cellFill = isHeader ? String(p.headerFillColorHex || "B56A10") : (isHighlight ? String(p.highlightFillColorHex || "F8EBCF") : String(p.bodyFillColorHex || "FFFFFF"));
              var fontColor = isHeader ? String(p.headerFontColorHex || "FFFFFF") : (isHighlight ? String(p.highlightFontColorHex || "B56A10") : String(p.bodyFontColorHex || "202433"));
              if (cell.SetShd) cell.SetShd(fill(cellFill));
              if (cell.SetVerticalAlign) cell.SetVerticalAlign("center");
              if (cell.SetCellMarginLeft) cell.SetCellMarginLeft(paddingTwips);
              if (cell.SetCellMarginRight) cell.SetCellMarginRight(paddingTwips);
              if (cell.SetCellMarginTop) cell.SetCellMarginTop(paddingTwips);
              if (cell.SetCellMarginBottom) cell.SetCellMarginBottom(paddingTwips);
              if (cell.SetCellBorderTop) cell.SetCellBorderTop("single", borderWidth, borderFill);
              if (cell.SetCellBorderBottom) cell.SetCellBorderBottom("single", borderWidth, borderFill);
              if (cell.SetCellBorderLeft) cell.SetCellBorderLeft("single", borderWidth, borderFill);
              if (cell.SetCellBorderRight) cell.SetCellBorderRight("single", borderWidth, borderFill);
              var content = cell.GetContent ? cell.GetContent() : null;
              if (!content || !content.RemoveAllElements || !content.Push) return { ok: false, error: "ONLYOFFICE table cell content is not editable" };
              content.RemoveAllElements();
              var paragraph = Api.CreateParagraph();
              var alignment = cellIndex === 0 ? String(p.firstColumnAlign || "left") : String(p.otherColumnsAlign || "center");
              if (paragraph.SetJc) paragraph.SetJc(alignment);
              var run = Api.CreateRun();
              if (run.SetFontFamily) run.SetFontFamily(String(p.fontFamily || "Arial"));
              if (run.SetFontSize) run.SetFontSize(Number(isHeader ? p.headerFontSizePt : p.bodyFontSizePt) * 2);
              if (run.SetBold) run.SetBold(isHeader || isHighlight);
              if (run.SetFill) run.SetFill(fill(fontColor));
              run.AddText(String(p.data[rowIndex][cellIndex]));
              paragraph.AddElement(run);
              content.Push(paragraph);
            }
          }
          var metadata = { bridge: "OpenCode", objectType: "nativeTable", rows: rows, columns: columns, headerRows: headerRows, highlightRows: highlightRows, columnWidthsMm: p.columnWidthsMm || null, rowHeightsMm: p.rowHeightsMm || null, fontFamily: p.fontFamily || "Arial" };
          if (table.SetDescription) table.SetDescription(JSON.stringify(metadata));
          if (p.name && table.SetName) table.SetName(String(p.name));
          return { ok: true, rows: rows, columns: columns, metadata: metadata };
        }
        return { validateData: validateData, apply: apply };
      }
      function findNumber(value, acceptedKeys) {
        var seen = [];
        function walk(item, depth) {
          if (!item || typeof item !== "object" || depth > 8 || seen.indexOf(item) !== -1) return null;
          seen.push(item);
          var keys = Object.keys(item);
          for (var i = 0; i < keys.length; i++) {
            if (acceptedKeys.indexOf(keys[i]) !== -1 && typeof item[keys[i]] === "number" && isFinite(item[keys[i]])) return item[keys[i]];
          }
          for (var j = 0; j < keys.length; j++) {
            var found = walk(item[keys[j]], depth + 1);
            if (found !== null) return found;
          }
          return null;
        }
        return walk(value, 0);
      }
      try {
        var p = Asc.scope.bridgeUpdateNativeTable;
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        var drawings = slides[p.slideIndex].GetAllDrawings ? slides[p.slideIndex].GetAllDrawings() : [];
        if (p.drawingIndex < 0 || p.drawingIndex >= drawings.length) {
          return { ok: false, error: "Drawing index out of range", drawingCount: drawings.length };
        }
        var table = drawings[p.drawingIndex];
        if (!table || !table.GetRow) return { ok: false, error: "The selected drawing is not an editable native table" };
        var raw = table.ToJSON ? table.ToJSON() : null;
        if (typeof raw === "string") { try { raw = JSON.parse(raw); } catch (_) { raw = null; } }
        var actual = {
          x: findNumber(raw, ["offX", "posX", "x", "X"]),
          y: findNumber(raw, ["offY", "posY", "y", "Y"]),
          width: table.GetWidth ? table.GetWidth() : null,
          height: table.GetHeight ? table.GetHeight() : null
        };
        if (actual.x !== p.expectedX || actual.y !== p.expectedY || actual.width !== p.expectedWidth || actual.height !== p.expectedHeight) {
          return { ok: false, error: "Table safety fingerprint changed", actual: actual };
        }
        var helpers = createHelpers();
        var dimensions = helpers.validateData(p.data);
        if (!dimensions.ok) return dimensions;
        var existingRows = 0;
        while (table.GetRow(existingRows)) existingRows++;
        var existingColumns = existingRows > 0 && table.GetRow(0).GetCellsCount
          ? table.GetRow(0).GetCellsCount()
          : dimensions.columns;
        if (existingRows !== dimensions.rows || existingColumns !== dimensions.columns) {
          return {
            ok: false,
            error: "Native table dimensions cannot be changed safely; create a replacement table instead",
            existingRows: existingRows,
            existingColumns: existingColumns
          };
        }
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var mm = 36000;
        var x = typeof p.xMm === "number" ? p.xMm * mm : actual.x;
        var y = typeof p.yMm === "number" ? p.yMm * mm : actual.y;
        var width = typeof p.widthMm === "number" ? p.widthMm * mm : actual.width;
        var height = typeof p.heightMm === "number" ? p.heightMm * mm : actual.height;
        if (table.SetPosition) table.SetPosition(x, y);
        if (table.SetSize) table.SetSize(width, height);
        var applied = helpers.apply(table, p);
        if (!applied.ok) return applied;
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return {
          ok: true,
          slideIndex: p.slideIndex,
          drawingIndex: p.drawingIndex,
          x: x,
          y: y,
          width: width,
          height: height,
          rows: applied.rows,
          columns: applied.columns,
          metadata: applied.metadata
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Native table update failed");
    });
  }

  function updateDrawing(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeUpdateDrawing = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      function findNumber(value, acceptedKeys) {
        var seen = [];
        function walk(item, depth) {
          if (!item || typeof item !== "object" || depth > 8 || seen.indexOf(item) !== -1) return null;
          seen.push(item);
          var keys = Object.keys(item);
          for (var i = 0; i < keys.length; i++) {
            if (acceptedKeys.indexOf(keys[i]) !== -1 && typeof item[keys[i]] === "number" && isFinite(item[keys[i]])) return item[keys[i]];
          }
          for (var j = 0; j < keys.length; j++) {
            var found = walk(item[keys[j]], depth + 1);
            if (found !== null) return found;
          }
          return null;
        }
        return walk(value, 0);
      }
      function color(hex) {
        return Api.RGB(parseInt(hex.substring(0, 2), 16), parseInt(hex.substring(2, 4), 16), parseInt(hex.substring(4, 6), 16));
      }
      function makeFill(hex, transparency) {
        if (!hex) return Api.CreateNoFill();
        var result = Api.CreateSolidFill(color(hex));
        if (result.SetTransparent && typeof transparency === "number") result.SetTransparent(transparency);
        return result;
      }
      function applyParagraphs(drawing, paragraphs) {
        var content = drawing.GetDocContent ? drawing.GetDocContent() : (drawing.GetContent ? drawing.GetContent() : null);
        if (!content || !content.RemoveAllElements) return false;
        content.RemoveAllElements();
        for (var i = 0; i < paragraphs.length; i++) {
          var spec = paragraphs[i];
          var paragraph = Api.CreateParagraph();
          if (paragraph.SetJc) paragraph.SetJc(spec.align || "left");
          if (spec.bulletChar && paragraph.SetBullet && Api.CreateBullet) paragraph.SetBullet(Api.CreateBullet(spec.bulletChar));
          if (paragraph.SetSpacingBefore) paragraph.SetSpacingBefore(Number(spec.spacingBeforePt || 0) * 20);
          if (paragraph.SetSpacingAfter) paragraph.SetSpacingAfter(Number(spec.spacingAfterPt || 0) * 20);
          if (paragraph.SetSpacingLine) paragraph.SetSpacingLine(Number(spec.lineSpacing || 1) * 240);
          var run = Api.CreateRun();
          run.SetFontSize(Number(spec.fontSizePt || 18) * 2);
          if (run.SetFontFamily) run.SetFontFamily(String(spec.fontFamily || "Calibri"));
          if (run.SetBold) run.SetBold(spec.bold === true);
          if (run.SetItalic) run.SetItalic(spec.italic === true);
          run.SetFill(makeFill(String(spec.fontColorHex || "111111"), 0));
          run.AddText(String(spec.text || ""));
          paragraph.AddElement(run);
          content.Push(paragraph);
        }
        return true;
      }
      try {
        var p = Asc.scope.bridgeUpdateDrawing;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        var drawings = slides[p.slideIndex].GetAllDrawings ? slides[p.slideIndex].GetAllDrawings() : [];
        if (p.drawingIndex < 0 || p.drawingIndex >= drawings.length) return { ok: false, error: "Drawing index out of range", drawingCount: drawings.length };
        var drawing = drawings[p.drawingIndex];
        var raw = drawing.ToJSON ? drawing.ToJSON() : null;
        if (typeof raw === "string") { try { raw = JSON.parse(raw); } catch (_) { raw = null; } }
        var actual = {
          x: findNumber(raw, ["offX", "posX", "x", "X"]),
          y: findNumber(raw, ["offY", "posY", "y", "Y"]),
          width: drawing.GetWidth ? drawing.GetWidth() : null,
          height: drawing.GetHeight ? drawing.GetHeight() : null
        };
        if (actual.x !== p.expectedX || actual.y !== p.expectedY || actual.width !== p.expectedWidth || actual.height !== p.expectedHeight) {
          return { ok: false, error: "Drawing safety fingerprint changed", actual: actual };
        }
        var mm = 36000;
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var x = typeof p.xMm === "number" ? p.xMm * mm : actual.x;
        var y = typeof p.yMm === "number" ? p.yMm * mm : actual.y;
        var width = typeof p.widthMm === "number" ? p.widthMm * mm : actual.width;
        var height = typeof p.heightMm === "number" ? p.heightMm * mm : actual.height;
        if (drawing.SetPosition) drawing.SetPosition(x, y);
        if (drawing.SetSize) drawing.SetSize(width, height);
        if (typeof p.fillColorHex !== "undefined" && drawing.SetFill) drawing.SetFill(makeFill(p.fillColorHex, Number(p.fillTransparency || 0)));
        if (typeof p.strokeColorHex !== "undefined" && drawing.SetLine) {
          drawing.SetLine(Api.CreateStroke(Number(p.strokeWidthPt || 0) * 12700, p.strokeColorHex ? makeFill(p.strokeColorHex, 0) : Api.CreateNoFill()));
        }
        if (typeof p.rotationDeg === "number" && drawing.SetRotation) drawing.SetRotation(p.rotationDeg);
        if (p.verticalAlign && drawing.SetVerticalTextAlign) drawing.SetVerticalTextAlign(p.verticalAlign);
        if (drawing.SetPaddings && (
          typeof p.paddingLeftMm === "number" || typeof p.paddingTopMm === "number" ||
          typeof p.paddingRightMm === "number" || typeof p.paddingBottomMm === "number"
        )) {
          drawing.SetPaddings(
            Number(p.paddingLeftMm || 0) * mm, Number(p.paddingTopMm || 0) * mm,
            Number(p.paddingRightMm || 0) * mm, Number(p.paddingBottomMm || 0) * mm
          );
        }
        if (p.name && drawing.SetName) drawing.SetName(p.name);
        if (p.paragraphs) applyParagraphs(drawing, p.paragraphs);
        var metadata = {
          bridge: "OpenCode",
          fillColorHex: typeof p.fillColorHex === "undefined" ? null : p.fillColorHex,
          fillTransparency: typeof p.fillTransparency === "number" ? p.fillTransparency : null,
          strokeColorHex: typeof p.strokeColorHex === "undefined" ? null : p.strokeColorHex,
          strokeWidthPt: typeof p.strokeWidthPt === "number" ? p.strokeWidthPt : null,
          rotationDeg: typeof p.rotationDeg === "number" ? p.rotationDeg : null,
          verticalAlign: p.verticalAlign || null,
          paragraphs: p.paragraphs || null
        };
        if (drawing.SetDescription) drawing.SetDescription(JSON.stringify(metadata));
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return { ok: true, slideIndex: p.slideIndex, drawingIndex: p.drawingIndex, x: x, y: y, width: width, height: height, style: metadata };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Drawing update failed");
    });
  }

  function setSlideBackground(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeSlideBackground = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      try {
        var p = Asc.scope.bridgeSlideBackground;
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        if (p.colorHex === null) {
          if (!slides[p.slideIndex].ClearBackground) return { ok: false, error: "Clearing slide background is unavailable" };
          slides[p.slideIndex].ClearBackground();
        } else {
          var fill = Api.CreateSolidFill(Api.RGB(
            parseInt(p.colorHex.substring(0, 2), 16),
            parseInt(p.colorHex.substring(2, 4), 16),
            parseInt(p.colorHex.substring(4, 6), 16)
          ));
          if (fill.SetTransparent) fill.SetTransparent(Number(p.transparency || 0));
          slides[p.slideIndex].SetBackground(fill);
        }
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return { ok: true, slideIndex: p.slideIndex, colorHex: p.colorHex, transparency: Number(p.transparency || 0) };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Setting slide background failed");
    });
  }

  function addSlideNotes(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeSlideNotes = JSON.parse(JSON.stringify(params));
    window.Asc.plugin.callCommand(function () {
      try {
        var p = Asc.scope.bridgeSlideNotes;
        var presentation = Api.GetPresentation();
        var slides = presentation && presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        if (!slides[p.slideIndex].AddNotesText) return { ok: false, error: "Slide notes are unavailable in this editor version" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var added = slides[p.slideIndex].AddNotesText(String(p.text));
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return { ok: added !== false, slideIndex: p.slideIndex, charactersAdded: String(p.text).length };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Adding slide notes failed");
    });
  }

  function replaceShapeText(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeReplaceText = {
      slideIndex: Number(params.slideIndex),
      drawingIndex: Number(params.drawingIndex),
      text: String(params.text || "")
    };
    window.Asc.plugin.callCommand(function () {
      try {
        var p = Asc.scope.bridgeReplaceText;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        var drawings = slides[p.slideIndex].GetAllDrawings ? slides[p.slideIndex].GetAllDrawings() : [];
        if (p.drawingIndex < 0 || p.drawingIndex >= drawings.length) {
          return { ok: false, error: "Drawing index out of range", drawingCount: drawings.length };
        }
        var drawing = drawings[p.drawingIndex];
        var content = drawing.GetContent ? drawing.GetContent() : (drawing.GetDocContent ? drawing.GetDocContent() : null);
        if (!content || !content.GetElement) return { ok: false, error: "The selected drawing has no editable text content" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var textRange = drawing.GetTextRange
          ? drawing.GetTextRange()
          : (content.GetTextRange ? content.GetTextRange() : null);
        var currentText = textRange && textRange.GetText ? String(textRange.GetText() || "") : "";
        if (textRange && typeof textRange.Replace === "function" && currentText) {
          textRange.Replace(currentText, p.text, true, false);
          var replacedText = textRange.GetText ? String(textRange.GetText() || "") : p.text;
          if (replacedText.indexOf(p.text) !== -1) {
            var rangeEditorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
            if (rangeEditorApi && rangeEditorApi.SetDocumentModified) rangeEditorApi.SetDocumentModified(true);
            return {
              ok: true,
              slideIndex: p.slideIndex,
              drawingIndex: p.drawingIndex,
              text: p.text,
              formattingPreservedBy: "ApiTextRange.Replace"
            };
          }
          return { ok: false, error: "Text range replacement failed; no formatting-destructive fallback was applied" };
        }
        var paragraph = content.GetElement(0);
        if (!paragraph || !paragraph.GetElement || !paragraph.GetElementsCount) {
          return { ok: false, error: "The selected drawing has no inspectable text run" };
        }
        var run = null;
        var runIndex = -1;
        for (var itemIndex = 0; itemIndex < paragraph.GetElementsCount(); itemIndex++) {
          var item = paragraph.GetElement(itemIndex);
          if (item && typeof item.SetText === "function") {
            run = item;
            runIndex = itemIndex;
            break;
          }
        }
        if (!run && paragraph.GetLastRunWithText) {
          run = paragraph.GetLastRunWithText();
        }
        if (!run || typeof run.SetText !== "function") {
          return { ok: false, error: "No editable text run was found; replacement was cancelled to preserve formatting" };
        }
        // ApiRun.SetText preserves the run properties. ApiParagraph.SetText does not.
        run.SetText(p.text);
        for (var clearIndex = 0; clearIndex < paragraph.GetElementsCount(); clearIndex++) {
          if (clearIndex === runIndex) continue;
          var extra = paragraph.GetElement(clearIndex);
          if (extra && typeof extra.SetText === "function") extra.SetText("");
        }
        if (content.GetElementsCount && content.RemoveElement) {
          for (var elementIndex = content.GetElementsCount() - 1; elementIndex > 0; elementIndex--) {
            content.RemoveElement(elementIndex);
          }
        }
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return {
          ok: true,
          slideIndex: p.slideIndex,
          drawingIndex: p.drawingIndex,
          text: p.text
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Text replacement failed");
    });
  }

  function duplicateSlide(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeDuplicateSlide = {
      sourceSlideIndex: Number(params.sourceSlideIndex),
      insertAtIndex: Number(params.insertAtIndex)
    };
    window.Asc.plugin.callCommand(function () {
      try {
        var p = Asc.scope.bridgeDuplicateSlide;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (p.sourceSlideIndex < 0 || p.sourceSlideIndex >= slides.length) {
          return { ok: false, error: "Source slide index out of range", slideCount: slides.length };
        }
        if (p.insertAtIndex < 0 || p.insertAtIndex > slides.length) {
          return { ok: false, error: "Insertion index out of range", slideCount: slides.length };
        }
        var source = slides[p.sourceSlideIndex];
        if (!source || typeof source.Duplicate !== "function") {
          return { ok: false, error: "Slide duplication is unavailable in this editor version" };
        }
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var duplicate = source.Duplicate(p.insertAtIndex);
        if (!duplicate) return { ok: false, error: "ONLYOFFICE did not create the duplicate slide" };
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var updatedSlides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        var actualIndex = duplicate.GetSlideIndex ? duplicate.GetSlideIndex() : p.insertAtIndex;
        return {
          ok: true,
          sourceSlideIndex: p.sourceSlideIndex,
          requestedInsertAtIndex: p.insertAtIndex,
          insertedSlideIndex: actualIndex,
          slideCount: updatedSlides.length
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Slide duplication failed");
    });
  }

  function deleteSlide(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Deletion refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeDeleteSlideIndex = Number(params.slideIndex);
    window.Asc.plugin.callCommand(function () {
      try {
        var index = Asc.scope.bridgeDeleteSlideIndex;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (index < 0 || index >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        if (!presentation.RemoveSlide && !presentation.RemoveSlides) return { ok: false, error: "Slide removal is unavailable in this editor version" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var removed = presentation.RemoveSlide
          ? presentation.RemoveSlide(index)
          : presentation.RemoveSlides(index, 1);
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var remaining = presentation.GetAllSlides ? presentation.GetAllSlides().length : null;
        return {
          ok: removed !== false,
          deletedSlideIndex: index,
          slideCount: remaining
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Slide deletion failed");
    });
  }

  function deleteDrawing(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Deletion refused: confirm must be true");
      return;
    }
    window.Asc.scope.bridgeDeleteDrawing = {
      slideIndex: Number(params.slideIndex),
      drawingIndex: Number(params.drawingIndex),
      expectedX: Number(params.expectedX),
      expectedY: Number(params.expectedY),
      expectedWidth: Number(params.expectedWidth),
      expectedHeight: Number(params.expectedHeight)
    };
    window.Asc.plugin.callCommand(function () {
      function findNumber(value, acceptedKeys) {
        var seen = [];
        function walk(item, depth) {
          if (!item || typeof item !== "object" || depth > 8 || seen.indexOf(item) !== -1) return null;
          seen.push(item);
          var keys = Object.keys(item);
          for (var i = 0; i < keys.length; i++) {
            if (acceptedKeys.indexOf(keys[i]) !== -1 && typeof item[keys[i]] === "number" && isFinite(item[keys[i]])) return item[keys[i]];
          }
          for (var j = 0; j < keys.length; j++) {
            var found = walk(item[keys[j]], depth + 1);
            if (found !== null) return found;
          }
          return null;
        }
        return walk(value, 0);
      }
      try {
        var p = Asc.scope.bridgeDeleteDrawing;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (p.slideIndex < 0 || p.slideIndex >= slides.length) {
          return { ok: false, error: "Slide index out of range", slideCount: slides.length };
        }
        var slide = slides[p.slideIndex];
        var drawings = slide.GetAllDrawings ? slide.GetAllDrawings() : [];
        if (p.drawingIndex < 0 || p.drawingIndex >= drawings.length) {
          return { ok: false, error: "Drawing index out of range", drawingCount: drawings.length };
        }
        var drawing = drawings[p.drawingIndex];
        var rawJson = drawing.ToJSON ? drawing.ToJSON() : null;
        if (typeof rawJson === "string") {
          try { rawJson = JSON.parse(rawJson); } catch (_) { rawJson = null; }
        }
        var actual = {
          x: findNumber(rawJson, ["offX", "posX", "x", "X"]),
          y: findNumber(rawJson, ["offY", "posY", "y", "Y"]),
          width: drawing.GetWidth ? drawing.GetWidth() : null,
          height: drawing.GetHeight ? drawing.GetHeight() : null
        };
        var mismatch = [];
        if (actual.x !== p.expectedX) mismatch.push("x");
        if (actual.y !== p.expectedY) mismatch.push("y");
        if (actual.width !== p.expectedWidth) mismatch.push("width");
        if (actual.height !== p.expectedHeight) mismatch.push("height");
        if (mismatch.length) {
          return { ok: false, error: "Drawing safety check failed: " + mismatch.join(", "), actual: actual };
        }
        if (!drawing.Delete) return { ok: false, error: "The target drawing cannot be deleted" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var deleted = drawing.Delete();
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var remaining = slide.GetAllDrawings ? slide.GetAllDrawings().length : null;
        return {
          ok: deleted !== false,
          slideIndex: p.slideIndex,
          deletedDrawingIndex: p.drawingIndex,
          drawingCount: remaining
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Drawing deletion failed");
    });
  }

  function undo(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Undo refused: confirm must be true");
      return;
    }
    if (bridgeHistory.length === 0) {
      send(id, null, "No bridge edit is available to roll back");
      return;
    }
    var entry = bridgeHistory[bridgeHistory.length - 1];
    window.Asc.scope.bridgeRollback = entry;
    window.Asc.plugin.callCommand(function () {
      try {
        var rollback = Asc.scope.bridgeRollback;
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        var slides = presentation.GetAllSlides ? presentation.GetAllSlides() : [];
        if (rollback.slideIndex < 0 || rollback.slideIndex >= slides.length) {
          return { ok: false, error: "Rollback slide no longer exists" };
        }
        var slide = slides[rollback.slideIndex];
        var drawings = slide.GetAllDrawings ? slide.GetAllDrawings() : [];
        if (rollback.drawingIndex < 0 || rollback.drawingIndex >= drawings.length) {
          return { ok: false, error: "Rollback object no longer exists" };
        }
        var drawing = drawings[rollback.drawingIndex];
        var width = drawing.GetWidth ? drawing.GetWidth() : null;
        var height = drawing.GetHeight ? drawing.GetHeight() : null;
        if (width !== rollback.width || height !== rollback.height) {
          return { ok: false, error: "Rollback safety check failed: the target object changed" };
        }
        if (!drawing.Delete) return { ok: false, error: "The target object cannot be deleted" };
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        var deleted = drawing.Delete();
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        var remaining = slide.GetAllDrawings ? slide.GetAllDrawings().length : null;
        return {
          ok: deleted !== false,
          slideIndex: rollback.slideIndex,
          deletedDrawingIndex: rollback.drawingIndex,
          drawingCount: remaining
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) bridgeHistory.pop();
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Rollback failed");
    });
  }

  function savePresentation(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Save refused: confirm must be true");
      return;
    }
    window.Asc.plugin.callCommand(function () {
      try {
        if (typeof Api === "undefined" || typeof Api.Save !== "function") {
          return { ok: false, error: "Api.Save is not available in this presentation editor" };
        }
        Api.Save();
        return { ok: true, saveRequested: true };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Save failed");
    });
  }

  function disableAllTextAutofit(id, params) {
    if (params.confirm !== true) {
      send(id, null, "Mutation refused: confirm must be true");
      return;
    }
    window.Asc.plugin.callCommand(function () {
      try {
        var presentation = Api.GetPresentation();
        if (!presentation) return { ok: false, error: "No presentation is open" };
        if (!presentation.GetAllShapes) {
          return { ok: false, error: "Presentation-wide shape inspection is unavailable in this editor version" };
        }
        if (typeof AscFormat === "undefined" || typeof AscFormat.text_fit_No !== "number") {
          return { ok: false, error: "The ONLYOFFICE no-autofit constant is unavailable" };
        }
        var shapes = presentation.GetAllShapes();
        var changed = 0;
        var alreadyDisabled = 0;
        var unsupported = 0;
        if (presentation.CreateNewHistoryPoint) presentation.CreateNewHistoryPoint();
        for (var i = 0; i < shapes.length; i++) {
          var core = shapes[i] && shapes[i].vd;
          if (!core || typeof core.setTextFitType !== "function") {
            unsupported++;
            continue;
          }
          var current = typeof core.getTextFitType === "function" ? core.getTextFitType() : null;
          if (current === AscFormat.text_fit_No) {
            alreadyDisabled++;
            continue;
          }
          core.setTextFitType(AscFormat.text_fit_No);
          changed++;
        }
        var editorApi = (typeof editor !== "undefined" && editor) ? editor : ((typeof Asc !== "undefined") ? Asc.editor : null);
        if (editorApi && editorApi.SetDocumentModified) editorApi.SetDocumentModified(true);
        return {
          ok: true,
          shapeCount: shapes.length,
          changed: changed,
          alreadyDisabled: alreadyDisabled,
          unsupported: unsupported,
          textFitType: "noAutoFit"
        };
      } catch (error) {
        return { ok: false, error: String(error && error.message ? error.message : error) };
      }
    }, false, true, function (result) {
      if (result && result.ok) send(id, result);
      else send(id, null, result && result.error ? result.error : "Disabling AutoFit failed");
    });
  }

  function handle(message) {
    if (!message || typeof message.id !== "string") return;
    var params = message.params || {};
    if (message.method === "ping") {
      send(message.id, { ok: true, pong: true });
    } else if (message.method === "presentation_inspect") {
      inspectPresentation(message.id);
    } else if (message.method === "slide_inspect") {
      inspectSlide(message.id, params);
    } else if (message.method === "activate_slide") {
      activateSlide(message.id, params);
    } else if (message.method === "copy_drawing") {
      copyDrawing(message.id, params);
    } else if (message.method === "add_textbox") {
      addTextbox(message.id, params);
    } else if (message.method === "add_styled_shape") {
      addStyledShape(message.id, params);
    } else if (message.method === "add_native_table") {
      addNativeTable(message.id, params);
    } else if (message.method === "update_native_table") {
      updateNativeTable(message.id, params);
    } else if (message.method === "update_drawing") {
      updateDrawing(message.id, params);
    } else if (message.method === "set_slide_background") {
      setSlideBackground(message.id, params);
    } else if (message.method === "add_slide_notes") {
      addSlideNotes(message.id, params);
    } else if (message.method === "replace_shape_text") {
      replaceShapeText(message.id, params);
    } else if (message.method === "duplicate_slide") {
      duplicateSlide(message.id, params);
    } else if (message.method === "delete_slide") {
      deleteSlide(message.id, params);
    } else if (message.method === "delete_drawing") {
      deleteDrawing(message.id, params);
    } else if (message.method === "undo") {
      undo(message.id, params);
    } else if (message.method === "save_presentation") {
      savePresentation(message.id, params);
    } else if (message.method === "disable_all_text_autofit") {
      disableAllTextAutofit(message.id, params);
    } else {
      send(message.id, null, "Unknown or forbidden method: " + String(message.method));
    }
  }

  window.Asc.plugin.init = function () {
    connect();
  };

  window.Asc.plugin.onDocumentOpen = function () {
    connect();
  };
})(window);
