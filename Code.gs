// WheelMeal — Google Apps Script Backend v1
// Deploy as Web App: Execute as Me, Access: Anyone (not "Anyone with Google account")

function getOrCreateSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("WHEELMEAL_SHEET_ID");
  if (id) { try { return SpreadsheetApp.openById(id); } catch(e) {} }

  var ss = SpreadsheetApp.create("WheelMeal Data");
  props.setProperty("WHEELMEAL_SHEET_ID", ss.getId());

  ss.getActiveSheet().setName("restaurants");
  ss.getSheetByName("restaurants").appendRow(["id","name","category","frequency_days","active","custom","tags","photo"]);

  ss.insertSheet("visits");
  ss.getSheetByName("visits").appendRow(["id","restaurant_id","restaurant_name","date","notes","rating"]);

  ss.insertSheet("groups");
  ss.getSheetByName("groups").appendRow(["id","name","restaurant_ids","frequency_days"]);

  ss.insertSheet("settings");
  ss.getSheetByName("settings").appendRow(["key","value"]);

  return ss;
}

// Ensure all sheets and columns exist for fresh or migrated installs
function ensureSchema(ss) {
  // groups sheet
  if (!ss.getSheetByName("groups")) {
    var s = ss.insertSheet("groups");
    s.appendRow(["id","name","restaurant_ids","frequency_days"]);
  }
  // restaurants: ensure tags and photo columns
  var rs = ss.getSheetByName("restaurants");
  var rh = rs.getRange(1, 1, 1, rs.getLastColumn()).getValues()[0];
  if (!rh.includes("tags"))  rs.getRange(1, rs.getLastColumn() + 1).setValue("tags");
  rh = rs.getRange(1, 1, 1, rs.getLastColumn()).getValues()[0];
  if (!rh.includes("photo")) rs.getRange(1, rs.getLastColumn() + 1).setValue("photo");
  // visits: ensure rating column
  var vs = ss.getSheetByName("visits");
  var vh = vs.getRange(1, 1, 1, vs.getLastColumn()).getValues()[0];
  if (!vh.includes("rating")) vs.getRange(1, vs.getLastColumn() + 1).setValue("rating");
}

function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var h = data[0];
  var tz = Session.getScriptTimeZone();
  return data.slice(1).map(function(r) {
    var o = {};
    h.forEach(function(k, i) {
      var val = r[i];
      if (val instanceof Date && !isNaN(val.getTime())) {
        val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
      }
      o[String(k)] = val;
    });
    return o;
  });
}

function removeById(sheet, id) {
  var data = sheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === String(id)) sheet.deleteRow(i + 1);
  }
}

function out(data, cb) {
  var json = JSON.stringify(data);
  var body = cb ? cb + '(' + json + ')' : json;
  var mime = cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON;
  return ContentService.createTextOutput(body).setMimeType(mime);
}

function doGet(e) {
  var p = e.parameter;
  var action = p.action || '';
  var cb = p.callback || '';
  try {
    var ss = getOrCreateSpreadsheet();
    ensureSchema(ss);

    if (action === 'get_all') {
      return out({
        ok: true,
        restaurants: sheetToObjects(ss.getSheetByName("restaurants")),
        visits:      sheetToObjects(ss.getSheetByName("visits")),
        groups:      sheetToObjects(ss.getSheetByName("groups")),
        settings:    sheetToObjects(ss.getSheetByName("settings"))
      }, cb);
    }

    if (action === 'save_restaurant') {
      var t = ss.getSheetByName("restaurants");
      removeById(t, p.id);
      t.appendRow([p.id, p.name||'', p.category||'', p.frequency_days||'30',
                   p.active||'true', p.custom||'false', p.tags||'', p.photo||'']);
      return out({ ok: true }, cb);
    }

    if (action === 'delete_restaurant') {
      removeById(ss.getSheetByName("restaurants"), p.id);
      return out({ ok: true }, cb);
    }

    if (action === 'save_visit') {
      var v = ss.getSheetByName("visits");
      removeById(v, p.id);
      v.appendRow([p.id, p.restaurant_id||'', p.restaurant_name||'',
                   p.date||'', p.notes||'', p.rating||'']);
      return out({ ok: true }, cb);
    }

    if (action === 'delete_visit') {
      removeById(ss.getSheetByName("visits"), p.id);
      return out({ ok: true }, cb);
    }

    if (action === 'save_group') {
      var g = ss.getSheetByName("groups");
      removeById(g, p.id);
      g.appendRow([p.id, p.name||'', p.restaurant_ids||'', p.frequency_days||'30']);
      return out({ ok: true }, cb);
    }

    if (action === 'delete_group') {
      removeById(ss.getSheetByName("groups"), p.id);
      return out({ ok: true }, cb);
    }

    if (action === 'save_setting') {
      var s = ss.getSheetByName("settings");
      var sData = s.getDataRange().getValues();
      for (var i = 1; i < sData.length; i++) {
        if (String(sData[i][0]) === String(p.key)) { s.deleteRow(i + 1); break; }
      }
      s.appendRow([p.key, p.value||'']);
      return out({ ok: true }, cb);
    }

    return out({ ok: true, msg: 'WheelMeal backend v1 running' }, cb);

  } catch(err) {
    return out({ ok: false, error: err.toString() }, cb);
  }
}
