// ==========================================
// GLOBAL CONFIGURATION
// ==========================================
const scriptProps = PropertiesService.getScriptProperties();

const CALLS_FOLDER_ID = scriptProps.getProperty('CALLS_FOLDER_ID'); 
const SMS_FOLDER_ID = scriptProps.getProperty('SMS_FOLDER_ID'); 
const GEMINI_API_KEY = scriptProps.getProperty('GEMINI_API_KEY');
const SPREADSHEET_ID = scriptProps.getProperty('SPREADSHEET_ID');
const CALL_LOG_SHEET_ID = scriptProps.getProperty('CALL_LOG_SHEET_ID');
const REPORTS_PARENT_FOLDER_ID = scriptProps.getProperty('REPORTS_PARENT_FOLDER_ID');
const PA_REPORTS_PARENT_FOLDER_ID = scriptProps.getProperty('PA_REPORTS_PARENT_FOLDER_ID');

const CALLS_SOURCE_MODE = scriptProps.getProperty('CALLS_SOURCE_MODE') || 'weave_v2'; 
// Possible values: 'weave_v2' (new format) | 'legacy' (old format, Weave_Phone_Report)

const AUTHORIZED_MANAGERS = [
  "genesiscastillo@allhealthmedgroup.com",
  "williamortiz@allhealthmedgroup.com",
  "fernandopochintesta@allhealthmedgroup.com",
  "linatascon@allhealthmedgroup.com",
  "mariacastro@allhealthmedgroup.com"
];

const EXCLUDED_AGENTS = [
  "unknown agent", 
  "fernandopochintesta@allhealthmedgroup.com", 
  "emmanueltorres@allhealthmedgroup.com",
  "phillipgaylan@allhealthmedgroup.com",
  "lindadavt@allhealthmedgroup.com",
  "nayeli@allhealthmedgroup.com",
  "kimberlyrivera@allhealthmedgroup.com",
  "suhelahmed@allhealthmedgroup.com",
  "genesiscastillo@allhealthmedgroup.com",
  "christinaarmoreda@allhealthmedgroup.com",
  "abubakralfaouri@allhealthmedgroup.com",
  "michelledejesus@allhealthmedgroup.com",
  "kimberlypullman@allhealthmedgroup.com",
  "emalymatari@allhealthmedgroup.com",
  "",
  "",
  "",

];

function doGet() {
  // Get the email of the person trying to open the web app
  var userEmail = Session.getActiveUser().getEmail().toLowerCase();
  
  // Check if their email is on our VIP list
  if (AUTHORIZED_MANAGERS.indexOf(userEmail) === -1) {
    // If they are NOT on the list, show a friendly blocked screen
    var htmlBlocked = "<div style='font-family: sans-serif; text-align: center; margin-top: 100px; color: #333;'>" +
                      "<h1 style='color: #e74c3c;'>⛔ Restricted Access</h1>" +
                      "<p>We apologize, <b>" + (userEmail || "User") + "</b>.</p>" +
                      "<p>You do not have the required permissions to access the Performance Dashboard.</p>" +
                      "<p style='color: #7f8c8d; font-size: 12px; margin-top: 50px;'>If you believe this is an error, please contact the administrator.</p>" +
                      "</div>";
                      
    return HtmlService.createHtmlOutput(htmlBlocked)
        .setTitle('Access Denied')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // If they ARE on the list, load the Dashboard normally
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('All Health Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // <-- Very important for embedding inside Google Sites
}

function getTeamsFromSheet() {
  try {
    if (!SPREADSHEET_ID) return { status: "error", message: "SPREADSHEET_ID is missing" };
    
    // OPTIMIZATION: Use the Persistent Cache instead of calling SpreadsheetApp directly
    var data = getSheetDataCached('Data');
    if (!data || data.length < 2) return { status: "error", message: "Sheet is empty or missing." };

    var headers = data[0].map(function(h) { return h.toString().toLowerCase().trim(); });
    var teamIdx = headers.indexOf("team");
    var idIdx = headers.indexOf("id");
    var nameIdx = headers.indexOf("name");
    var deviceIdx = headers.indexOf("device name"); 
    var aliasIdx = headers.indexOf("weave alias"); // <-- NUEVO: Buscamos la columna de Alias

    if (teamIdx === -1 || idIdx === -1 || nameIdx === -1) {
        return { status: "error", message: "Missing columns" };
    }

    var teamsMap = {};
    for (var i = 1; i < data.length; i++) {
      var teamName = data[i][teamIdx] ? data[i][teamIdx].toString().trim() : "Unassigned"; 
      var empId = data[i][idIdx] ? data[i][idIdx].toString().trim() : "";
      var empName = data[i][nameIdx] ? data[i][nameIdx].toString().trim() : "";
      var deviceName = (deviceIdx !== -1 && data[i][deviceIdx]) ? data[i][deviceIdx].toString().trim() : null; 
      var weaveAlias = (aliasIdx !== -1 && data[i][aliasIdx]) ? data[i][aliasIdx].toString().trim() : null; // <-- NUEVO
      
      if (empId) { 
        if (!teamsMap[teamName]) teamsMap[teamName] = [];
        teamsMap[teamName].push({ 
            id: empId.toLowerCase(), 
            name: empName || empId,
            deviceName: deviceName,
            alias: weaveAlias // <-- NUEVO: Guardamos el alias en memoria
        });
      }
    }
    
    return { status: "success", data: teamsMap };
    
  } catch (e) { 
    return { status: "error", message: "Error reading Sheet: " + e.message }; 
  }
}

function isExcludedAgent(identifier) {
  if (!identifier) return false;
  var val = identifier.toLowerCase().trim();
  
  // 1. Check if it matches exactly first
  if (EXCLUDED_AGENTS.indexOf(val) !== -1) return true;
  
  // 2. Cross-reference name to email via the Database
  var teamsDbRes = getTeamsFromSheet();
  if (teamsDbRes && teamsDbRes.status === "success" && teamsDbRes.data) {
    var teamsDb = teamsDbRes.data;
    for (var team in teamsDb) {
      for (var i = 0; i < teamsDb[team].length; i++) {
        var member = teamsDb[team][i];
        if (member.name && member.name.toLowerCase().trim() === val) {
          if (EXCLUDED_AGENTS.indexOf(member.id.toLowerCase().trim()) !== -1) return true;
        }
      }
    }
  }
  return false;
}

function processUserFilters(form) {
  var reportMode = form.reportMode || 'employee';
  var callMatchingMode = form.callMatchingMode || 'device'; 
  var rawEmployeeInput = form.employeeEmail ? form.employeeEmail.trim() : "";
  var employee = rawEmployeeInput; // Por defecto es lo que escribió el usuario
  var locationFilter = form.locationFilter || 'All'; 
  var teamName = form.teamFilter || '';
  
  var teamMembers = [];
  var teamsDb = getTeamsFromSheet(); // Esto ahora es ultra rápido gracias al caché

  if (!teamsDb) {
      teamsDb = { status: 'error', data: {} };
  }
  
  if (reportMode === 'teams' && teamName) {
    // Agregamos 'teamsDb &&' para asegurar que la variable exista antes de leerla
    if (teamsDb && teamsDb.status === 'success' && teamsDb.data[teamName]) teamMembers = teamsDb.data[teamName];
  }
  else if (reportMode === 'employee' && rawEmployeeInput) {
    // --- NUEVO: BÚSQUEDA INTELIGENTE EN RRHH ---
    if (teamsDb && teamsDb.status === 'success') {
      var searchLower = rawEmployeeInput.toLowerCase();
      var foundId = null;
      
      for (var t in teamsDb.data) {
        var members = teamsDb.data[t];
        for (var i = 0; i < members.length; i++) {
          var mEmail = members[i].id.toLowerCase();
          var mName = members[i].name.toLowerCase();
          
          // Match si: 1. El email es exacto, 2. La búsqueda está en el nombre (ej. "Orioha" en "Janet Orioha"), 3. El nombre está en la búsqueda
          if (mEmail === searchLower || mName.indexOf(searchLower) !== -1 || searchLower.indexOf(mName) !== -1) {
            foundId = members[i].id;
            break;
          }
        }
        if (foundId) break; // Si ya lo encontró, dejamos de buscar
      }
      
      // Si hubo match en el Excel, reemplazamos el texto ingresado por el EMAIL OFICIAL
      if (foundId) {
        employee = foundId; 
      }
    }
  }
  
  if (!form.startDate) return { status: "error", message: "Start date is required." };

  var startParts = form.startDate.split("-");
  
  // Si form.endDate no existe o está vacío, usamos form.startDate como fecha de fin
  var effectiveEndDate = (form.endDate && form.endDate.trim() !== "") ? form.endDate : form.startDate;
  var endParts = effectiveEndDate.split("-");

  var startDate = new Date(startParts[0], startParts[1] - 1, startParts[2], 0, 0, 0);
  var endDate = new Date(endParts[0], endParts[1] - 1, endParts[2], 23, 59, 59);
  var channel = form.channel;
  
  //var diffTime = Math.abs(endDate - startDate);
  //var diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24)); 
  //if (diffDays > 31) return { status: "error", message: "Date range cannot exceed 31 days." };

  var metrics = {
    calls: { total: 0, inbound: 0, outbound: 0, duration: 0, daily: {}, dailyPatients: {} },
    sms: { total: 0, daily: {}, dailyPatients: {} },
    patients: {}, dailyPatients: {}, locations: {},
    hours: { morning: 0, afternoon: 0, evening: 0 },
    matchedEmails: {}, agentVolume: {}, teamStats: {},
    callResults: { answered: 0, missed: 0, abandoned: 0, other: 0 },
    busiestDay: { calls: [0,0,0,0,0,0,0], sms: [0,0,0,0,0,0,0], dayCounts: [0,0,0,0,0,0,0] },
    busiestHour: { calls: Array(24).fill(0), sms: Array(24).fill(0), dayCount: 0 },
    activeSpans: {},
    contactedPatients: { ids: {}, names: {} },
    agentDaily: {},
    agentDisplay: {},
    deviceCoverageGaps: [] // NUEVO: Arreglo para registrar días sin device
  };

  // Pre-calcular cuántos lunes, martes, etc., hay en el rango para sacar promedios exactos
  var curr = new Date(startDate);
  var totalDays = 0;
  while (curr <= endDate) {
      metrics.busiestDay.dayCounts[curr.getDay()]++;
      totalDays++;
      curr.setDate(curr.getDate() + 1);
  }
  metrics.busiestHour.dayCount = totalDays;

  if (reportMode === 'teams') {
    teamMembers.forEach(function(m) {
      metrics.teamStats[m.id] = { 
        name: m.name, calls: 0, callsIn: 0, callsOut: 0, duration: 0, sms: 0, 
        dailyPatients: {}, activeSpans: {} 
      };
    });
  }
  
  var interactionsTimeline = []; 
  var months = getMonthsInRange(startDate, endDate);

  try {
    if (channel === 'calls' || channel === 'both') {
      if (CALLS_SOURCE_MODE === 'weave_v2') {
        processCallsFolderV2(CALLS_FOLDER_ID, "Weave_Call_History", months, startDate, endDate, reportMode, employee, locationFilter, teamMembers, metrics, interactionsTimeline, null, callMatchingMode);
      } else {
        processFolder(CALLS_FOLDER_ID, "Weave_Phone_Report", months, startDate, endDate, reportMode, employee, locationFilter, teamMembers, "calls", metrics, interactionsTimeline);
      }
    }
    if (channel === 'sms' || channel === 'both') processFolder(SMS_FOLDER_ID, "Weave_SMS_Report", months, startDate, endDate, reportMode, employee, locationFilter, teamMembers, "sms", metrics, interactionsTimeline);
  } catch (e) { return { status: "error", message: e.message }; }

  var insights = compileInsights(metrics);
  var officialEmployeeEmail = (reportMode === 'employee') ? "" : (reportMode === 'teams' ? teamName : "Global");
  var gaps = []; var attendance = null; var deviceExtensionLog = null; // NUEVO

  if (reportMode === 'employee') {
      var matchedArr = Object.keys(metrics.matchedEmails);
      
      // 1. Confiar en la Búsqueda Inteligente: usar el email oficial de la BD si se resolvió
      var officialEmployeeEmail = employee; 
      
      // 2. Solo validamos duplicados si la búsqueda falló y no tenemos un correo oficial
      if (officialEmployeeEmail.indexOf("@") === -1) {
        if (matchedArr.length > 1) {
          var errorHtml = "Multiple employees found in Weave. Please refine your search or use their exact HR email:<br><br><ul style='text-align:left; margin-top:5px;'>";
          matchedArr.forEach(function(e) { errorHtml += "<li>" + e + "</li>"; });
          return { status: "error", message: errorHtml + "</ul>" };
        } else if (matchedArr.length === 1) {
          officialEmployeeEmail = matchedArr[0]; // Si Weave solo encontró uno, asumimos que es ese
        }
      }
      
      // 1. Buscamos el perfil en el Spreadsheet usando el correo oficial
      var employeeProfile = getEmployeeProfile(officialEmployeeEmail);

      // 2. Definimos variables seguras (si no está en el Excel, usa el correo/Default)
      var finalName = employeeProfile ? employeeProfile.name : officialEmployeeEmail;
      var finalTeam = employeeProfile ? employeeProfile.team : "General";
      var finalSchedule = employeeProfile ? employeeProfile.schedule : null;
      var callLogData = getCallLogMetrics(finalName);

      // 1. OBTENER DATOS DE PA PRIMERO (Para cruzarlo con Asistencia)
      var paDashboardData = getPAMetricsData(reportMode, teamName, officialEmployeeEmail, form.startDate, form.endDate, finalName);
      var paDaily = paDashboardData ? paDashboardData.dailyCounts : null;

      // --- NUEVO: CRUCE DE PACIENTES PA VS WEAVE ---
      if (paDashboardData) {
          var uncontacted = [];
          var pList = paDashboardData.patientsThisPeriod || [];
          var cNames = metrics.contactedPatients.names;
          var cIds = metrics.contactedPatients.ids;
          var uniquePAs = {};
          
          pList.forEach(function(p) {
             if (!p.name && !p.chart) return;
             var key = p.chart + "_" + p.name;
             if (uniquePAs[key]) return; // Evitar duplicados si hizo varias PA al mismo paciente
             uniquePAs[key] = true;
             
             var found = false;
             // Busca primero por Chart # exacto, luego por nombre (ignora mayúsculas/minúsculas)
             if (p.chart && cIds[p.chart]) found = true;
             else if (p.name && cNames[p.name.toLowerCase()]) found = true;
             
             if (!found) uncontacted.push(p);
          });
          paDashboardData.uncontactedPatients = uncontacted;
      }
      // ---------------------------------------------

      // 2. INACTIVITY GAPS: Solo calcular si el equipo incluye "VA"
      var isVATeam = finalTeam && finalTeam.toLowerCase().includes("virtual assistants");
      if (channel === 'both' && isVATeam) {
        gaps = calculateGaps(interactionsTimeline, finalSchedule, form);
      }

      // 3. ASISTENCIA: Cruzamos llamadas, SMS y ahora también PA (paDaily)
      var hasValidScheduleDB = false;
      if (finalSchedule) {
        for (var day = 0; day <= 6; day++) {
          if (finalSchedule[day] !== null) {
             hasValidScheduleDB = true;
             break;
          }
        }
      }

      // Solo lo evaluamos si tiene un horario real en el Excel, O si el gerente forzó el horario manual en la web
      if (channel === 'both' && (hasValidScheduleDB || form.useSchedule === 'true')) {
        attendance = evaluateAttendance(startDate, endDate, finalSchedule, form, metrics.calls.daily, metrics.sms.daily, channel, paDaily);
      }
      
      // Calcular "Pace" (Ritmo de trabajo) para Empleado
      var totalHours = 0;
      for (var d in metrics.activeSpans) {
          var span = (metrics.activeSpans[d].max - metrics.activeSpans[d].min) / 3600000;
          totalHours += Math.max(1, span); // Mínimo 1 hora para no inflar métricas
      }
      insights.pace = totalHours > 0 ? Math.round((metrics.calls.total + metrics.sms.total) / totalHours) : 0;
      
      /// NUEVO: Generar el log detallado de Extensions (Solo para empleado y si no es estático)
      // OPTIMIZACIÓN: Si existe en metrics (de las llamadas), lo reusamos. Si no, lo consultamos.
      var logLookup = metrics.savedDeviceLookup || buildDeviceLookup(officialEmployeeEmail, finalName, startDate, endDate);
      if (logLookup.mode === 'byDate' || logLookup.mode === 'none') {
         deviceExtensionLog = [];
         var logCurr = new Date(startDate);
         while (logCurr <= endDate) {
             var logDayKey = (logCurr.getMonth() + 1) + "/" + logCurr.getDate() + "/" + logCurr.getFullYear();
             if (logLookup.mode === 'byDate' && logLookup.map[logDayKey]) {
                 deviceExtensionLog.push({
                     day: logDayKey,
                     found: true,
                     office: logLookup.map[logDayKey].office,
                     role: logLookup.map[logDayKey].role,
                     device: logLookup.map[logDayKey].device // <-- AÑADIDO: Capturamos el nombre del Device
                 });
             } else {
                 deviceExtensionLog.push({
                     day: logDayKey,
                     found: false
                 });
             }
             logCurr.setDate(logCurr.getDate() + 1);
         }
      }
      
  } else if (reportMode === 'global') {
     var topAgents = [];
      for (var agent in metrics.agentVolume) {
        if (!isExcludedAgent(agent)) {
          var profile = resolveAgentProfile(agent, metrics.agentDisplay[agent] || agent);
          
          // REGLA CORREGIDA: Solo lo metemos al Top si existe en la base de datos
          if (profile.inDatabase) {
            topAgents.push({name: profile.name, count: metrics.agentVolume[agent]});
          }
        }
      }
      topAgents.sort(function(a,b) { return b.count - a.count; });
      insights.topAgents = topAgents;
  } else if (reportMode === 'teams') {
      for (var k in metrics.teamStats) {
        var t = metrics.teamStats[k];
        t.aht = t.calls > 0 ? Math.round(t.duration / t.calls) : 0;
        t.avgDailyPatients = calculateAvgDailyPatients(t.dailyPatients); 
        
        // Calcular "Pace" individual
        var tHrs = 0;
        for(var d in t.activeSpans) {
            var sp = (t.activeSpans[d].max - t.activeSpans[d].min) / 3600000;
            tHrs += Math.max(1, sp);
        }
        t.pace = tHrs > 0 ? Math.round((t.calls + t.sms) / tHrs) : 0;
      }
  }

  var callsData = metrics.calls;
  var aht = callsData.total > 0 ? Math.round(callsData.duration / callsData.total) : 0;
  callsData.ahtMin = Math.floor(aht / 60); callsData.ahtSec = aht % 60;
  callsData.talkHours = (callsData.duration / 3600).toFixed(2);
  callsData.stats = calculateDailyStats(callsData.daily, callsData.total);
  callsData.avgDailyPatients = calculateAvgDailyPatients(metrics.calls.dailyPatients);

  var smsData = metrics.sms;
  smsData.stats = calculateDailyStats(smsData.daily, smsData.total);
  smsData.avgDailyPatients = calculateAvgDailyPatients(metrics.sms.dailyPatients);
  insights.avgDailyPatients = calculateAvgDailyPatients(metrics.dailyPatients);

  if (reportMode !== 'employee') {
      var paDashboardData = getPAMetricsData(reportMode, teamName, officialEmployeeEmail, form.startDate, form.endDate, officialEmployeeEmail);
  }

  return {
    status: "success",
    data: {
      reportMode: reportMode,
      callMatchingMode: callMatchingMode, 
      locationName: locationFilter, 
      employee: officialEmployeeEmail,
      employeeDisplayName: finalName,
      employeeTeam: finalTeam,
      employeeSchedule: finalSchedule,
      callLogs: callLogData, 
      teamMembers: teamMembers,
      teamStats: metrics.teamStats, startDate: form.startDate, endDate: form.endDate, channel: channel,
      calls: callsData, sms: smsData, callResults: metrics.callResults,
      busiestDay: metrics.busiestDay, busiestHour: metrics.busiestHour,
      insights: insights, topAgents: insights.topAgents || [], hoursData: metrics.hours, gaps: gaps, attendance: attendance,
      paDashboardData: paDashboardData,
      hoursData: metrics.hours, gaps: gaps, attendance: attendance,
      paDashboardData: paDashboardData,
      employeeAverages: (reportMode === 'global' || reportMode === 'teams') ? buildEmployeeAverages(metrics, channel) : null,
      deviceCoverageGaps: metrics.deviceCoverageGaps,
      deviceExtensionLog: deviceExtensionLog || null // NUEVO: Exponemos el log de extensiones
    }
  };
}

function processFolder(folderId, prefix, months, startDt, endDt, reportMode, email, locationFilter, teamMembers, type, metrics, timeline) {
  var folder = DriveApp.getFolderById(folderId);
  var files = folder.getFiles();
  
  while (files.hasNext()) {
    var file = files.next();
    var fileName = file.getName();
    
    if (doesWeaveFileMatchPeriod(fileName, prefix, months)) {
      {
        var textData = file.getBlob().getDataAsString("UTF-8");
        if (!textData || textData.trim() === "") continue;

        var csvData;
        try { csvData = Utilities.parseCsv(textData); } catch (e) { try { csvData = Utilities.parseCsv(textData.replace(/"/g, "'")); } catch (e2) { continue; } }
        if (!csvData || csvData.length <= 1) continue;

        var headers = csvData[0].map(function(h) { return h.trim(); });
        var dateIdx = headers.indexOf(type === 'calls' ? 'Date/Time' : 'Date/ Time');
        var userIdx = headers.indexOf(type === 'calls' ? 'Office User' : 'Sender Name');
        var locIdx = headers.indexOf('Location');
        var patIdx = headers.indexOf('Patient Name');
        var durIdx = headers.indexOf('Duration');
        var cTypeIdx = headers.indexOf('Call Type');
        var resIdx = headers.indexOf('Result');
        var smsTypeIdx = headers.indexOf('SMS Type');
        var chartIdx = headers.indexOf('Patient ID');

        if (dateIdx === -1) continue;

        for (var i = 1; i < csvData.length; i++) {
          var row = csvData[i];
          if (!row[dateIdx]) continue;

          var rawDateStr = row[dateIdx].trim();
          var cleanDateStr = rawDateStr.replace(/\+0000/g, "").replace(/UTC/g, "").trim().replace(" ", "T"); 
          var rowDate = new Date(cleanDateStr + "Z");
          
          if (rowDate >= startDt && rowDate <= endDt) {
            var rowUser = (userIdx > -1 && row[userIdx]) ? row[userIdx].trim() : "Unknown Agent";
            var rowLoc = (locIdx > -1 && row[locIdx]) ? row[locIdx].trim() : "Unknown";
            var isMatch = false; var matchedTeamId = null;

            if (reportMode === 'employee') {
                if (!rowUser) continue;
                var cleanUser = rowUser.toLowerCase(); var searchInput = email.toLowerCase(); 
                if (searchInput.indexOf("@") !== -1) { isMatch = (cleanUser === searchInput); } 
                else {
                  var searchStr = searchInput.replace(/\s+/g, ""); var userPrefix = cleanUser.split("@")[0].replace(/\./g, ""); 
                  if (userPrefix.indexOf(searchStr) !== -1 || searchStr.indexOf(userPrefix) !== -1) isMatch = true;
                }
            } else if (reportMode === 'global') {
                if (locationFilter === 'All' || rowLoc.toLowerCase().indexOf(locationFilter.toLowerCase()) !== -1) isMatch = true;
            } else if (reportMode === 'teams') {
                if (!rowUser) continue;
                var cu = rowUser.toLowerCase();
                for (var j = 0; j < teamMembers.length; j++) {
                   if (cu === teamMembers[j].id || cu.split("@")[0].replace(/\./g, "") === teamMembers[j].id.replace(/\s+/g, "")) {
                      isMatch = true; matchedTeamId = teamMembers[j].id; break;
                   }
                }
            }

            if (isMatch) {
              var startMs = rowDate.getTime();
              var endMs = startMs; 
              var dayKey = (rowDate.getMonth() + 1) + "/" + rowDate.getDate() + "/" + rowDate.getFullYear();
              var dayOfWeek = rowDate.getDay();
              var hour = rowDate.getHours();

              // --- NUEVO: RESOLUCIÓN DE IDENTIDAD (UNIFICA SMS Y LLAMADAS POR EMPLEADO) ---
              var resolvedAgentId = rowUser.trim().toLowerCase();
              var resolvedAgentName = rowUser.trim();

              if (reportMode === 'teams' && matchedTeamId) {
                   resolvedAgentId = matchedTeamId.toLowerCase();
                   for (var k = 0; k < teamMembers.length; k++) {
                       if (teamMembers[k].id.toLowerCase() === resolvedAgentId) { resolvedAgentName = teamMembers[k].name; break; }
                   }
              } else if (reportMode === 'global') {
                   var fuzzy = findEmployeeByFuzzyName(rowUser);
                   if (fuzzy) {
                       resolvedAgentId = fuzzy.matchedEmail.toLowerCase();
                       resolvedAgentName = fuzzy.name;
                   }
              } else if (reportMode === 'employee') {
                   resolvedAgentId = email.toLowerCase();
              }

              var agentKey = resolvedAgentId;

              if (!metrics.agentDaily[agentKey]) {
                metrics.agentDaily[agentKey] = { sms: {}, callsOut: {}, callsIn: {} };
                metrics.agentDisplay[agentKey] = resolvedAgentName;
              }

              if (reportMode === 'employee') {
                  metrics.matchedEmails[agentKey] = true; 
                  metrics.activeSpans[dayKey] = metrics.activeSpans[dayKey] || { min: startMs, max: startMs };
                  metrics.activeSpans[dayKey].min = Math.min(metrics.activeSpans[dayKey].min, startMs);
                  metrics.activeSpans[dayKey].max = Math.max(metrics.activeSpans[dayKey].max, startMs);
              } else if (reportMode === 'teams' && matchedTeamId) {
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey] = metrics.teamStats[matchedTeamId].activeSpans[dayKey] || { min: startMs, max: startMs };
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey].min = Math.min(metrics.teamStats[matchedTeamId].activeSpans[dayKey].min, startMs);
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey].max = Math.max(metrics.teamStats[matchedTeamId].activeSpans[dayKey].max, startMs);
              }

              metrics.agentVolume[agentKey] = (metrics.agentVolume[agentKey] || 0) + 1;

              var pName = patIdx > -1 && row[patIdx] ? row[patIdx].trim().toLowerCase() : "";
              var pId = chartIdx > -1 && row[chartIdx] ? row[chartIdx].trim() : "";
              if (pName) metrics.contactedPatients.names[pName] = true;
              if (pId) metrics.contactedPatients.ids[pId] = true;

              if (type === 'calls') {
                metrics.calls.total++;
                metrics.calls.daily[dayKey] = (metrics.calls.daily[dayKey] || 0) + 1;
                var duration = durIdx > -1 && row[durIdx] ? parseInt(row[durIdx].trim()) : 0;
                if (!isNaN(duration)) { metrics.calls.duration += duration; endMs += (duration * 1000); }
                
                var cType = cTypeIdx > -1 && row[cTypeIdx] ? row[cTypeIdx].trim().toLowerCase() : "";
                if (cType === 'inbound') {
                    metrics.calls.inbound++;
                    metrics.agentDaily[agentKey].callsIn[dayKey] = (metrics.agentDaily[agentKey].callsIn[dayKey] || 0) + 1;
                    metrics.busiestDay.calls[dayOfWeek]++;
                    metrics.busiestHour.calls[hour]++;
                    
                    var resultText = (resIdx > -1 && row[resIdx]) ? row[resIdx].trim().toLowerCase() : "";
                    if (resultText.indexOf('answered') > -1) metrics.callResults.answered++;
                    else if (resultText.indexOf('missed') > -1) metrics.callResults.missed++;
                    else if (resultText.indexOf('abandoned') > -1) metrics.callResults.abandoned++;
                    else metrics.callResults.other++;
                }
                if (cType === 'outbound') {
                    metrics.calls.outbound++;
                    metrics.agentDaily[agentKey].callsOut[dayKey] = (metrics.agentDaily[agentKey].callsOut[dayKey] || 0) + 1;
                }
                
                if (reportMode === 'teams' && matchedTeamId) {
                  metrics.teamStats[matchedTeamId].calls++;
                  metrics.teamStats[matchedTeamId].duration += (isNaN(duration) ? 0 : duration);
                  if (cType === 'inbound') metrics.teamStats[matchedTeamId].callsIn++;
                  if (cType === 'outbound') metrics.teamStats[matchedTeamId].callsOut++;
                }
              } else {
                metrics.sms.total++;
                metrics.sms.daily[dayKey] = (metrics.sms.daily[dayKey] || 0) + 1;
                metrics.agentDaily[agentKey].sms[dayKey] = (metrics.agentDaily[agentKey].sms[dayKey] || 0) + 1;
                var sType = (smsTypeIdx > -1 && row[smsTypeIdx]) ? row[smsTypeIdx].trim().toLowerCase() : "";
                if (sType === 'inbound') {
                    metrics.busiestDay.sms[dayOfWeek]++;
                    metrics.busiestHour.sms[hour]++;
                }
                if (reportMode === 'teams' && matchedTeamId) metrics.teamStats[matchedTeamId].sms++;
              }

              if (reportMode === 'employee') timeline.push({ start: startMs, end: endMs });

              var patient = patIdx > -1 && row[patIdx] ? row[patIdx].trim() : "";
              if (patient) {
                metrics.patients[patient] = true;
                metrics.dailyPatients[dayKey] = metrics.dailyPatients[dayKey] || {};
                metrics.dailyPatients[dayKey][patient] = true;

                if (type === 'calls') {
                  metrics.calls.dailyPatients[dayKey] = metrics.calls.dailyPatients[dayKey] || {};
                  metrics.calls.dailyPatients[dayKey][patient] = true;
                } else {
                  metrics.sms.dailyPatients[dayKey] = metrics.sms.dailyPatients[dayKey] || {};
                  metrics.sms.dailyPatients[dayKey][patient] = true;
                }
                
                if (reportMode === 'teams' && matchedTeamId) {
                  metrics.teamStats[matchedTeamId].dailyPatients[dayKey] = metrics.teamStats[matchedTeamId].dailyPatients[dayKey] || {};
                  metrics.teamStats[matchedTeamId].dailyPatients[dayKey][patient] = true;
                }
              }

              var locName = rowLoc.replace("All Health Medical Group - ", "");
              metrics.locations[locName] = (metrics.locations[locName] || 0) + 1;

              var hr = rowDate.getHours();
              if (hr >= 6 && hr < 12) metrics.hours.morning++;
              else if (hr >= 12 && hr < 17) metrics.hours.afternoon++;
              else metrics.hours.evening++;
            }
          }
        }
      }
    }
  }
}

function processCallsFolderV2(folderId, prefix, months, startDt, endDt, reportMode, email, locationFilter, teamMembers, metrics, timeline, deviceLookup, callMatchingMode) {
  
  callMatchingMode = callMatchingMode || 'device'; // Seguro por defecto
  
  var missingDeviceLogged = {}; 
  var globalDeviceMap = null; 
  var validAgentsForUserMatch = []; // NUEVO: Para almacenar todos los agentes de RRHH

  // 1. PREPARACIÓN INICIAL (Depende del modo elegido)
  if (callMatchingMode === 'user') {
    // Si es modo "User", extraemos la base de datos de RRHH completa al inicio
    var db = getTeamsFromSheet();
    if (db && db.status === 'success' && db.data) {
      for (var t in db.data) {
        validAgentsForUserMatch = validAgentsForUserMatch.concat(db.data[t]);
      }
    }
  } else {
    // Modo "Device": Configuración de memoria actual
    if (reportMode === 'employee') {
      deviceLookup = buildDeviceLookup(email, email, startDt, endDt);
      metrics.savedDeviceLookup = deviceLookup; 
    } else if (reportMode === 'teams') {
      deviceLookup = {};
      for (var j = 0; j < teamMembers.length; j++) {
        deviceLookup[teamMembers[j].id] = buildDeviceLookup(teamMembers[j].id, teamMembers[j].name, startDt, endDt);
      }
      metrics.savedDeviceLookup = deviceLookup; 
    } else if (reportMode === 'global') {
      globalDeviceMap = buildGlobalDeviceLookupMap(startDt, endDt);
    }
  }

  var folder = DriveApp.getFolderById(folderId);
  var files = folder.getFiles();
  
  while (files.hasNext()) {
    var file = files.next();
    var fileName = file.getName();
    
    if (doesWeaveFileMatchPeriod(fileName, prefix, months)) {
      {
        var textData = file.getBlob().getDataAsString("UTF-8");
        if (!textData || textData.trim() === "") continue;

        var csvData;
        try { csvData = Utilities.parseCsv(textData); } catch (e) { try { csvData = Utilities.parseCsv(textData.replace(/"/g, "'")); } catch (e2) { continue; } }
        if (!csvData || csvData.length <= 1) continue;

        var headers = csvData[0].map(function(h) { return h.trim().toLowerCase(); });
        var dateIdx = headers.indexOf('call_start_time (utc)');
        var userIdx = headers.indexOf('office_user');
        var locIdx = headers.indexOf('location_name');
        var patIdx = headers.indexOf('contact_name');
        var durIdx = headers.indexOf('duration_secs');
        var cTypeIdx = headers.indexOf('call_direction');
        var resIdx = headers.indexOf('call_status');
        var deviceIdx = headers.indexOf('device_name'); 

        if (dateIdx === -1) continue;

        for (var i = 1; i < csvData.length; i++) {
          var row = csvData[i];
          if (!row[dateIdx]) continue;

          var rawDateStr = row[dateIdx].trim();
          var rowDate;
          
          if (rawDateStr.charAt(rawDateStr.length - 1) === 'Z' || rawDateStr.indexOf('Z') !== -1) {
              rowDate = new Date(rawDateStr);
          } else {
              var cleanDateStr = rawDateStr.replace(/\+0000/g, "").replace(/UTC/g, "").trim().replace(" ", "T"); 
              rowDate = new Date(cleanDateStr + "Z");
          }
          
          if (isNaN(rowDate.getTime())) continue; 

          if (rowDate >= startDt && rowDate <= endDt) {
            var rowUser = (userIdx > -1 && row[userIdx]) ? row[userIdx].trim() : "Unknown Agent";
            var rowLoc = (locIdx > -1 && row[locIdx]) ? row[locIdx].trim() : "Unknown";
            var rowDevice = (deviceIdx > -1 && row[deviceIdx]) ? row[deviceIdx].trim() : ""; 

            var dayKey = (rowDate.getMonth() + 1) + "/" + rowDate.getDate() + "/" + rowDate.getFullYear();

            // ========================================================
            // NUEVO MOTOR DE RESOLUCIÓN DE IDENTIDAD (DEVICE vs USER)
            // ========================================================
            var isMatch = false; 
            var matchedTeamId = null;
            var resolvedAgentId = rowUser.trim().toLowerCase();
            var resolvedAgentName = rowUser.trim();

            if (callMatchingMode === 'user') {
                var matchCount = 0;
                var matchedAgent = null;
                
                // Búsqueda Exacta (Solo por Weave Alias)
                for (var m = 0; m < validAgentsForUserMatch.length; m++) {
                    var ag = validAgentsForUserMatch[m];
                    var isAgentMatch = false;
                    
                    // Solo buscamos si el agente tiene algo escrito en la columna Weave Alias
                    if (ag.alias) {
                        // Mantenemos el split(",") por si en el futuro necesitas poner dos alias (ej: "janet, janet o")
                        var aliases = ag.alias.split(",");
                        for (var a = 0; a < aliases.length; a++) {
                            // Comparación EXACTA de texto, ignorando mayúsculas/minúsculas y espacios extra
                            if (rowUser.trim().toLowerCase() === aliases[a].trim().toLowerCase()) {
                                isAgentMatch = true;
                                break; 
                            }
                        }
                    }
                    
                    if (isAgentMatch) {
                        matchCount++;
                        matchedAgent = ag;
                    }
                }
                
                if (matchCount === 1) {
                    matchedTeamId = matchedAgent.id;
                    resolvedAgentId = matchedAgent.id.toLowerCase();
                    resolvedAgentName = matchedAgent.name;
                    
                    if (reportMode === 'employee' && resolvedAgentId === email.toLowerCase()) {
                        isMatch = true;
                    } else if (reportMode === 'teams') {
                        for (var tm = 0; tm < teamMembers.length; tm++) {
                            if (teamMembers[tm].id.toLowerCase() === resolvedAgentId) { isMatch = true; break; }
                        }
                    } else if (reportMode === 'global') {
                        if (locationFilter === 'All' || rowLoc.toLowerCase().indexOf(locationFilter.toLowerCase()) !== -1) isMatch = true;
                    }
                } else {
                    // Logging de Fallas/Ambigüedades
                    if (matchCount === 0) Logger.log("[User Mode] Zero matches for Weave user: " + rowUser);
                    if (matchCount > 1) Logger.log("[User Mode] Ambiguous Match (" + matchCount + " agents) for Weave user: " + rowUser);
                    
                    // Si es global, lo conservamos en un "bucket" de errores para que los números generales cuadren
                    if (reportMode === 'global') {
                        if (locationFilter === 'All' || rowLoc.toLowerCase().indexOf(locationFilter.toLowerCase()) !== -1) {
                            isMatch = true;
                            resolvedAgentId = matchCount === 0 ? 'unresolved_' + rowUser.toLowerCase() : 'ambiguous_' + rowUser.toLowerCase();
                            resolvedAgentName = matchCount === 0 ? rowUser + ' (Unresolved)' : rowUser + ' (Ambiguous)';
                        }
                    }
                }

            } else {
                // MODO LEGACY: DEVICE NAME
                if (reportMode === 'employee') {
                    var expectedDevice = getDeviceForDay(deviceLookup, dayKey);
                    if (expectedDevice) {
                        if (rowDevice.toLowerCase() === expectedDevice.toLowerCase()) isMatch = true;
                    } else {
                        var gapKey = email + "_" + dayKey;
                        if (!missingDeviceLogged[gapKey]) { missingDeviceLogged[gapKey] = true; metrics.deviceCoverageGaps.push({ employee: email, day: dayKey }); }
                    }
                } else if (reportMode === 'global') {
                    if (locationFilter === 'All' || rowLoc.toLowerCase().indexOf(locationFilter.toLowerCase()) !== -1) isMatch = true;
                } else if (reportMode === 'teams') {
                    for (var j = 0; j < teamMembers.length; j++) {
                        var tId = teamMembers[j].id;
                        var expectedDevice = getDeviceForDay(deviceLookup[tId], dayKey);
                        if (expectedDevice) {
                            if (rowDevice.toLowerCase() === expectedDevice.toLowerCase()) {
                                isMatch = true; matchedTeamId = tId; break; 
                            }
                        } else {
                            var gapKey = tId + "_" + dayKey;
                            if (!missingDeviceLogged[gapKey]) { missingDeviceLogged[gapKey] = true; metrics.deviceCoverageGaps.push({ employee: teamMembers[j].name || tId, day: dayKey }); }
                        }
                    }
                }

                // Resolución de Identidad basada en Device
                if (isMatch) {
                    if (reportMode === 'teams' && matchedTeamId) {
                        resolvedAgentId = matchedTeamId.toLowerCase();
                        for (var k = 0; k < teamMembers.length; k++) {
                            if (teamMembers[k].id.toLowerCase() === resolvedAgentId) { resolvedAgentName = teamMembers[k].name; break; }
                        }
                    } else if (reportMode === 'global' && globalDeviceMap) {
                        var owner = getOwnerOfDeviceGlobally(globalDeviceMap, rowDevice, dayKey);
                        if (owner) {
                            resolvedAgentId = owner.id.toLowerCase();
                            resolvedAgentName = owner.name;
                        } else {
                            resolvedAgentId = 'unresolved_device';
                            resolvedAgentName = 'Unresolved Device';
                            var gapKey = 'GLOBAL_' + rowDevice.toLowerCase() + '_' + dayKey;
                            if (!missingDeviceLogged[gapKey]) {
                                missingDeviceLogged[gapKey] = true;
                                metrics.deviceCoverageGaps.push({ employee: 'Unknown owner of device "' + rowDevice + '"', day: dayKey });
                            }
                        }
                    } else if (reportMode === 'employee') {
                        resolvedAgentId = email.toLowerCase();
                    }
                }
            }
            // ========================================================
            // FIN MOTOR RESOLUCIÓN IDENTIDAD
            // ========================================================

            if (isMatch) {
              var startMs = rowDate.getTime();
              var endMs = startMs; 
              var dayOfWeek = rowDate.getDay();
              var hour = rowDate.getHours();

              var agentKey = resolvedAgentId;

              if (!metrics.agentDaily[agentKey]) {
                metrics.agentDaily[agentKey] = { sms: {}, callsOut: {}, callsIn: {} };
                metrics.agentDisplay[agentKey] = resolvedAgentName;
              }

              if (reportMode === 'employee') {
                  metrics.matchedEmails[agentKey] = true; 
                  metrics.activeSpans[dayKey] = metrics.activeSpans[dayKey] || { min: startMs, max: startMs };
                  metrics.activeSpans[dayKey].min = Math.min(metrics.activeSpans[dayKey].min, startMs);
                  metrics.activeSpans[dayKey].max = Math.max(metrics.activeSpans[dayKey].max, startMs);
              } else if (reportMode === 'teams' && matchedTeamId) {
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey] = metrics.teamStats[matchedTeamId].activeSpans[dayKey] || { min: startMs, max: startMs };
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey].min = Math.min(metrics.teamStats[matchedTeamId].activeSpans[dayKey].min, startMs);
                  metrics.teamStats[matchedTeamId].activeSpans[dayKey].max = Math.max(metrics.teamStats[matchedTeamId].activeSpans[dayKey].max, startMs);
              }

              metrics.agentVolume[agentKey] = (metrics.agentVolume[agentKey] || 0) + 1;

              var pName = patIdx > -1 && row[patIdx] ? row[patIdx].trim().toLowerCase() : "";
              if (pName) metrics.contactedPatients.names[pName] = true; 

              metrics.calls.total++;
              metrics.calls.daily[dayKey] = (metrics.calls.daily[dayKey] || 0) + 1;
              var duration = durIdx > -1 && row[durIdx] ? parseInt(row[durIdx].trim()) : 0;
              if (!isNaN(duration)) { metrics.calls.duration += duration; endMs += (duration * 1000); }
              
              var cType = cTypeIdx > -1 && row[cTypeIdx] ? row[cTypeIdx].trim().toLowerCase() : "";
              if (cType === 'inbound') {
                  metrics.calls.inbound++;
                  metrics.agentDaily[agentKey].callsIn[dayKey] = (metrics.agentDaily[agentKey].callsIn[dayKey] || 0) + 1;
                  metrics.busiestDay.calls[dayOfWeek]++;
                  metrics.busiestHour.calls[hour]++;
                  
                  var resultText = (resIdx > -1 && row[resIdx]) ? row[resIdx].trim().toLowerCase() : "";
                  if (resultText.indexOf('answered') > -1) metrics.callResults.answered++;
                  else if (resultText.indexOf('missed') > -1) metrics.callResults.missed++;
                  else if (resultText.indexOf('abandoned') > -1) metrics.callResults.abandoned++;
                  else metrics.callResults.other++;
              }
              if (cType === 'outbound') {
                  metrics.calls.outbound++;
                  metrics.agentDaily[agentKey].callsOut[dayKey] = (metrics.agentDaily[agentKey].callsOut[dayKey] || 0) + 1;
              }
              
              if (reportMode === 'teams' && matchedTeamId) {
                metrics.teamStats[matchedTeamId].calls++;
                metrics.teamStats[matchedTeamId].duration += (isNaN(duration) ? 0 : duration);
                if (cType === 'inbound') metrics.teamStats[matchedTeamId].callsIn++;
                if (cType === 'outbound') metrics.teamStats[matchedTeamId].callsOut++;
              }

              if (reportMode === 'employee') timeline.push({ start: startMs, end: endMs });

              var patient = patIdx > -1 && row[patIdx] ? row[patIdx].trim() : "";
              if (patient) {
                metrics.patients[patient] = true;
                metrics.dailyPatients[dayKey] = metrics.dailyPatients[dayKey] || {};
                metrics.dailyPatients[dayKey][patient] = true;

                metrics.calls.dailyPatients[dayKey] = metrics.calls.dailyPatients[dayKey] || {};
                metrics.calls.dailyPatients[dayKey][patient] = true;
                
                if (reportMode === 'teams' && matchedTeamId) {
                  metrics.teamStats[matchedTeamId].dailyPatients[dayKey] = metrics.teamStats[matchedTeamId].dailyPatients[dayKey] || {};
                  metrics.teamStats[matchedTeamId].dailyPatients[dayKey][patient] = true;
                }
              }

              var locName = rowLoc.replace("All Health Medical Group - ", "");
              metrics.locations[locName] = (metrics.locations[locName] || 0) + 1;

              var hr = rowDate.getHours();
              if (hr >= 6 && hr < 12) metrics.hours.morning++;
              else if (hr >= 12 && hr < 17) metrics.hours.afternoon++;
              else metrics.hours.evening++;
            }
          }
        }
      }
    }
  }
}

// Auxiliares (sin cambios)
// Genera pares exactos de { month: "january", year: 2027 } para todos los meses dentro del rango
function getMonthsInRange(s, e) { 
  var m = ["january","february","march","april","may","june","july","august","september","october","november","december"]; 
  var r = [];
  var curr = new Date(s.getFullYear(), s.getMonth(), 1);
  var endMonth = new Date(e.getFullYear(), e.getMonth(), 1);

  while (curr <= endMonth) {
    r.push({ month: m[curr.getMonth()], year: curr.getFullYear() });
    curr.setMonth(curr.getMonth() + 1);
  }
  return r; 
}

// Verifica prefijo, extensión CSV, mes y año (si no tiene año en el nombre, asume 2026 por defecto)
function doesWeaveFileMatchPeriod(fileName, prefix, targetPeriods) {
  if (fileName.indexOf(prefix) === -1) return false;
  var lowerName = fileName.toLowerCase();
  if (lowerName.indexOf(".csv") === -1) return false;

  // Busca un año de 4 dígitos (2020 a 2099) delimitado por _, -, espacio, punto o inicio/fin
  var yearMatch = fileName.match(/(?:^|[_\-\s\.])(20[2-9]\d)(?:$|[_\-\s\.])/);
  var fileYear = yearMatch ? parseInt(yearMatch[1], 10) : 2026; // <-- Por defecto 2026

  for (var i = 0; i < targetPeriods.length; i++) {
    // Coincide el año exacto Y además el nombre contiene el mes correspondiente
    if (targetPeriods[i].year === fileYear && lowerName.indexOf(targetPeriods[i].month) !== -1) {
      return true;
    }
  }
  return false;
}

function compileInsights(m) { var p="Morning (6 AM - 12 PM)", mh=m.hours.morning; if(m.hours.afternoon>mh){p="Afternoon (12 PM - 5 PM)";mh=m.hours.afternoon;} if(m.hours.evening>mh)p="Evening (5 PM onwards)"; return {uniquePatients:Object.keys(m.patients).length, peakTime:p}; }

function calculateGaps(tl, schedule, form) {
  if (tl.length === 0) return [];

  // Obtenemos las reuniones directamente desde la pestaña "Meetings" del Excel
  var EXEMPT_MEETINGS = getExemptMeetingsFromSheet();

  // Internal function to intelligently cut down downtime (lunch or meetings)
  function removeTimeRange(blocks, startMs, endMs) {
    var result = [];
    for (var i = 0; i < blocks.length; i++) {
      var blk = blocks[i];
      if (endMs <= blk.start || startMs >= blk.end) {
        result.push(blk); // No se superponen, queda intacto
      } else {
        if (blk.start < startMs) result.push({ start: blk.start, end: startMs });
        if (blk.end > endMs) result.push({ start: endMs, end: blk.end });
      }
    }
    return result;
  }

  var d = {};
  tl.forEach(function(ix) {
    var dt = new Date(ix.start);
    var ds = (dt.getMonth() + 1) + "/" + dt.getDate() + "/" + dt.getFullYear();
    if (!d[ds]) d[ds] = { rawDate: dt, intervals: [] };
    d[ds].intervals.push(ix);
  });
  var dg = [];

  for (var ds in d) {
    var ixs = d[ds].intervals;
    ixs.sort(function(a, b) { return a.start - b.start; });
    var m = [ixs[0]];
    for (var i = 1; i < ixs.length; i++) {
      var l = m[m.length - 1], c = ixs[i];
      if (c.start <= l.end) l.end = Math.max(l.end, c.end);
      else m.push(c);
    }
    var sd = d[ds].rawDate;
    var dayOfWeek = sd.getDay();
    var isWeekend = (dayOfWeek === 0 || dayOfWeek === 6);
    var shiftS, shiftE, lh;

    if (schedule && schedule[dayOfWeek]) {
      shiftS = schedule[dayOfWeek].start;
      shiftE = schedule[dayOfWeek].end;
      lh = schedule[dayOfWeek].lunchStart;
    } else {
      shiftS = isWeekend ? form.weStart : form.wdStart;
      shiftE = isWeekend ? form.weEnd : form.wdEnd;
      lh = isWeekend ? form.weLunch : form.wdLunch;
    }

    if (shiftS === undefined || shiftS === null || shiftS === "") continue; 

    var b = parseScheduleBounds(shiftS, shiftE, sd, m[0].start, m[m.length - 1].end);
    var dgf = [];
    var minGapThreshold = isWeekend ? 120 : 30; // 2 horas finde, 30 mins semana

    // --- NUEVO MOTOR: BLOQUES ACTIVOS DINÁMICOS ---
    // Empezamos asumiendo que el empleado está activo todo el turno
    var activeBlocks = [ { start: b.start, end: b.end } ];
    
    // 1. Recortar el Almuerzo (Lunch) del bloque activo
    if (lh !== undefined && lh !== null && lh !== "") {
      var lhf = parseFloat(lh); 
      var lunchStartDt = new Date(sd);
      lunchStartDt.setHours(Math.floor(lhf), Math.round((lhf - Math.floor(lhf)) * 60), 0, 0);
      var lunchStartMs = lunchStartDt.getTime();
      var lunchEndMs = lunchStartMs + 3600000; // Almuerzo dura exactamente 1 hora
      activeBlocks = removeTimeRange(activeBlocks, lunchStartMs, lunchEndMs);
    }

    // 2. Recortar las Reuniones (Exempt Meetings) del bloque activo
    for (var mIdx = 0; mIdx < EXEMPT_MEETINGS.length; mIdx++) {
      var meeting = EXEMPT_MEETINGS[mIdx];
      if (meeting.day === dayOfWeek) { 
        var meetStartDt = new Date(sd);
        meetStartDt.setHours(Math.floor(meeting.start), Math.round((meeting.start - Math.floor(meeting.start)) * 60), 0, 0);
        var meetEndDt = new Date(sd);
        meetEndDt.setHours(Math.floor(meeting.end), Math.round((meeting.end - Math.floor(meeting.end)) * 60), 0, 0);
        
        // Extraemos este rango de tiempo para que no genere inactividad
        activeBlocks = removeTimeRange(activeBlocks, meetStartDt.getTime(), meetEndDt.getTime());
      }
    }

    // Evaluamos los gaps reales bloque por bloque
    for (var bIdx = 0; bIdx < activeBlocks.length; bIdx++) {
      var block = activeBlocks[bIdx];
      var cl = block.start; // Reloj actual

      for (var j = 0; j < m.length; j++) {
        var mg = m[j]; 
        
        if (mg.end <= cl) continue; 
        if (mg.start >= block.end) break; 

        if (mg.start > cl) {
          var gapStart = cl;
          var gapEnd = Math.min(mg.start, block.end); 
          var dm = Math.floor((gapEnd - gapStart) / 60000);
          
          if (dm >= minGapThreshold) {
            dgf.push(formatGapObj(gapStart, gapEnd, dm, ""));
          }
        }
        cl = Math.max(cl, Math.min(mg.end, block.end));
      }

      if (block.end > cl) {
        var dm = Math.floor((block.end - cl) / 60000);
        if (dm >= minGapThreshold) {
          dgf.push(formatGapObj(cl, block.end, dm, ""));
        }
      }
    }

    if (dgf.length > 0) dg.push({ rawDateMs: sd.getTime(), date: ds, items: dgf });
  }
  dg.sort(function(a, b) { return a.rawDateMs - b.rawDateMs; });
  return dg;
}

function parseScheduleBounds(s, e, doj, fi, li) {
  if (s === undefined || s === null || s === "" || e === undefined || e === null || e === "") return {start: fi, end: li};
  
  var sf = parseFloat(s);
  var ef = parseFloat(e);
  
  var sd = new Date(doj);
  sd.setHours(Math.floor(sf), Math.round((sf - Math.floor(sf)) * 60), 0, 0);
  
  var ed = new Date(doj);
  ed.setHours(Math.floor(ef), Math.round((ef - Math.floor(ef)) * 60), 0, 0);
  
  return {start: sd.getTime(), end: ed.getTime()};
}
function formatGapObj(s,e,m,t){return{startStr:formatTimeAMPM(new Date(s)),endStr:formatTimeAMPM(new Date(e)),durationStr:formatDurationStr(m)+(t||"")};}
function formatDurationStr(m){if(m<60)return m+" mins";var h=Math.floor(m/60),mi=m%60;return h+"h "+(mi>0?mi+"m":"");}
function calculateDailyStats(doj,t){var d=Object.keys(doj);if(d.length===0)return{avg:0,maxDay:"N/A",maxVal:0,minDay:"N/A",minVal:0};var a=[];for(var k in doj)a.push({date:k,count:doj[k]});a.sort(function(x,y){return y.count-x.count;});return{avg:Math.round(t/d.length),maxDay:a[0].date,maxVal:a[0].count,minDay:a[a.length-1].date,minVal:a[a.length-1].count};}
function formatTimeAMPM(d){var h=d.getHours(),m=d.getMinutes(),a=h>=12?'PM':'AM';h=h%12||12;m=m<10?'0'+m:m;return h+':'+m+' '+a;}

function evaluateAttendance(s,e,schedule,f,cd,sd,c,paDaily){
  var ex=[f.wd_0==='true',f.wd_1==='true',f.wd_2==='true',f.wd_3==='true',f.wd_4==='true',f.wd_5==='true',f.wd_6==='true'],ad={};
  if(c==='calls'||c==='both')for(var d in cd)ad[d]=true;
  if(c==='sms'||c==='both')for(var d in sd)ad[d]=true;
  
  // NUEVO: Agregar días trabajados en Prior Auth al registro de asistencia
  if(paDaily){
    for(var pd in paDaily){
      var pParts = pd.split("-"); // PA viene como YYYY-MM-DD
      var pStr = parseInt(pParts[1],10) + "/" + parseInt(pParts[2],10) + "/" + pParts[0];
      ad[pStr] = true;
    }
  }
  
  var ab=[],ow=[],cu=new Date(s),dn=["Sun","Mon","Tue","Wed","Thu","Fri","Sat"],mn=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  while(cu<=e){
    var dw=cu.getDay();
    var ie = (schedule && schedule[dw]) ? true : ex[dw];
    var ds=(cu.getMonth()+1)+"/"+cu.getDate()+"/"+cu.getFullYear(); 
    var hw=ad[ds]===true, dd=dn[dw]+", "+mn[cu.getMonth()]+" "+cu.getDate();
    if(ie&&!hw)ab.push(dd);
    else if(!ie&&hw)ow.push(dd);
    cu.setDate(cu.getDate()+1);
  }return{
    absences:ab,offDayWork:ow
  };
}

function calculateAvgDailyPatients(dp){var d=Object.keys(dp);if(d.length===0)return 0;var tp=0;for(var k in dp)tp+=Object.keys(dp[k]).length;return Math.round(tp/d.length);}

function runGeminiAnalysis(payload) {
  var statsData = payload.stats; var startDateStr = payload.startDate; var endDateStr = payload.endDate;
  var reportMode = payload.reportMode || 'employee'; var locationName = payload.locationName || 'All';
  var teamMembers = payload.teamMembers || []; var email = statsData.employee; 
  if (!GEMINI_API_KEY || GEMINI_API_KEY === "TU_CLAVE_DE_API_GEMINI_AQUI") return "<b>⚠️ API Key Missing</b>";

  try {
    var startParts = startDateStr.split("-"); var endParts = endDateStr.split("-");
    var startDt = new Date(startParts[0], startParts[1] - 1, startParts[2], 0, 0, 0); var endDt = new Date(endParts[0], endParts[1] - 1, endParts[2], 23, 59, 59);
    var months = getMonthsInRange(startDt, endDt); var conversations = {}; var smsCount = 0;
    var folder = DriveApp.getFolderById(SMS_FOLDER_ID); var files = folder.getFiles();
    while (files.hasNext()) {
      var file = files.next(); var fileName = file.getName();
      if (doesWeaveFileMatchPeriod(fileName, "Weave_SMS_Report", months)) {
        {
          var textData = file.getBlob().getDataAsString("UTF-8"); var csvData;
          try { csvData = Utilities.parseCsv(textData); } catch (e) { try { csvData = Utilities.parseCsv(textData.replace(/"/g, "'")); } catch (e2) { continue; } }
          if (!csvData || csvData.length <= 1) continue;
          var headers = csvData[0].map(function(h) { return h.trim(); });
          var dateIdx = headers.indexOf('Date/ Time'); var userIdx = headers.indexOf('Sender Name'); var patIdx = headers.indexOf('Patient Name'); var typeIdx = headers.indexOf('SMS Type'); var textIdx = headers.indexOf('Sms Text'); var locIdx = headers.indexOf('Location');

          for (var i = 1; i < csvData.length; i++) {
            var row = csvData[i]; if (!row[dateIdx] || !row[patIdx] || !row[textIdx]) continue;
            var rawDateStr = row[dateIdx].trim(); var cleanDateStr = rawDateStr.replace(/\+0000/g, "").replace(/UTC/g, "").trim().replace(" ", "T"); var rowDate = new Date(cleanDateStr + "Z");
            if (rowDate >= startDt && rowDate <= endDt) {
                var rowUser = row[userIdx] ? row[userIdx].trim() : ""; var rowLoc = (locIdx > -1 && row[locIdx]) ? row[locIdx].trim() : ""; var isFromPatient = (row[typeIdx] && row[typeIdx].trim().toLowerCase() === 'inbound'); var isValidForAI = false;
                if (reportMode === 'employee') { if (rowUser.toLowerCase() === email.toLowerCase() || isFromPatient) isValidForAI = true; } 
                else if (reportMode === 'global') { if (locationName === 'All' || rowLoc.toLowerCase().indexOf(locationName.toLowerCase()) !== -1) isValidForAI = true; } 
                else if (reportMode === 'teams') {
                    var cu = rowUser.toLowerCase(); for (var j = 0; j < teamMembers.length; j++) { if (cu === teamMembers[j].id || cu.split("@")[0].replace(/\./g, "") === teamMembers[j].id.replace(/\s+/g, "")) { isValidForAI = true; break; } }
                    if (isFromPatient) isValidForAI = true;
                }
                if (isValidForAI) {
                  var patName = row[patIdx].trim(); if (!conversations[patName]) conversations[patName] = [];
                  var timeStr = rowDate.getHours() + ":" + (rowDate.getMinutes() < 10 ? '0' : '') + rowDate.getMinutes();
                  var speaker = isFromPatient ? "Patient" : (rowUser ? "Agent (" + rowUser.split("@")[0] + ")" : "Agent");
                  conversations[patName].push("[" + timeStr + "] " + speaker + ": " + row[textIdx].trim()); smsCount++;
                }
            }
          }
        }
      }
    }

    // --- NUEVO: CONDICIÓN MODIFICADA ---
    // Ahora permite generar el reporte AI si no hay SMS pero SÍ hay datos de PA
    if (smsCount === 0 && !statsData.paDashboardData) return "<b>Notice:</b> No Weave SMS or PA data found to analyze.";
    
    var conversationLog = ""; 
    if (smsCount > 0) {
        var allPatients = Object.keys(conversations); 
        var shuffledPatients = shuffleArray(allPatients); 
        var selectedPatients = shuffledPatients.slice(0, 40); 
        selectedPatients.forEach(function(p) { conversationLog += "--- Patient: " + p + " ---\n" + conversations[p].join("\n") + "\n\n"; });
    } else {
        conversationLog = "No Weave SMS conversations found for this period.\n\n";
    }
    
    // --- NUEVO: PREPARAR CONTEXTO DE PA PARA LA INTELIGENCIA ARTIFICIAL ---
    var paContext = "";
    var hasPA = statsData.paDashboardData ? true : false;
    
    if (hasPA) {
       var pa = statsData.paDashboardData;
       paContext += "=== PRIOR AUTHORIZATION (PA) METRICS ===\n";
       
       var totalPA = 0;
       for (var k in pa.statusCounts) totalPA += pa.statusCounts[k];
       paContext += "Total PAs Handled: " + totalPA + "\n";
       paContext += "Status Breakdown: Approved: " + (pa.statusCounts["APPROVED"] || 0) + ", Denied: " + (pa.statusCounts["DENIED"] || 0) + ", Complete: " + (pa.statusCounts["COMPLETE"] || 0) + ", In Progress: " + (pa.statusCounts["IN PROGRESS"] || 0) + "\n";
       
       if (pa.uncontactedPatients && pa.uncontactedPatients.length > 0) {
           paContext += "WARNING - Uncontacted PA Patients (No Weave calls/SMS found): " + pa.uncontactedPatients.length + " patients.\n";
       } else {
           paContext += "Good - All PA patients were contacted via Weave.\n";
       }
       
       if (pa.overduePAs && pa.overduePAs.length > 0) {
           paContext += "CRITICAL WARNING - Overdue PAs (Pending > 14 days): " + pa.overduePAs.length + " cases.\n";
           // Limitamos a 10 para no saturar la memoria de la IA en equipos muy grandes
           var maxOverdue = Math.min(10, pa.overduePAs.length);
           for (var x = 0; x < maxOverdue; x++) {
               var op = pa.overduePAs[x];
               paContext += "- " + op.patient + " | " + op.medication + " | " + op.status + " | Since: " + op.date + "\n";
           }
       } else {
           paContext += "Good - No overdue PAs pending.\n";
       }
       paContext += "\n\n";
    }

    // --- NUEVO: INYECTAR CONTEXTO DE PA EN LOS PROMPTS Y PEDIR ANÁLISIS ---
    var prompt = "";

    if (reportMode === 'employee') {
        prompt = "Act as a QA Manager for All Health Medical Group. Audit this specific employee.\n\n" + paContext + "TRANSCRIPTS:\n" + conversationLog + "\nProvide EXACTLY this HTML structure. Do not use Markdown:\n1. <b>Overall Quality:</b> [Score]/10 - [Phrase]<br><br>\n2. <b>Professional Tone:</b> [Score]/10<br><i>Feedback:</i> [Phrase]<br><i>Example:</i> '[Quote]'<br><br>\n3. <b>Clarity & Grammar:</b> [Score]/10<br><i>Feedback:</i> [Phrase]<br><i>Example:</i> '[Quote]'<br><br>\n4. <b>First Contact Resolution:</b> [Score]/10<br><br>\n5. <b>Manager Feedback:</b><br><ul><li>[Point 1]</li></ul>\n6. <b>Recommendations:</b><br><ul><li>[Rec 1]</li></ul>\n";
        
        // Agregar pregunta específica de PA si corresponde
        if (hasPA) {
            prompt += "7. <b>PA Quality & Alerts:</b><br><ul><li>[Analyze PA volume, uncontacted patients, and OVERDUE cases. Specifically remind the employee to update statuses or follow up on overdue cases.]</li></ul>\n";
        }
        
    } else if (reportMode === 'global') {
        prompt = "Act as an Operations Director. Analyze this random sample of recent SMS traffic for: " + locationName + "\n\n" + paContext + "TRANSCRIPTS:\n" + conversationLog + "\nProvide EXACTLY this HTML structure. Do not use Markdown:\n1. <b>Patient Sentiment & Tone:</b> [Positive/Neutral/Negative] - [Brief explanation].<br><br>\n2. <b>Top Contact Drivers:</b><br><ul><li>[Reason 1]</li></ul><br>\n3. <b>Operational Bottlenecks Detected:</b><br><ul><li>[Issue 1]</li></ul><br>\n4. <b>Front Desk Performance (General):</b> [Brief feedback].<br><br>\n5. <b>Actionable Recommendations:</b><br><ul><li>[Rec 1]</li></ul>\n";
    } else if (reportMode === 'teams') {
        prompt = "Act as a Team Performance Supervisor. Evaluate the communication style and effectiveness of this specific team.\n\n" + paContext + "TRANSCRIPTS:\n" + conversationLog + "\nProvide EXACTLY this HTML structure. Do not use Markdown:\n1. <b>Team Synergy & Standardization:</b> [Analysis of whether all members follow similar protocols].<br><br>\n2. <b>Member Spotlights:</b><br><ul><li><b>Top Communicator:</b> [Name] - [Why]</li><li><b>Needs Coaching:</b> [Name] - [Why]</li></ul><br>\n3. <b>Common Mistakes / Areas to Improve:</b><br><ul><li>[Mistake 1]</li></ul><br>\n4. <b>Action Plan for Next Team Meeting:</b><br><ul><li>[Topic 1 to discuss]</li></ul>\n";
        
        // Agregar pregunta específica de PA para el equipo
        if (hasPA) {
            prompt += "5. <b>PA Quality & Alerts:</b><br><ul><li>[Analyze PA volume, uncontacted patients, and OVERDUE cases. Remind the team to work on overdue cases and update the tracker.]</li></ul>\n";
        }
    }

    const apiKey = GEMINI_API_KEY.trim();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`;
    var apiPayload = { "contents": [{ "parts": [{"text": prompt}] }], "generationConfig": { "temperature": 0.3 } };
    var options = { "method": "post", "contentType": "application/json", "payload": JSON.stringify(apiPayload), "muteHttpExceptions": true };
    var response = UrlFetchApp.fetch(url, options);
    var json = JSON.parse(response.getContentText());
    if (json.error) return "<b>API Error:</b> " + json.error.message;
    return json.candidates[0].content.parts[0].text;
  } catch (e) { return "<b>Critical AI Error:</b> " + e.message; }
}

function shuffleArray(array) { 
  for (var i = array.length - 1; i > 0; i--) { 
    var j = Math.floor(Math.random() * (i + 1)); 
    var temp = array[i]; array[i] = array[j]; array[j] = temp; 
  } 
  return array; 
}

// --- NUEVO MÓDULO: INTEGRACIÓN CON HR SPREADSHEET ---
function getEmployeeProfile(email) {
  if (!email) return null;
  
  try {
    var SHEET_NAME = 'Data';
    var data = getSheetDataCached(SHEET_NAME);
    if (!data) return null;
    
    // Empezamos en 1 asumiendo que la fila 0 son los títulos (Team, Email, Name, Device Name, Mon, Tue...)
    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][1]).trim().toLowerCase(); // Columna B (1)
      
      if (rowEmail === email.toLowerCase()) {
        return {
          team: data[i][0] ? String(data[i][0]).trim() : "Unassigned", // Columna A
          name: data[i][2] ? String(data[i][2]).trim() : email,        // Columna C
          deviceName: data[i][3] ? String(data[i][3]).trim() : null,   // Columna D (NUEVO: Device Name)
          schedule: {
            1: parseShiftString(data[i][4]), // E: Lunes (Índice +1)
            2: parseShiftString(data[i][5]), // F: Martes (Índice +1)
            3: parseShiftString(data[i][6]), // G: Miércoles (Índice +1)
            4: parseShiftString(data[i][7]), // H: Jueves (Índice +1)
            5: parseShiftString(data[i][8]), // I: Viernes (Índice +1)
            6: parseShiftString(data[i][9]), // J: Sábado (Índice +1)
            0: parseShiftString(data[i][10]) // K: Domingo (Índice +1)
          }
        };
      }
    }
  } catch (e) {
    Logger.log("Error leyendo Spreadsheet: " + e.message);
  }
  
  return null; // Retorna null si no lo encuentra (falla elegantemente)
}

// --- NUEVO MÓDULO: BÚSQUEDA DE DISPOSITIVOS TEMPORALES EN 'EXTENSIONS' ---
function lookupExtensionDevicesInRange(employeeName, startDate, endDate) {
  var deviceMap = {};
  if (!employeeName) return deviceMap;
  
  try {
    var data = getSheetDataCached('Extensions');
    if (!data || data.length < 2) return deviceMap;
    
    var headers = data[0].map(function(h) { return h.toString().toLowerCase().trim(); });
    var dateIdx = headers.indexOf('date');
    var empIdx = headers.indexOf('employee');
    var deviceIdx = headers.indexOf('device name');
    var officeIdx = headers.indexOf('office');
    var positionIdx = headers.indexOf('position');
    
    if (dateIdx === -1 || empIdx === -1 || deviceIdx === -1) {
      return deviceMap; 
    }
    
    var searchName = String(employeeName).trim().toLowerCase();
    
    var startOnly = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate(), 0, 0, 0).getTime();
    var endOnly = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate(), 23, 59, 59).getTime();
    
    for (var i = 1; i < data.length; i++) {
      var rowDateVal = data[i][dateIdx];
      if (!rowDateVal) continue;
      
      var strVal = String(rowDateVal).trim();
      var rowDate = null;
      
      // 🛡️ PARSEO SEGURO DE TEXTO PURO (Destruye cualquier interferencia de zona horaria)
      if (strVal.indexOf("/") !== -1) {
        // Formato visual de Sheets: "8/12/2026" o "08/12/2026"
        var parts = strVal.split("/");
        if (parts.length === 3) {
            // Fijamos la hora artificialmente a las 12 PM para evitar bordes de medianoche
            rowDate = new Date(parseInt(parts[2], 10), parseInt(parts[0], 10) - 1, parseInt(parts[1], 10), 12, 0, 0);
        }
      } else if (strVal.indexOf("-") !== -1) {
        // Por si se filtra un formato ISO: "2026-08-12"
        var parts = strVal.split("-");
        if (parts.length >= 3) {
            rowDate = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2].substring(0,2), 10), 12, 0, 0);
        }
      }
      
      if (!rowDate || isNaN(rowDate.getTime())) continue;
      
      var rowMs = rowDate.getTime();
      
      if (rowMs >= startOnly && rowMs <= endOnly) {
        var rowEmpName = String(data[i][empIdx]).trim().toLowerCase();
        if (!rowEmpName) continue;
        
        if (rowEmpName === searchName || searchName.indexOf(rowEmpName) !== -1 || rowEmpName.indexOf(searchName) !== -1) {
           var dayKey = (rowDate.getMonth() + 1) + "/" + rowDate.getDate() + "/" + rowDate.getFullYear();
           var deviceName = String(data[i][deviceIdx]).trim();
           
           if (deviceName) {
             var officeVal = (officeIdx !== -1 && data[i][officeIdx]) ? String(data[i][officeIdx]).trim() : "N/A";
             var positionVal = (positionIdx !== -1 && data[i][positionIdx]) ? String(data[i][positionIdx]).trim() : "N/A";
             
             deviceMap[dayKey] = {
               device: deviceName,
               office: officeVal,
               role: positionVal
             };
           }
        }
      }
    }
  } catch(e) {
    Logger.log("Error reading Extensions sheet: " + e.message);
  }
  
  return deviceMap;
}

// --- LÓGICA DE RESOLUCIÓN DE DISPOSITIVO (STATIC VS BY DATE) ---
function buildDeviceLookup(employeeId, employeeName, startDate, endDate) {
  var profile = getEmployeeProfile(employeeId);
  
  if (profile && profile.deviceName) {
    return { mode: 'static', device: profile.deviceName };
  }
  
  // Preferimos el nombre real de la hoja Data si el perfil existe (aunque no tenga device fijo).
  var searchName = (profile && profile.name) ? profile.name : employeeName;
  var byDate = lookupExtensionDevicesInRange(searchName, startDate, endDate);
  if (byDate && Object.keys(byDate).length > 0) {
    return { mode: 'byDate', map: byDate };
  }
  
  return { mode: 'none' };
}

function getDeviceForDay(lookup, dayKey) {
  if (!lookup) return null;
  if (lookup.mode === 'static') return lookup.device;
  // NUEVO: extraemos solo el string .device del objeto
  if (lookup.mode === 'byDate') return lookup.map[dayKey] ? lookup.map[dayKey].device : null; 
  return null;
}

// Convierte "8 AM - 8 PM (1 PM)" a {start: 8, end: 20, lunchStart: 13, lunchEnd: 14}
function parseShiftString(shiftStr) {
  if (!shiftStr) return null;
  var str = String(shiftStr).trim().toUpperCase();
  if (str === "" || str === "OFF") return null;

  try {
    // Separa el shift principal del lunch que está entre paréntesis
    var parts = str.split("(");
    var shiftParts = parts[0].split("-");
    
    var startHour = convertTo24H(shiftParts[0]);
    var endHour = convertTo24H(shiftParts[1]);
    
    var lunchStart = null;
    var lunchEnd = null;
    
    if (parts.length > 1) {
      var lunchStr = parts[1].replace(")", "");
      lunchStart = convertTo24H(lunchStr);
      lunchEnd = lunchStart + 1; // Asumimos 1 hora de lunch
    }

    return {
      start: startHour,
      end: endHour,
      lunchStart: lunchStart,
      lunchEnd: lunchEnd
    };
  } catch(e) {
    return null; // Si el formato está mal escrito, lo ignora
  }
}

// Función auxiliar para pasar de "8 AM" a 8, o "1:30 PM" a 13.5
function convertTo24H(timeStr) {
  if (!timeStr) return 0;
  // Este Regex nuevo captura opcionalmente los minutos después de los dos puntos
  var match = timeStr.match(/(\d+)(?::(\d+))?\s*(AM|PM)/i);
  if (!match) return 0;
  
  var hour = parseInt(match[1], 10);
  var minutes = match[2] ? parseInt(match[2], 10) : 0;
  var ampm = match[3].toUpperCase();
  
  if (ampm === "PM" && hour < 12) hour += 12;
  if (ampm === "AM" && hour === 12) hour = 0; // Midnight
  
  // Retornamos el número en formato decimal (Ej: 1:30 PM = 13.5)
  return hour + (minutes / 60); 
}

// --- NUEVO MÓDULO: CALL LOG METRICS ---
function getCallLogMetrics(employeeName) {
  if (!employeeName) return null;
  
  try {
    // CAMBIA "Sheet1" por el nombre real de la pestaña en tu Excel de Call Logs
    var sheet = SpreadsheetApp.openById(CALL_LOG_SHEET_ID).getSheetByName("Phone/Weave Ev"); 
    var data = sheet.getDataRange().getValues();
    var searchName = String(employeeName).trim().toLowerCase();

    // Empezamos en 1 asumiendo que la fila 0 son los títulos
    for (var i = 1; i < data.length; i++) {
      var rowName = String(data[i][0]).trim().toLowerCase(); // Columna A
      
      // Búsqueda flexible (por si en un lado dice "Chanielle Walters" y en el otro solo "Chanielle")
      if (rowName === searchName || searchName.indexOf(rowName) !== -1 || rowName.indexOf(searchName) !== -1) {
        // Procesamos y redondeamos los datos antes de enviarlos
        var fVal = data[i][5]; // Rolling Avg
        var gVal = data[i][6]; // Last Week
        var hVal = data[i][7]; // Perf Change
        var lVal = data[i][11]; // Efficiency

        // Redondeo sin decimales (Average y Last Week)
        var rollingAvg = (fVal !== "" && !isNaN(fVal)) ? Math.round(Number(fVal)) : (fVal || "N/A");
        var lastWeek = (gVal !== "" && !isNaN(gVal)) ? Math.round(Number(gVal)) : (gVal || "N/A");
        
        // Efficiency: Sin decimales
        var efficiency = (lVal !== "" && !isNaN(lVal)) ? Math.round(Number(lVal)) : (lVal || "N/A");

        // Performance Change: 2 decimales y símbolo %
        var perfChange = "N/A";
        if (hVal !== "") {
          if (!isNaN(hVal)) {
            var numH = Number(hVal);
            // Si en Google Sheets está en formato %, llega como decimal (ej. 0.15). Lo multiplicamos.
            // (Si en tu Excel es un número puro como "15", simplemente bórra el "* 100")
            if (Math.abs(numH) < 2) numH = numH * 100; 
            perfChange = numH.toFixed(2) + "%";
          } else {
            perfChange = hVal; // Por si la celda ya es un texto como "15%"
          }
        }

        return {
          rollingAvg: rollingAvg,
          lastWeek: lastWeek,
          perfChange: perfChange,
          efficiency: efficiency
        };
      }
    }
  } catch (e) {
    Logger.log("Error leyendo Call Logs: " + e.message);
  }
  
  return null;
}

// --- NUEVO MÓDULO: GUARDADO DE PDF EN DRIVE (POR MES/AÑO) ---
function createPdfInDrive(htmlContent, fileName, targetDateStr, teamName) {
  try {
    // 1. Decidir qué carpeta padre usar
    var isPA = teamName && (teamName.toLowerCase().includes('pa') || teamName.toLowerCase().includes('prior auth'));
    var parentFolderId = isPA ? PA_REPORTS_PARENT_FOLDER_ID : REPORTS_PARENT_FOLDER_ID;
    
    if (!parentFolderId) {
      throw new Error("Parent Folder ID for " + (isPA ? "PA" : "VA") + " is not configured.");
    }

    // 2. Convertir el HTML a un documento PDF
    var blob = Utilities.newBlob(htmlContent, MimeType.HTML).getAs(MimeType.PDF);
    blob.setName(fileName);
    
    // 3. Extraer Mes y Año para la subcarpeta (Ej: "May 2026")
    var monthNames = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    var dateParts = targetDateStr.split("-");
    var year = dateParts[0];
    var monthIndex = parseInt(dateParts[1], 10) - 1;
    var folderMonthYear = monthNames[monthIndex] + " " + year; 
    
    // 4. Conectar a la carpeta padre correspondiente
    var parentFolder = DriveApp.getFolderById(parentFolderId);
    
    // 5. Buscar o crear la subcarpeta del mes
    var subFolders = parentFolder.getFoldersByName(folderMonthYear);
    var targetFolder;
    if (subFolders.hasNext()) {
      targetFolder = subFolders.next();
    } else {
      targetFolder = parentFolder.createFolder(folderMonthYear);
    }
    
    // 6. Guardar el archivo
    var file = targetFolder.createFile(blob);
    return file.getUrl();
    
  } catch (e) {
    throw new Error("Error saving PDF to Drive: " + e.message);
  }
}

function findEmployeeByFuzzyName(key) {
  if (!key) return null;
  var teamsDb = getTeamsFromSheet();
  if (!teamsDb || teamsDb.status !== "success" || !teamsDb.data) return null;
  
  var searchKey = key.toLowerCase();
  for (var teamName in teamsDb.data) {
    var members = teamsDb.data[teamName];
    for (var i = 0; i < members.length; i++) {
      var member = members[i];
      var memberName = (member.name || "").toLowerCase();
      if (memberName && (searchKey.indexOf(memberName) !== -1 || memberName.indexOf(searchKey) !== -1)) {
        return {
          team: teamName,
          name: member.name,
          matchedEmail: member.id
        };
      }
    }
  }
  return null;
}

function resolveAgentProfile(agentKey, displayFallback) {
  var profile = null;
  
  if (agentKey && agentKey.indexOf("@") !== -1) {
    profile = getEmployeeProfile(agentKey);
  }
  
  if (!profile) {
    var fuzzy = findEmployeeByFuzzyName(agentKey);
    if (fuzzy) {
      profile = getEmployeeProfile(fuzzy.matchedEmail);
      if (!profile) {
        profile = {
          team: fuzzy.team,
          name: fuzzy.name
        };
      }
    }
  }
  
  return {
    team: (profile && profile.team) ? profile.team : "Unassigned",
    name: (profile && profile.name) ? profile.name : displayFallback,
    inDatabase: (profile !== null) // <-- NUEVO: Detecta si realmente existe en el Excel
  };
}

function buildEmployeeAverages(metrics, channel) {
  var result = [];
  if (!metrics || !metrics.agentDaily) return result;
  
  var includeSms = (channel === 'sms' || channel === 'both');
  var includeCalls = (channel === 'calls' || channel === 'both');
  
  // 1. Agrupamos los datos por Empleado Oficial para fusionar identidades divididas
  var mergedAgents = {};
  
  for (var clave in metrics.agentDaily) {
    if (isExcludedAgent(clave)) continue;

    var displayFallback = (metrics.agentDisplay && metrics.agentDisplay[clave]) ? metrics.agentDisplay[clave] : clave;
    var profile = resolveAgentProfile(clave, displayFallback);
    
    if (!profile.inDatabase) continue;

    var empName = profile.name;
    
    // Si es la primera vez que vemos a este empleado, le creamos su contenedor
    if (!mergedAgents[empName]) {
        mergedAgents[empName] = {
            team: profile.team,
            employee: empName,
            daysMap: {},
            totalSms: 0,
            totalCallsOut: 0,
            totalCallsIn: 0
        };
    }

    var agentData = metrics.agentDaily[clave];
    
    // Sumamos los SMS de esta clave al total del empleado
    if (includeSms && agentData.sms) {
      for (var day in agentData.sms) {
        mergedAgents[empName].daysMap[day] = true;
        mergedAgents[empName].totalSms += agentData.sms[day] || 0;
      }
    }
    
    // Sumamos las Llamadas de esta clave al total del empleado
    if (includeCalls) {
      if (agentData.callsOut) {
        for (var day in agentData.callsOut) {
          mergedAgents[empName].daysMap[day] = true;
          mergedAgents[empName].totalCallsOut += agentData.callsOut[day] || 0;
        }
      }
      if (agentData.callsIn) {
        for (var day in agentData.callsIn) {
          mergedAgents[empName].daysMap[day] = true;
          mergedAgents[empName].totalCallsIn += agentData.callsIn[day] || 0;
        }
      }
    }
  }
  
  // 2. Ahora calculamos los promedios sobre los datos ya unificados
  for (var agent in mergedAgents) {
    var data = mergedAgents[agent];
    var activeDays = Object.keys(data.daysMap).length;
    
    if (activeDays === 0) continue;
    
    var totalRecords = data.totalSms + data.totalCallsOut + data.totalCallsIn;
    
    var avgSms = includeSms ? Math.round((data.totalSms / activeDays) * 10) / 10 : null;
    var avgCallsOut = includeCalls ? Math.round((data.totalCallsOut / activeDays) * 10) / 10 : null;
    var avgCallsIn = includeCalls ? Math.round((data.totalCallsIn / activeDays) * 10) / 10 : null;
    
    result.push({
      team: data.team,
      employee: data.employee,
      totalRecords: totalRecords,
      activeDays: activeDays,
      avgSms: avgSms,
      avgCallsOut: avgCallsOut,
      avgCallsIn: avgCallsIn
    });
  }
  
  result.sort(function(a, b) {
    // Ordenar de mayor a menor por el total de registros (Llamadas + SMS)
    return b.totalRecords - a.totalRecords;
  });
  
  return result;
}

// --- PERSISTENT CACHE TO PREVENT GOOGLE SHEETS TIMEOUTS ---
var GLOBAL_SHEET_CACHE = {}; // Execution-level memory

function getSheetDataCached(sheetName) {
  if (GLOBAL_SHEET_CACHE[sheetName]) {
    return GLOBAL_SHEET_CACHE[sheetName];
  }

  var cache = CacheService.getScriptCache();
  var cacheKey = 'ahmg_sheet_cache_' + sheetName;
  var cachedData = cache.get(cacheKey);

  if (cachedData) {
    try {
      var parsedData = JSON.parse(cachedData);
      GLOBAL_SHEET_CACHE[sheetName] = parsedData; 
      return parsedData;
    } catch (e) {}
  }

  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
  if (sheet) {
    // 🚀 LA MAGIA ESTÁ AQUÍ: Usamos getDisplayValues() para leer puro texto literal
    var data = sheet.getDataRange().getDisplayValues();
    GLOBAL_SHEET_CACHE[sheetName] = data; 
    
    try {
      var jsonString = JSON.stringify(data);
      if (jsonString.length < 100000) {
        cache.put(cacheKey, jsonString, 1800); 
      }
    } catch (e) {
      Logger.log("Warning: Could not save " + sheetName + " to persistent cache: " + e.message);
    }
    
    return data;
  }
  
  return null;
}

// --- NUEVO: LIMPIEZA MANUAL DEL CACHÉ DESDE LA UI ---
function clearPersistentCache() {
  var cache = CacheService.getScriptCache();
  
  // Limpiar las llaves específicas que creamos
  cache.remove('ahmg_sheet_cache_Data');
  cache.remove('ahmg_sheet_cache_Extensions');
  cache.remove('ahmg_sheet_cache_Meetings');
  
  // Vaciar la memoria de la ejecución actual
  GLOBAL_SHEET_CACHE = {}; 
  
  return true;
}

// --- NUEVO: MOTOR DE MAPEO GLOBAL DE DISPOSITIVOS ---
function buildGlobalDeviceLookupMap(startDate, endDate) {
  var map = { static: {}, dynamic: {} };
  
  // 1. Devices fijos (Data)
  var teamsDb = getTeamsFromSheet();
  if (teamsDb && teamsDb.status === 'success' && teamsDb.data) {
    for (var t in teamsDb.data) {
      var members = teamsDb.data[t];
      for (var i = 0; i < members.length; i++) {
        var m = members[i];
        if (m.deviceName) {
          map.static[m.deviceName.toLowerCase()] = { id: m.id, name: m.name, team: t };
        }
      }
    }
  }
  
  // 2. Devices dinámicos (Extensions)
  var extData = getSheetDataCached('Extensions');
  if (extData && extData.length >= 2) {
    var headers = extData[0].map(function(h) { return h.toString().toLowerCase().trim(); });
    var dateIdx = headers.indexOf('date');
    var empIdx = headers.indexOf('employee');
    var deviceIdx = headers.indexOf('device name');
    
    if (dateIdx !== -1 && empIdx !== -1 && deviceIdx !== -1) {
      var startOnly = new Date(startDate.getFullYear(), startDate.getMonth(), startDate.getDate(), 0, 0, 0).getTime();
      var endOnly = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate(), 23, 59, 59).getTime();
      
      for (var i = 1; i < extData.length; i++) {
        var strVal = String(extData[i][dateIdx]).trim();
        var rowDate = null;
        if (strVal.indexOf("/") !== -1) {
          var parts = strVal.split("/");
          if (parts.length === 3) rowDate = new Date(parseInt(parts[2], 10), parseInt(parts[0], 10) - 1, parseInt(parts[1], 10), 12, 0, 0);
        } else if (strVal.indexOf("-") !== -1) {
          var parts = strVal.split("-");
          if (parts.length >= 3) rowDate = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2].substring(0,2), 10), 12, 0, 0);
        }
        if (!rowDate || isNaN(rowDate.getTime())) continue;
        var rowMs = rowDate.getTime();
        
        if (rowMs >= startOnly && rowMs <= endOnly) {
          var rowEmpName = String(extData[i][empIdx]).trim();
          var rowDevice = String(extData[i][deviceIdx]).trim().toLowerCase();
          if (rowEmpName && rowDevice) {
            var fuzzy = findEmployeeByFuzzyName(rowEmpName);
            if (fuzzy) {
              var dayKey = (rowDate.getMonth() + 1) + "/" + rowDate.getDate() + "/" + rowDate.getFullYear();
              if (!map.dynamic[dayKey]) map.dynamic[dayKey] = {};
              map.dynamic[dayKey][rowDevice] = { id: fuzzy.matchedEmail, name: fuzzy.name, team: fuzzy.team };
            }
          }
        }
      }
    }
  }
  return map;
}

function getOwnerOfDeviceGlobally(globalMap, deviceName, dayKey) {
  if (!deviceName || !globalMap) return null;
  var d = String(deviceName).trim().toLowerCase();
  if (globalMap.dynamic[dayKey] && globalMap.dynamic[dayKey][d]) {
    return globalMap.dynamic[dayKey][d];
  }
  if (globalMap.static[d]) {
    return globalMap.static[d];
  }
  return null;
}

// --- NUEVO: LEER REUNIONES DESDE GOOGLE SHEETS ---
function getExemptMeetingsFromSheet() {
  var meetings = [];
  try {
    var data = getSheetDataCached('Meetings');
    if (!data || data.length < 2) return meetings;
    
    // Mapeo para entender los días de la semana
    var dayMap = {
      "sunday": 0, "monday": 1, "tuesday": 2, "wednesday": 3,
      "thursday": 4, "friday": 5, "saturday": 6
    };
    
    for (var i = 1; i < data.length; i++) {
      var dayStr = String(data[i][0]).trim().toLowerCase();
      var startStr = String(data[i][1]).trim();
      var endStr = String(data[i][2]).trim();
      
      // Validamos que la fila tenga datos y el día exista
      if (dayStr && startStr && endStr && dayMap[dayStr] !== undefined) {
        var startVal = convertTo24H(startStr);
        var endVal = convertTo24H(endStr);
        
        meetings.push({
          day: dayMap[dayStr],
          start: startVal,
          end: endVal
        });
      }
    }
  } catch (e) {
    Logger.log("Error leyendo la hoja Meetings: " + e.message);
  }
  return meetings;
}