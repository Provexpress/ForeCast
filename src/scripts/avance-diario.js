// ============================================================================
// MÓDULO DE AVANCE DIARIO DE CUOTA Y UTILIDAD COMERCIAL (FORECAST 2026)
// Consume la API de Utilidad Comercial con soporte dinámico para cualquier mes
// ============================================================================

(function () {
  window.API_UTILIDAD_DATA = [];
  window.API_UTILIDAD_MESES = {};

  
  
  // Función para realizar consulta EN VIVO a través del Proxy local o Vercel Serverless sin CORS/Mixed Content
  async function fetchLiveUtilidadFromApi(fechaInicial, fechaFinal) {
    const endpoints = [
      `http://localhost:5001/api/utilidad?fechaInicial=${fechaInicial}&fechaFinal=${fechaFinal}`,
      `/api/utilidad?fechaInicial=${fechaInicial}&fechaFinal=${fechaFinal}`,
      `https://tableros-area-financiera.vercel.app/api/utilidad?fechaInicial=${fechaInicial}&fechaFinal=${fechaFinal}`
    ];

    for (const ep of endpoints) {
      try {
        const resp = await fetch(ep, { cache: "no-store" });
        if (resp.ok) {
          const data = await resp.json().catch(() => null);
          if (data && (data.response || data.ok)) {
            const rows = data.response || [];
            if (rows.length > 0) {
              console.log(`⚡ [API UTILIDAD EN VIVO via ${ep}] Exitosa:`, rows.length, "vendedores");
              return rows;
            }
          }
        }
      } catch (e) {}
    }

    try {
      // 2. Intentar petición directa por si el navegador lo permite
      const authResp = await fetch("http://152.200.146.226:50010/api/getKey", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ username: "powerbi", password: "3xpress#2025" })
      });
      
      if (!authResp.ok) return null;
      const authData = await authResp.json();
      const token = authData.token || authData.access_token;
      if (!token) return null;

      const dataResp = await fetch("http://152.200.146.226:50010/consultas/api/consultaUtilidadComercialesDashboardPBI", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": "Bearer " + token
        },
        body: JSON.stringify({
          Fecha_Inicial: fechaInicial,
          Fecha_Final: fechaFinal,
          Tipo_Utilidad: "venta"
        })
      });

      if (!dataResp.ok) return null;
      const resultData = await dataResp.json();
      return resultData.response || [];
    } catch (e) {
      return null;
    }
  }

  // 1. Cargar datos de la API de Utilidad en el cliente (Carga cache completo de meses + refresca en vivo)
  async function loadApiUtilidadCache() {
    try {
      // 1.1 Cargar cache completo de respaldo primero para disponer de todos los meses de inmediato
      const cachePath = 'src/data/api-utilidad-cache.json?v=' + Date.now();
      try {
        const resp = await fetch(cachePath);
        if (resp.ok) {
          const data = await resp.json();
          window.API_UTILIDAD_DATA = data.vendedores || [];
          window.API_UTILIDAD_MESES = Object.assign({}, data.meses || {}, window.API_UTILIDAD_MESES || {});
          console.log('✅ Base de datos de API cargada en ForeCast con', Object.keys(window.API_UTILIDAD_MESES).length, 'meses');
        }
      } catch (cacheErr) {
        console.warn('⚠️ No se pudo cargar cache estático de API:', cacheErr.message);
      }

      // 1.2 Refrescar datos EN VIVO del mes actual
      const now = new Date();
      const year = now.getFullYear();
      const month = String(now.getMonth() + 1).padStart(2, "0");
      const day = String(now.getDate()).padStart(2, "0");
      const curMonthKey = `${year}-${month}`;
      const fechaInicial = `${curMonthKey}-01`;
      const fechaFinal = `${year}-${month}-${day}`;

      const liveRows = await fetchLiveUtilidadFromApi(fechaInicial, fechaFinal);
      if (liveRows && liveRows.length) {
        window.API_UTILIDAD_DATA = liveRows;
        if (!window.API_UTILIDAD_MESES) window.API_UTILIDAD_MESES = {};
        window.API_UTILIDAD_MESES[curMonthKey] = {
          fechaInicial,
          fechaFinal,
          totalVendedores: liveRows.length,
          vendedores: liveRows
        };
        console.log('⚡ Conexión EN VIVO a la API de Power BI establecida exitosamente:', liveRows.length, 'registros para', curMonthKey);
      }

      if (typeof window.refreshAvanceDiarioViews === 'function') {
        window.refreshAvanceDiarioViews();
      }
    } catch (e) {
      console.warn('⚠️ Error al cargar datos de API Utilidad:', e.message);
    }
  }

  // Permite consultar bajo demanda los datos en vivo de cualquier mes
  window.fetchUtilidadForMonth = async function (monthKey, forceReload) {
    if (!monthKey || !/^\d{4}-\d{2}$/.test(monthKey)) return;
    if (!forceReload && window.API_UTILIDAD_MESES && window.API_UTILIDAD_MESES[monthKey] && window.API_UTILIDAD_MESES[monthKey].vendedores) {
      return window.API_UTILIDAD_MESES[monthKey].vendedores;
    }

    try {
      const parts = monthKey.split('-');
      const y = parseInt(parts[0], 10);
      const m = parseInt(parts[1], 10);
      const lastDay = new Date(y, m, 0).getDate();
      const now = new Date();
      const isCurrentMonth = (now.getFullYear() === y && (now.getMonth() + 1) === m);
      const endDay = isCurrentMonth ? Math.min(now.getDate(), lastDay) : lastDay;
      const fechaInicial = `${monthKey}-01`;
      const fechaFinal = `${monthKey}-${String(endDay).padStart(2, '0')}`;

      const rows = await fetchLiveUtilidadFromApi(fechaInicial, fechaFinal);
      if (rows && rows.length) {
        if (!window.API_UTILIDAD_MESES) window.API_UTILIDAD_MESES = {};
        window.API_UTILIDAD_MESES[monthKey] = {
          fechaInicial,
          fechaFinal,
          totalVendedores: rows.length,
          vendedores: rows
        };
        if (typeof window.refreshAvanceDiarioViews === 'function') {
          window.refreshAvanceDiarioViews();
        }
        return rows;
      }
    } catch (e) {
      console.warn(`⚠️ Error al consultar datos en vivo para ${monthKey}:`, e.message);
    }
  };

  const API_NAME_ALIASES = {
    "johanna mojica": "Jasbleidy Johana Mojica",
    "jasbleidy mojica": "Jasbleidy Johana Mojica",
    "jasbleidy johana mojica": "Jasbleidy Johana Mojica",
    "johana mojica": "Jasbleidy Johana Mojica",
    
    "yovanny herrera": "Jair Yovanny Herrea",
    "jair yovanny herrera": "Jair Yovanny Herrea",
    "jair yovanny herrea": "Jair Yovanny Herrea",
    
    "rosmira rojas": "Rosmira Rojas Puentes",
    "mario reyes": "Mario Reyes Gutierrez",
    "wilson sanchez": "Wilson Fernando Sanchez Monroy",
    "maria eugenia cruz": "Maria Eugenia Cruz Herrera",
    "javier cortes": "Javier Antonio Cortes Murcia",
    "rosa mendoza": "Rosa Maria Mendoza Mendoza",
    "mariela ramirez": "Mariela Ramírez Castro",
    "jenny gonzalez": "Jenny Alexandra Gonzalez Buitrago",
    "julieth galindo": "Julieth Milena Galindo Fino",
    "angela torres": "Angela Rocio Torres Matallana",
    "yurany andrea vargas": "Yurany Andrea Vargas Soler",
    "andrea vargas": "Yurany Andrea Vargas Soler",
    "alejandra velasquez": "Maria Alejandra Velásquez Espinosa",
    "fernando quinonez": "Fernando Alberto Quiñonez",
    "fernando alberto quinonez": "Fernando Alberto Quiñonez",
    "johanna jaime": "Johanna Jaime Murcia",
    "johanna jaime murcia": "Johanna Jaime Murcia",
    "dayana chala": "Dayana Marcela Chala Rodríguez",
    "cesar cespedes": "Cesar Augusto Cespedes Sabroso",
    "daniel galindo": "Daniel Galindo Giron",
    "gina garcia": "Gina Paola Garcia Quito",
    "karent carrillo": "Karent Carrillo Marin",
    "lington linares": "Lington Linares Linares",
    "angelica alvarez": "Maria Angelica Alvarez Morales",
    "andres pena": "Freddy Andres Peña Sanchez",
    "freddy pena": "Freddy Andres Peña Sanchez",
    "tatiana parra": "Angie Tatiana Parra Durán",
    "claudia triana": "Claudia Patricia Triana Olaya",
    "dilma cuesta": "Dilma Constanza Cuesta Rubiano",
    "juan martinez": "Juan David Martínez Pedraza",
    "astrid jimenez": "Leidy Astrid Jimenez Ossa",
    "maria paola briceno": "Maria Paola Briceño Muñoz",
    "paola briceno": "Maria Paola Briceño Muñoz",
    "dafne ruiz": "Dafne Lizeth Ruiz Bernal",
    "jessica valencia": "Jessica Lorena Valencia Isaza",
    "lorena valencia": "Jessica Lorena Valencia Isaza",
    "jhonatan acevedo": "Jhonatan Steven Acevedo Fonseca",
    "steven acevedo": "Jhonatan Steven Acevedo Fonseca",
    "camilo hernandez": "Jhonatan Camilo Hernandez Martinez",
    "yeison urrego": "Yeison Alonso Urrego Cortes",
    "diana castro": "Diana Catalina Castro Castro",
    "deisy mogollon": "Deisy Mogollón Gamboa",
    "deisy mogollon gamboa": "Deisy Mogollón Gamboa",
    "adriana cucaita": "Adriana Cucaita Bonilla",
    "adriana cucaita bonilla": "Adriana Cucaita Bonilla"
  };

  function normalizeName(str) {
    return String(str || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim();
  }

  function findExecutiveInList(ejName, list) {
    if (!list || !list.length) return null;
    const normInput = normalizeName(ejName);
    const aliasTarget = API_NAME_ALIASES[normInput] ? normalizeName(API_NAME_ALIASES[normInput]) : null;

    // 1. Buscar por Alias explícito
    let found = aliasTarget ? list.find(r => normalizeName(r.Descripcion) === aliasTarget) : null;

    // 2. Buscar por coincidencia exacta de nombre limpio
    if (!found) {
      found = list.find(r => normalizeName(r.Descripcion) === normInput);
    }

    // 3. Buscar por puntuación de tokens
    if (!found) {
      const tokens = normInput.split(/\s+/).filter(t => t.length > 2);
      let bestMatch = null;
      let maxScore = 0;

      list.forEach(r => {
        const normApi = normalizeName(r.Descripcion);
        const apiTokens = normApi.split(/\s+/).filter(t => t.length > 2);
        
        let score = 0;
        tokens.forEach(t => {
          if (apiTokens.includes(t)) score += 2;
          else if (normApi.includes(t)) score += 1;
        });

        if (normApi.includes(normInput) || normInput.includes(normApi)) score += 3;

        if (score > maxScore) {
          maxScore = score;
          bestMatch = r;
        }
      });

      if (maxScore >= 2) found = bestMatch;
    }

    return found;
  }

  // 2. Extraer Utilidad de la API para un Ejecutivo Comercial según el mes seleccionado
  window.getApiUtilidadForEjecutivo = function (ejName, selectedMonthKey) {
    if (selectedMonthKey) {
      if (window.API_UTILIDAD_MESES && window.API_UTILIDAD_MESES[selectedMonthKey]) {
        const list = window.API_UTILIDAD_MESES[selectedMonthKey].vendedores || [];
        const found = findExecutiveInList(ejName, list);
        if (!found) return null;
        return {
          utilidad: Number(found.Valor_Utilidad) || 0,
          mercancia: Number(found.Valor_Mercancia) || 0,
          costo: Number(found.Valor_Costo) || 0,
          porcentaje: Number(found.Porcentaje_Utilidad) || 0
        };
      } else {
        return null;
      }
    }

    // Si no se especificó un mes (Todos los meses), sumar la utilidad de todos los meses de la API
    if (window.API_UTILIDAD_MESES && Object.keys(window.API_UTILIDAD_MESES).length) {
      let sumUtilidad = 0;
      let sumMercancia = 0;
      let sumCosto = 0;
      let matchedAny = false;

      Object.values(window.API_UTILIDAD_MESES).forEach(mObj => {
        const found = findExecutiveInList(ejName, mObj.vendedores || []);
        if (found) {
          sumUtilidad += Number(found.Valor_Utilidad) || 0;
          sumMercancia += Number(found.Valor_Mercancia) || 0;
          sumCosto += Number(found.Valor_Costo) || 0;
          matchedAny = true;
        }
      });

      if (matchedAny) {
        return {
          utilidad: sumUtilidad,
          mercancia: sumMercancia,
          costo: sumCosto,
          porcentaje: sumMercancia > 0 ? (sumUtilidad / sumMercancia) * 100 : 0
        };
      }
    }

    // Fallback a API_UTILIDAD_DATA si está disponible
    if (Array.isArray(window.API_UTILIDAD_DATA) && window.API_UTILIDAD_DATA.length) {
      const found = findExecutiveInList(ejName, window.API_UTILIDAD_DATA);
      if (!found) return null;
      return {
        utilidad: Number(found.Valor_Utilidad) || 0,
        mercancia: Number(found.Valor_Mercancia) || 0,
        costo: Number(found.Valor_Costo) || 0,
        porcentaje: Number(found.Porcentaje_Utilidad) || 0
      };
    }

    return null;
  };

  // 3. Extraer Utilidad de la API para un Director según el mes seleccionado
  window.getApiUtilidadForDirector = function (dirName, execsList, selectedMonthKey) {
    let totalUtilidad = 0;
    let totalMercancia = 0;
    let matchedCount = 0;

    (execsList || []).forEach(exec => {
      const apiData = window.getApiUtilidadForEjecutivo(exec, selectedMonthKey);
      if (apiData) {
        totalUtilidad += apiData.utilidad;
        totalMercancia += apiData.mercancia;
        matchedCount++;
      }
    });

    return matchedCount > 0 ? {
      utilidad: totalUtilidad,
      mercancia: totalMercancia,
      matchedCount: matchedCount
    } : null;
  };

  // 4. Iniciar carga al cargar el módulo
  loadApiUtilidadCache();


  // 5. Exportar Informe Profesional Excel para Director
  
  // Helper para resolver los ejecutivos de cualquier director
  window.getDirectorExecs = function (dirName) {
    const norm = String(dirName || '').toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
    
    // 1. ESTRUCTURA_COMERCIAL_2026 (Fuente oficial de ejecutivos)
    const est = window.ESTRUCTURA_COMERCIAL_2026;
    if (est && est.directores && est.ejecutivos) {
      let grupoId = null;
      for (const info of Object.values(est.directores)) {
        const dNorm = String(info.nombre || '').toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
        const cNorm = String(info.carpeta || '').toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
        if (dNorm.includes(norm) || norm.includes(dNorm) || cNorm.includes(norm) || norm.includes(cNorm)) {
          grupoId = info.grupo;
          break;
        }
      }
      if (grupoId) {
        return Object.values(est.ejecutivos)
          .filter(e => Number(e.grupo) === Number(grupoId))
          .map(e => e.nombre)
          .sort((a, b) => a.localeCompare(b, 'es'));
      }
    }

    // 2. Fallback ALL_DATA & LOADED_FILES_BY_DIR (solo si el director no está en la estructura)
    const allData = window.ALL_DATA || [];
    const execsWithData = allData
      .filter(r => {
        const d = String(r['DIRECTOR'] || '').toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
        return d.includes(norm) || norm.includes(d);
      })
      .map(r => (r['COMERCIAL'] || '').trim())
      .filter(Boolean);

    const loadedFiles = window.LOADED_FILES_BY_DIR || {};
    let execsFromFiles = [];
    for (const [dKey, files] of Object.entries(loadedFiles)) {
      const dNorm = String(dKey || '').toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
      if (dNorm.includes(norm) || norm.includes(dNorm)) {
        execsFromFiles = (files || []).map(f => f.name.replace(/\.(xlsx|xls)$/i, '').trim()).filter(Boolean);
      }
    }

    return [...new Set([...execsWithData, ...execsFromFiles])].sort((a, b) => a.localeCompare(b, 'es'));
  };

  window.exportDirectorReportToExcel = async function () {
    const isGerenciaUser = (typeof CURRENT_USER !== 'undefined' && CURRENT_USER && (CURRENT_USER.role === 'gerencia' || CURRENT_USER.role === 'gerencia_director'));
    const activePage = (typeof document !== 'undefined' && document.querySelector('.page.active')) ? document.querySelector('.page.active').id : '';
    
    // Si el usuario es de Gerencia o está en la vista de Gerencia, descargar el informe consolidado de todos los grupos
    if (isGerenciaUser || activePage === 'page-gerencia') {
      return window.exportGerenciaReportToExcel();
    }

    if (typeof ExcelJS === 'undefined') {
      alert('Cargando librería de Excel, por favor intenta de nuevo en un momento.');
      return;
    }

    const dirSelect = document.getElementById('sel-director');
    const dirName = dirSelect ? dirSelect.value : 'Director';
    const mesSelect = document.getElementById('sel-dir-mes');
    const mesKey = mesSelect ? mesSelect.value : '2026-08';
    const mesText = mesSelect && mesSelect.options[mesSelect.selectedIndex] ? mesSelect.options[mesSelect.selectedIndex].text : mesKey;

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Avance ' + dirName.substring(0, 15));

    sheet.views = [{ showGridLines: true }];

    // Encabezado Corporativo
    sheet.mergeCells('A1:G2');
    const titleCell = sheet.getCell('A1');
    titleCell.value = `PROVEXPRESS S.A.S. — INFORME DE AVANCE DE CUOTA Y UTILIDAD (API POWER BI)\nDirector: ${dirName} | Periodo: ${mesText}`;
    titleCell.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2B6B' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

    sheet.addRow([]); // Fila vacia

    // Encabezados de Tabla
    const headerRow = sheet.addRow([
      'Ejecutivo Comercial',
      'Cuota Mensual ($)',
      'Utilidad Lograda API ($)',
      'Ventas Totales ($)',
      'Faltante Meta ($)',
      '% Cumplimiento',
      'Estado'
    ]);

    headerRow.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    headerRow.height = 26;

    headerRow.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F7891' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD4DDED' } },
        bottom: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD4DDED' } },
        right: { style: 'thin', color: { argb: 'FFD4DDED' } }
      };
    });

    const execs = (typeof window.getDirectorExecs === 'function') ? window.getDirectorExecs(dirName) : [];
    
    let totalCuota = 0;
    let totalUtilidad = 0;
    let totalVentas = 0;

    execs.forEach((e) => {
      const eCuota = (typeof getExecutiveCuota === 'function') ? getExecutiveCuota(e) : 20000000;
      const eApiData = typeof window.getApiUtilidadForEjecutivo === 'function' ? window.getApiUtilidadForEjecutivo(e, mesKey) : null;
      const eUtilidad = eApiData ? eApiData.utilidad : 0;
      const eVentas = eApiData ? eApiData.mercancia : 0;
      const ePct = eCuota > 0 ? (eUtilidad / eCuota) : 0;
      const eFaltante = Math.max(0, eCuota - eUtilidad);

      totalCuota += eCuota;
      totalUtilidad += eUtilidad;
      totalVentas += eVentas;

      let estadoLabel = 'En Riesgo';
      let estadoBg = 'FFFEE2E2';
      let estadoFg = 'FF991B1B';

      if (ePct >= 1.0) {
        estadoLabel = 'Meta Alcanzada';
        estadoBg = 'FFD1FAE5';
        estadoFg = 'FF065F46';
      } else if (ePct >= 0.5) {
        estadoLabel = 'En Camino';
        estadoBg = 'FFFEF3C7';
        estadoFg = 'FF92400E';
      }

      const row = sheet.addRow([
        e,
        eCuota,
        eUtilidad,
        eVentas,
        eFaltante,
        ePct,
        estadoLabel
      ]);

      row.height = 22;

      row.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' };
      row.getCell(1).font = { name: 'Arial', size: 10, bold: true };

      row.getCell(2).numberFormat = '$ #,##0';
      row.getCell(2).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(3).numberFormat = '$ #,##0';
      row.getCell(3).alignment = { vertical: 'middle', horizontal: 'right' };
      row.getCell(3).font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF047857' } };

      row.getCell(4).numberFormat = '$ #,##0';
      row.getCell(4).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(5).numberFormat = '$ #,##0';
      row.getCell(5).alignment = { vertical: 'middle', horizontal: 'right' };

      row.getCell(6).numberFormat = '0.0%';
      row.getCell(6).alignment = { vertical: 'middle', horizontal: 'right' };
      row.getCell(6).font = { name: 'Arial', size: 10, bold: true };

      const statusCell = row.getCell(7);
      statusCell.alignment = { vertical: 'middle', horizontal: 'center' };
      statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: estadoBg } };
      statusCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: estadoFg } };

      row.eachCell((c) => {
        c.border = {
          top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
          bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
          left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
          right: { style: 'thin', color: { argb: 'FFE5E7EB' } }
        };
      });
    });

    // Fila de Totales
    const totalPct = totalCuota > 0 ? (totalUtilidad / totalCuota) : 0;
    const totalFaltante = Math.max(0, totalCuota - totalUtilidad);

    let totalEstado = 'En Riesgo';
    let totalBg = 'FFFEE2E2';
    let totalFg = 'FF991B1B';
    if (totalPct >= 1.0) { totalEstado = 'Meta Alcanzada'; totalBg = 'FFD1FAE5'; totalFg = 'FF065F46'; }
    else if (totalPct >= 0.5) { totalEstado = 'En Camino'; totalBg = 'FFFEF3C7'; totalFg = 'FF92400E'; }

    const totalRow = sheet.addRow([
      'TOTAL GRUPO',
      totalCuota,
      totalUtilidad,
      totalVentas,
      totalFaltante,
      totalPct,
      totalEstado
    ]);

    totalRow.height = 25;
    totalRow.eachCell((c, colNum) => {
      c.font = { name: 'Arial', size: 10, bold: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
      c.border = {
        top: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        bottom: { style: 'double', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
      };
      if (colNum >= 2 && colNum <= 5) {
        c.numberFormat = '$ #,##0';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 6) {
        c.numberFormat = '0.0%';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 7) {
        c.alignment = { vertical: 'middle', horizontal: 'center' };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: totalBg } };
        c.font = { name: 'Arial', size: 9, bold: true, color: { argb: totalFg } };
      }
    });

    sheet.columns = [
      { width: 32 },
      { width: 22 },
      { width: 24 },
      { width: 22 },
      { width: 22 },
      { width: 18 },
      { width: 18 }
    ];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Reporte_Avance_Director_${dirName.replace(/\s+/g, '_')}_${mesKey}.xlsx`;
    a.click();
    window.URL.revokeObjectURL(url);
  };

  // 6. Exportar Informe Profesional Excel para Ejecutivo Individual
  window.exportEjecutivoReportToExcel = async function () {
    if (typeof ExcelJS === 'undefined') {
      alert('Cargando librería de Excel, por favor intenta de nuevo en un momento.');
      return;
    }

    const ejSelect = document.getElementById('sel-ejecutivo');
    const ejName = ejSelect ? ejSelect.value : 'Ejecutivo';
    const mesSelect = document.getElementById('sel-ej-mes');
    const mesKey = mesSelect ? mesSelect.value : '2026-07';
    const mesText = mesSelect && mesSelect.options[mesSelect.selectedIndex] ? mesSelect.options[mesSelect.selectedIndex].text : mesKey;

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Cuota ' + ejName.substring(0, 15));

    sheet.views = [{ showGridLines: true }];

    sheet.mergeCells('A1:E2');
    const titleCell = sheet.getCell('A1');
    titleCell.value = `PROVEXPRESS S.A.S. — INFORME DE AVANCE INDIVIDUAL (API POWER BI)\nEjecutivo: ${ejName} | Periodo: ${mesText}`;
    titleCell.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2B6B' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

    sheet.addRow([]);

    const eCuota = (typeof getExecutiveCuota === 'function') ? getExecutiveCuota(ejName) : 20000000;
    const eApiData = typeof window.getApiUtilidadForEjecutivo === 'function' ? window.getApiUtilidadForEjecutivo(ejName, mesKey) : null;
    const eUtilidad = eApiData ? eApiData.utilidad : 0;
    const eVentas = eApiData ? eApiData.mercancia : 0;
    const ePct = eCuota > 0 ? (eUtilidad / eCuota) : 0;
    const eFaltante = Math.max(0, eCuota - eUtilidad);

    let estadoLabel = 'En Riesgo';
    let estadoBg = 'FFFEE2E2';
    let estadoFg = 'FF991B1B';
    if (ePct >= 1.0) { estadoLabel = 'Meta Alcanzada'; estadoBg = 'FFD1FAE5'; estadoFg = 'FF065F46'; }
    else if (ePct >= 0.5) { estadoLabel = 'En Camino'; estadoBg = 'FFFEF3C7'; estadoFg = 'FF92400E'; }

    const headerRow = sheet.addRow(['Métrica Comercial', 'Valor / Detalle']);
    headerRow.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    headerRow.eachCell(c => {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F7891' } };
      c.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    const rows = [
      ['Cuota Mensual asignada', eCuota, '$ #,##0'],
      ['Utilidad Lograda API (Avance)', eUtilidad, '$ #,##0'],
      ['Ventas Totales ($ Facturado)', eVentas, '$ #,##0'],
      ['Faltante para la Meta', eFaltante, '$ #,##0'],
      ['Porcentaje de Cumplimiento', ePct, '0.0%'],
      ['Estado de Avance', estadoLabel, '@']
    ];

    rows.forEach(r => {
      const addedRow = sheet.addRow([r[0], r[1]]);
      addedRow.height = 22;
      addedRow.getCell(1).font = { name: 'Arial', size: 10, bold: true };
      
      const valCell = addedRow.getCell(2);
      valCell.alignment = { vertical: 'middle', horizontal: 'right' };
      if (r[2] === '$ #,##0') {
        valCell.numberFormat = '$ #,##0';
        valCell.font = { name: 'Arial', size: 10, bold: true };
      } else if (r[2] === '0.0%') {
        valCell.numberFormat = '0.0%';
        valCell.font = { name: 'Arial', size: 11, bold: true, color: { argb: 'FF047857' } };
      } else if (r[0] === 'Estado de Avance') {
        valCell.alignment = { vertical: 'middle', horizontal: 'center' };
        valCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: estadoBg } };
        valCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: estadoFg } };
      }
    });

    sheet.columns = [
      { width: 32 },
      { width: 28 }
    ];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Reporte_Cuota_Ejecutivo_${ejName.replace(/\s+/g, '_')}_${mesKey}.xlsx`;
    a.click();
    window.URL.revokeObjectURL(url);
  };

  // 7. Cálculo de Escala de Bonos por Utilidad
  window.calculateExecutiveBonus = function (utilidad, ejName) {
    const val = Number(utilidad) || 0;
    const category = (typeof window.getExecutiveCategory === 'function' && ejName) 
      ? window.getExecutiveCategory(ejName) 
      : 'Junior';
    const cuota = (typeof window.getExecutiveCuota === 'function' && ejName)
      ? window.getExecutiveCuota(ejName)
      : 20000000;

    // Umbral mínimo requerido según la categoría asignada
    let minThreshold = 20000000;
    if (category === 'Enterprise') {
      minThreshold = cuota < 53000000 ? cuota : 53000000;
    } else if (category === 'Master') {
      minThreshold = 30000000;
    } else if (category === 'Junior') {
      minThreshold = cuota < 20000000 ? cuota : 20000000;
    }

    // Si no alcanzó el umbral mínimo de su propia categoría, NO gana bono inferior
    if (val < minThreshold) {
      const labelMin = minThreshold >= 1000000 ? `${(minThreshold / 1000000).toFixed(0)}M` : `${minThreshold}`;
      return { 
        bono: 0, 
        nivel: `Sin Bono (<${labelMin})`, 
        badgeBg: 'FFF3F4F6', 
        badgeFg: 'FF6B7280' 
      };
    }

    // Si alcanzó o superó el umbral de su categoría, evalúa la escala (pudiendo subir de categoría)
    if (val >= 106000000) {
      return { bono: 1000000, nivel: 'Global (Top Tier)', badgeBg: 'FFD1FAE5', badgeFg: 'FF065F46' };
    } else if (val >= 53000000) {
      return { bono: 600000, nivel: 'Enterprise', badgeBg: 'FFE0E7FF', badgeFg: 'FF3730A3' };
    } else if (val >= 30000000) {
      return { bono: 500000, nivel: 'Master', badgeBg: 'FFFEF3C7', badgeFg: 'FF92400E' };
    } else if (val >= 20000000) {
      return { bono: 400000, nivel: 'Junior', badgeBg: 'FFDBEAFE', badgeFg: 'FF1E40AF' };
    } else {
      return { bono: 400000, nivel: 'Junior', badgeBg: 'FFDBEAFE', badgeFg: 'FF1E40AF' };
    }
  };

  // 8. Exportar Informe Profesional Excel Consolidado para Gerencia (Todos los grupos + Bonos)
  window.exportGerenciaReportToExcel = async function () {
    if (typeof ExcelJS === 'undefined') {
      alert('Cargando librería de Excel, por favor intenta de nuevo en un momento.');
      return;
    }

    const activePage = (typeof document !== 'undefined' && document.querySelector('.page.active')) ? document.querySelector('.page.active').id : '';
    const gerenciaMesSelect = document.getElementById('sel-gerencia-mes');
    const dirMesSelect = document.getElementById('sel-dir-mes');

    let activeMesSelect = gerenciaMesSelect;
    if (activePage === 'page-director' && dirMesSelect && dirMesSelect.value !== undefined) {
      activeMesSelect = dirMesSelect;
    } else if (gerenciaMesSelect && gerenciaMesSelect.value !== undefined) {
      activeMesSelect = gerenciaMesSelect;
    } else {
      activeMesSelect = dirMesSelect || gerenciaMesSelect;
    }

    const mesKey = activeMesSelect ? activeMesSelect.value : '';
    const mesText = activeMesSelect && activeMesSelect.options && activeMesSelect.options[activeMesSelect.selectedIndex] ? activeMesSelect.options[activeMesSelect.selectedIndex].text : (mesKey || 'Todos los meses');

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Consolidado Gerencia');

    sheet.views = [{ showGridLines: true }];

    // Encabezado Corporativo
    sheet.mergeCells('A1:J2');
    const titleCell = sheet.getCell('A1');
    titleCell.value = `PROVEXPRESS S.A.S. — INFORME CONSOLIDADO DE GERENCIA (API POWER BI & COSTO DE BONOS)\nPeriodo: ${mesText} | Todos los Grupos Comerciales`;
    titleCell.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2B6B' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

    sheet.addRow([]); // Fila vacia

    // Encabezados de Tabla
    const headerRow = sheet.addRow([
      'Director / Grupo',
      'Ejecutivo Comercial',
      'Categoría',
      'Cuota Mensual ($)',
      'Utilidad Lograda API ($)',
      'Ventas Totales ($)',
      'Faltante Meta ($)',
      '% Cumplimiento',
      'Nivel Alcanzado',
      'Bono Ganado ($)'
    ]);

    headerRow.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    headerRow.height = 26;

    headerRow.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F7891' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD4DDED' } },
        bottom: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD4DDED' } },
        right: { style: 'thin', color: { argb: 'FFD4DDED' } }
      };
    });

    const directores = [
      'Rafael Novoa',
      'Angélica Caballero',
      'Óscar Beltrán',
      'Miller Romero'
    ];

    let totalCuota = 0;
    let totalUtilidad = 0;
    let totalVentas = 0;
    let totalBonos = 0;

    directores.forEach(dirName => {
      const execs = (typeof window.getDirectorExecs === 'function') ? window.getDirectorExecs(dirName) : [];
      let subCuota = 0;
      let subUtilidad = 0;
      let subVentas = 0;
      let subBonos = 0;

      execs.forEach(e => {
        const eCategoria = (typeof window.getExecutiveCategory === 'function') ? window.getExecutiveCategory(e) : 'Junior';
        const eCuota = (typeof getExecutiveCuota === 'function') ? getExecutiveCuota(e) : 20000000;
        const eApiData = typeof window.getApiUtilidadForEjecutivo === 'function' ? window.getApiUtilidadForEjecutivo(e, mesKey) : null;
        const eUtilidad = eApiData ? eApiData.utilidad : 0;
        const eVentas = eApiData ? eApiData.mercancia : 0;
        const ePct = eCuota > 0 ? (eUtilidad / eCuota) : 0;
        const eFaltante = Math.max(0, eCuota - eUtilidad);
        const bonusInfo = window.calculateExecutiveBonus(eUtilidad, e);

        subCuota += eCuota;
        subUtilidad += eUtilidad;
        subVentas += eVentas;
        subBonos += bonusInfo.bono;

        totalCuota += eCuota;
        totalUtilidad += eUtilidad;
        totalVentas += eVentas;
        totalBonos += bonusInfo.bono;

        const row = sheet.addRow([
          dirName,
          e,
          eCategoria,
          eCuota,
          eUtilidad,
          eVentas,
          eFaltante,
          ePct,
          bonusInfo.nivel,
          bonusInfo.bono
        ]);

        row.height = 22;

        row.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' };
        row.getCell(1).font = { name: 'Arial', size: 10, bold: true };

        row.getCell(2).alignment = { vertical: 'middle', horizontal: 'left' };
        row.getCell(2).font = { name: 'Arial', size: 10, bold: true };

        row.getCell(3).alignment = { vertical: 'middle', horizontal: 'center' };
        row.getCell(3).font = { name: 'Arial', size: 9, bold: true };

        row.getCell(4).numberFormat = '$ #,##0';
        row.getCell(4).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(5).numberFormat = '$ #,##0';
        row.getCell(5).alignment = { vertical: 'middle', horizontal: 'right' };
        row.getCell(5).font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF047857' } };

        row.getCell(6).numberFormat = '$ #,##0';
        row.getCell(6).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(7).numberFormat = '$ #,##0';
        row.getCell(7).alignment = { vertical: 'middle', horizontal: 'right' };

        row.getCell(8).numberFormat = '0.0%';
        row.getCell(8).alignment = { vertical: 'middle', horizontal: 'right' };
        row.getCell(8).font = { name: 'Arial', size: 10, bold: true };

        const nivelCell = row.getCell(9);
        nivelCell.alignment = { vertical: 'middle', horizontal: 'center' };
        nivelCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bonusInfo.badgeBg } };
        nivelCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: bonusInfo.badgeFg } };

        const bonusCell = row.getCell(10);
        bonusCell.numberFormat = '$ #,##0';
        bonusCell.alignment = { vertical: 'middle', horizontal: 'right' };
        bonusCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: bonusInfo.bono > 0 ? 'FF047857' : 'FF6B7280' } };

        row.eachCell((c) => {
          c.border = {
            top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            right: { style: 'thin', color: { argb: 'FFE5E7EB' } }
          };
        });
      });

      // Fila Subtotal por Grupo Comercial
      const subPct = subCuota > 0 ? (subUtilidad / subCuota) : 0;
      const subFaltante = Math.max(0, subCuota - subUtilidad);

      const subRow = sheet.addRow([
        'SUBTOTAL GRUPO',
        `Grupo ${dirName} (${execs.length} Comerciales)`,
        '—',
        subCuota,
        subUtilidad,
        subVentas,
        subFaltante,
        subPct,
        'BONOS GRUPO',
        subBonos
      ]);

      subRow.height = 24;
      subRow.eachCell((c, colNum) => {
        c.font = { name: 'Arial', size: 9, bold: true };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
        c.border = {
          top: { style: 'thin', color: { argb: 'FF93C5FD' } },
          bottom: { style: 'medium', color: { argb: 'FF1D4ED8' } },
          left: { style: 'thin', color: { argb: 'FF93C5FD' } },
          right: { style: 'thin', color: { argb: 'FF93C5FD' } }
        };
        if ((colNum >= 4 && colNum <= 7) || colNum === 10) {
          c.numberFormat = '$ #,##0';
          c.alignment = { vertical: 'middle', horizontal: 'right' };
        } else if (colNum === 8) {
          c.numberFormat = '0.0%';
          c.alignment = { vertical: 'middle', horizontal: 'right' };
        } else if (colNum === 9) {
          c.alignment = { vertical: 'middle', horizontal: 'center' };
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD1FAE5' } };
          c.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FF065F46' } };
        }
      });

      sheet.addRow([]); // Fila vacia de separacion
    });

    // Fila de Totales
    const totalPct = totalCuota > 0 ? (totalUtilidad / totalCuota) : 0;
    const totalFaltante = Math.max(0, totalCuota - totalUtilidad);

    const totalRow = sheet.addRow([
      'TOTAL CONSOLIDADO',
      'GERENCIA GENERAL',
      '—',
      totalCuota,
      totalUtilidad,
      totalVentas,
      totalFaltante,
      totalPct,
      'COSTO BONOS',
      totalBonos
    ]);

    totalRow.height = 26;
    totalRow.eachCell((c, colNum) => {
      c.font = { name: 'Arial', size: 10, bold: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
      c.border = {
        top: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        bottom: { style: 'double', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
      };
      if ((colNum >= 4 && colNum <= 7) || colNum === 10) {
        c.numberFormat = '$ #,##0';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 8) {
        c.numberFormat = '0.0%';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 9) {
        c.alignment = { vertical: 'middle', horizontal: 'center' };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD1FAE5' } };
        c.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FF065F46' } };
      }
    });

    sheet.columns = [
      { width: 24 },
      { width: 32 },
      { width: 14 },
      { width: 22 },
      { width: 24 },
      { width: 22 },
      { width: 22 },
      { width: 18 },
      { width: 22 },
      { width: 22 }
    ];

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Reporte_Consolidado_Gerencia_Bonos_${mesKey}.xlsx`;
    a.click();
    window.URL.revokeObjectURL(url);
  };

  // ============================================================================
  // 9. METAS DE UTILIDAD POR TRIMESTRE (Q1, Q2, Q3, Q4 Y CONSOLIDADO TODOS LOS Q)
  // ============================================================================
  const QUARTERLY_QUOTA_CONFIG = {
    Q1: {
      id: 'Q1',
      label: 'Q1 (Ene – Mar 2026)',
      shortLabel: 'Q1 (Ene-Mar)',
      months: [
        { key: '2026-01', label: 'Enero' },
        { key: '2026-02', label: 'Febrero' },
        { key: '2026-03', label: 'Marzo' }
      ],
      monthlyQuotas: { Enterprise: 42000000, Master: 28000000, Junior: 18000000 }
    },
    Q2: {
      id: 'Q2',
      label: 'Q2 (Abr – Jun 2026)',
      shortLabel: 'Q2 (Abr-Jun)',
      months: [
        { key: '2026-04', label: 'Abril' },
        { key: '2026-05', label: 'Mayo' },
        { key: '2026-06', label: 'Junio' }
      ],
      monthlyQuotas: { Enterprise: 48000000, Master: 28000000, Junior: 18000000 }
    },
    Q3: {
      id: 'Q3',
      label: 'Q3 (Jul – Sep 2026)',
      shortLabel: 'Q3 (Jul-Sep)',
      months: [
        { key: '2026-07', label: 'Julio' },
        { key: '2026-08', label: 'Agosto' },
        { key: '2026-09', label: 'Septiembre' }
      ],
      monthlyQuotas: { Enterprise: 48000000, Master: 28000000, Junior: 18000000 }
    },
    Q4: {
      id: 'Q4',
      label: 'Q4 (Oct – Dic 2026)',
      shortLabel: 'Q4 (Oct-Dic)',
      months: [
        { key: '2026-10', label: 'Octubre' },
        { key: '2026-11', label: 'Noviembre' },
        { key: '2026-12', label: 'Diciembre' }
      ],
      // En Q4 se mantienen las metas vigentes actuales (53M / 30M / 20M)
      monthlyQuotas: { Enterprise: 53000000, Master: 30000000, Junior: 20000000 }
    }
  };

  const QUARTER_ORDER = ['Q1', 'Q2', 'Q3', 'Q4'];
  const DEFAULT_DIRECTORES = ['Rafael Novoa', 'Angélica Caballero', 'Óscar Beltrán', 'Miller Romero'];

  window.QUARTERLY_QUOTA_CONFIG = QUARTERLY_QUOTA_CONFIG;

  function formatCOPInline(val) {
    return new Intl.NumberFormat('es-CO', {
      style: 'currency',
      currency: 'COP',
      maximumFractionDigits: 0
    }).format(Math.round(Number(val) || 0));
  }

  function escapeModalHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getStatusMetaInfo(pctDecimal) {
    if (pctDecimal >= 1.0) {
      return { label: 'Meta Alcanzada', bg: 'FFD1FAE5', fg: 'FF065F46' };
    }
    if (pctDecimal >= 0.5) {
      return { label: 'En Camino', bg: 'FFFEF3C7', fg: 'FF92400E' };
    }
    return { label: 'En Riesgo', bg: 'FFFEE2E2', fg: 'FF991B1B' };
  }

  function getCurrentQuarterId() {
    const m = new Date().getMonth() + 1;
    if (m <= 3) return 'Q1';
    if (m <= 6) return 'Q2';
    if (m <= 9) return 'Q3';
    return 'Q4';
  }

  function resolveCanonicalDirectorName(dirName) {
    const norm = normalizeName(dirName);
    if (!norm) return '';
    const match = DEFAULT_DIRECTORES.find(d => {
      const dn = normalizeName(d);
      return dn === norm || dn.includes(norm) || norm.includes(dn);
    });
    if (match) return match;
    const est = window.ESTRUCTURA_COMERCIAL_2026;
    if (est && est.directores) {
      for (const info of Object.values(est.directores)) {
        const dn = normalizeName(info.nombre);
        const cn = normalizeName(info.carpeta);
        if (dn === norm || cn === norm || dn.includes(norm) || cn.includes(norm)) {
          return info.nombre;
        }
      }
    }
    return String(dirName || '').trim();
  }

  window.getQuarterlyExecutiveQuota = function (ejName, quarterId) {
    const qCfg = QUARTERLY_QUOTA_CONFIG[quarterId] || QUARTERLY_QUOTA_CONFIG.Q4;
    const category = (typeof window.getExecutiveCategory === 'function' && ejName)
      ? window.getExecutiveCategory(ejName)
      : 'Junior';
    const monthlyQuota = qCfg.monthlyQuotas[category] || qCfg.monthlyQuotas.Junior;
    return {
      quarterId: qCfg.id,
      category,
      monthlyQuota,
      quarterlyQuota: monthlyQuota * qCfg.months.length
    };
  };

  function resolveQuarterScope(requestedScope, explicitDirectorName) {
    const user = (typeof CURRENT_USER !== 'undefined' && CURRENT_USER) ? CURRENT_USER : (window.CURRENT_USER || null);
    const role = user && user.role ? user.role : 'gerencia';
    const isGerenciaUser = role === 'gerencia' || role === 'gerencia_director';

    // Si el perfil es gerencial, siempre descarga el consolidado de todos los directores
    if (isGerenciaUser) {
      return {
        scope: 'gerencia',
        directorName: '',
        directores: DEFAULT_DIRECTORES.slice()
      };
    }

    // Un director solo puede consultar/descargar su propia area y sus comerciales
    if (role === 'director') {
      const ownDir = resolveCanonicalDirectorName(
        user.directorGroup ||
        (window.FORECAST_STRUCTURE && window.FORECAST_STRUCTURE.getDirectorNameByGroup && user.group
          ? window.FORECAST_STRUCTURE.getDirectorNameByGroup(user.group)
          : '') ||
        explicitDirectorName
      );
      return {
        scope: 'director',
        directorName: ownDir || 'Director',
        directores: ownDir ? [ownDir] : []
      };
    }

    if (requestedScope === 'director') {
      const dirSelect = typeof document !== 'undefined' ? document.getElementById('sel-director') : null;
      const picked = explicitDirectorName || (dirSelect ? dirSelect.value : '') || DEFAULT_DIRECTORES[0];
      const canonical = resolveCanonicalDirectorName(picked) || picked;
      return {
        scope: 'director',
        directorName: canonical,
        directores: canonical ? [canonical] : []
      };
    }

    return {
      scope: 'gerencia',
      directorName: '',
      directores: DEFAULT_DIRECTORES.slice()
    };
  }

  function buildSingleQuarterData(quarterId, directores) {
    const qCfg = QUARTERLY_QUOTA_CONFIG[quarterId] || QUARTERLY_QUOTA_CONFIG.Q4;
    const groups = [];
    let totalCuotaMensual = 0;
    let totalMetaQ = 0;
    let totalM1 = 0;
    let totalM2 = 0;
    let totalM3 = 0;
    let totalUtilidadQ = 0;
    let totalVentasQ = 0;
    let totalExecCount = 0;
    let metCount = 0;

    directores.forEach(dirName => {
      const execs = (typeof window.getDirectorExecs === 'function') ? window.getDirectorExecs(dirName) : [];
      const rows = [];
      let subCuotaMensual = 0;
      let subMetaQ = 0;
      let subM1 = 0;
      let subM2 = 0;
      let subM3 = 0;
      let subUtilidadQ = 0;
      let subVentasQ = 0;

      execs.forEach(ejName => {
        const quotaInfo = window.getQuarterlyExecutiveQuota(ejName, qCfg.id);
        const monthValues = qCfg.months.map(m => {
          const apiData = typeof window.getApiUtilidadForEjecutivo === 'function'
            ? window.getApiUtilidadForEjecutivo(ejName, m.key)
            : null;
          return {
            key: m.key,
            label: m.label,
            utilidad: apiData ? (Number(apiData.utilidad) || 0) : 0,
            ventas: apiData ? (Number(apiData.mercancia) || 0) : 0
          };
        });

        const utilQ = monthValues.reduce((s, mv) => s + mv.utilidad, 0);
        const ventasQ = monthValues.reduce((s, mv) => s + mv.ventas, 0);
        const faltanteQ = Math.max(0, quotaInfo.quarterlyQuota - utilQ);
        const pctQ = quotaInfo.quarterlyQuota > 0 ? (utilQ / quotaInfo.quarterlyQuota) : 0;
        const estado = getStatusMetaInfo(pctQ);

        if (pctQ >= 1.0) metCount++;
        totalExecCount++;

        subCuotaMensual += quotaInfo.monthlyQuota;
        subMetaQ += quotaInfo.quarterlyQuota;
        subM1 += monthValues[0].utilidad;
        subM2 += monthValues[1].utilidad;
        subM3 += monthValues[2].utilidad;
        subUtilidadQ += utilQ;
        subVentasQ += ventasQ;

        rows.push({
          director: dirName,
          ejecutivo: ejName,
          categoria: quotaInfo.category,
          cuotaMensual: quotaInfo.monthlyQuota,
          metaQ: quotaInfo.quarterlyQuota,
          m1: monthValues[0].utilidad,
          m2: monthValues[1].utilidad,
          m3: monthValues[2].utilidad,
          utilidadQ: utilQ,
          ventasQ,
          faltanteQ,
          pctQ,
          estado
        });
      });

      const subFaltanteQ = Math.max(0, subMetaQ - subUtilidadQ);
      const subPctQ = subMetaQ > 0 ? (subUtilidadQ / subMetaQ) : 0;

      totalCuotaMensual += subCuotaMensual;
      totalMetaQ += subMetaQ;
      totalM1 += subM1;
      totalM2 += subM2;
      totalM3 += subM3;
      totalUtilidadQ += subUtilidadQ;
      totalVentasQ += subVentasQ;

      groups.push({
        director: dirName,
        execCount: execs.length,
        rows,
        subtotal: {
          cuotaMensual: subCuotaMensual,
          metaQ: subMetaQ,
          m1: subM1,
          m2: subM2,
          m3: subM3,
          utilidadQ: subUtilidadQ,
          ventasQ: subVentasQ,
          faltanteQ: subFaltanteQ,
          pctQ: subPctQ,
          estado: getStatusMetaInfo(subPctQ)
        }
      });
    });

    const totalFaltanteQ = Math.max(0, totalMetaQ - totalUtilidadQ);
    const totalPctQ = totalMetaQ > 0 ? (totalUtilidadQ / totalMetaQ) : 0;

    return {
      quarter: qCfg,
      groups,
      totals: {
        execCount: totalExecCount,
        metCount,
        cuotaMensual: totalCuotaMensual,
        metaQ: totalMetaQ,
        m1: totalM1,
        m2: totalM2,
        m3: totalM3,
        utilidadQ: totalUtilidadQ,
        ventasQ: totalVentasQ,
        faltanteQ: totalFaltanteQ,
        pctQ: totalPctQ,
        estado: getStatusMetaInfo(totalPctQ)
      }
    };
  }

  window.buildQuarterlyReportDataset = function (quarterSelection, requestedScope, explicitDirectorName) {
    const normalizedQ = String(quarterSelection || 'ALL').toUpperCase();
    const isAll = normalizedQ === 'ALL' || normalizedQ === 'TODOS';
    const selectedQuarters = isAll
      ? QUARTER_ORDER.slice()
      : [QUARTERLY_QUOTA_CONFIG[normalizedQ] ? normalizedQ : getCurrentQuarterId()];
    const scopeInfo = resolveQuarterScope(requestedScope, explicitDirectorName);

    const quarterDatasets = {};
    selectedQuarters.forEach(qId => {
      quarterDatasets[qId] = buildSingleQuarterData(qId, scopeInfo.directores);
    });

    // Consolidado Q1-Q4 por comercial (cuando se solicitan todos los Q)
    let consolidated = null;
    if (isAll) {
      const groups = [];
      const grand = {
        execCount: 0,
        metCount: 0,
        byQ: {
          Q1: { meta: 0, utilidad: 0 },
          Q2: { meta: 0, utilidad: 0 },
          Q3: { meta: 0, utilidad: 0 },
          Q4: { meta: 0, utilidad: 0 }
        },
        metaAnual: 0,
        utilidadAnual: 0,
        ventasAnual: 0
      };

      scopeInfo.directores.forEach(dirName => {
        const execs = (typeof window.getDirectorExecs === 'function') ? window.getDirectorExecs(dirName) : [];
        const rows = [];
        const sub = {
          byQ: {
            Q1: { meta: 0, utilidad: 0 },
            Q2: { meta: 0, utilidad: 0 },
            Q3: { meta: 0, utilidad: 0 },
            Q4: { meta: 0, utilidad: 0 }
          },
          metaAnual: 0,
          utilidadAnual: 0,
          ventasAnual: 0
        };

        execs.forEach(ejName => {
          const byQ = {};
          let metaAnual = 0;
          let utilidadAnual = 0;
          let ventasAnual = 0;
          let categoria = 'Junior';

          QUARTER_ORDER.forEach(qId => {
            const qGroup = quarterDatasets[qId].groups.find(g => g.director === dirName);
            const qRow = qGroup ? qGroup.rows.find(r => r.ejecutivo === ejName) : null;
            const meta = qRow ? qRow.metaQ : 0;
            const util = qRow ? qRow.utilidadQ : 0;
            const ventas = qRow ? qRow.ventasQ : 0;
            if (qRow) categoria = qRow.categoria;

            byQ[qId] = {
              meta,
              utilidad: util,
              pct: meta > 0 ? (util / meta) : 0
            };
            metaAnual += meta;
            utilidadAnual += util;
            ventasAnual += ventas;
            sub.byQ[qId].meta += meta;
            sub.byQ[qId].utilidad += util;
            grand.byQ[qId].meta += meta;
            grand.byQ[qId].utilidad += util;
          });

          const faltanteAnual = Math.max(0, metaAnual - utilidadAnual);
          const pctAnual = metaAnual > 0 ? (utilidadAnual / metaAnual) : 0;
          if (pctAnual >= 1.0) grand.metCount++;
          grand.execCount++;

          sub.metaAnual += metaAnual;
          sub.utilidadAnual += utilidadAnual;
          sub.ventasAnual += ventasAnual;
          grand.metaAnual += metaAnual;
          grand.utilidadAnual += utilidadAnual;
          grand.ventasAnual += ventasAnual;

          rows.push({
            director: dirName,
            ejecutivo: ejName,
            categoria,
            byQ,
            metaAnual,
            utilidadAnual,
            ventasAnual,
            faltanteAnual,
            pctAnual,
            estado: getStatusMetaInfo(pctAnual)
          });
        });

        const subFaltante = Math.max(0, sub.metaAnual - sub.utilidadAnual);
        const subPct = sub.metaAnual > 0 ? (sub.utilidadAnual / sub.metaAnual) : 0;
        groups.push({
          director: dirName,
          execCount: execs.length,
          rows,
          subtotal: {
            byQ: QUARTER_ORDER.reduce((acc, qId) => {
              acc[qId] = {
                meta: sub.byQ[qId].meta,
                utilidad: sub.byQ[qId].utilidad,
                pct: sub.byQ[qId].meta > 0 ? (sub.byQ[qId].utilidad / sub.byQ[qId].meta) : 0
              };
              return acc;
            }, {}),
            metaAnual: sub.metaAnual,
            utilidadAnual: sub.utilidadAnual,
            ventasAnual: sub.ventasAnual,
            faltanteAnual: subFaltante,
            pctAnual: subPct,
            estado: getStatusMetaInfo(subPct)
          }
        });
      });

      const grandFaltante = Math.max(0, grand.metaAnual - grand.utilidadAnual);
      const grandPct = grand.metaAnual > 0 ? (grand.utilidadAnual / grand.metaAnual) : 0;
      consolidated = {
        groups,
        totals: {
          execCount: grand.execCount,
          metCount: grand.metCount,
          byQ: QUARTER_ORDER.reduce((acc, qId) => {
            acc[qId] = {
              meta: grand.byQ[qId].meta,
              utilidad: grand.byQ[qId].utilidad,
              pct: grand.byQ[qId].meta > 0 ? (grand.byQ[qId].utilidad / grand.byQ[qId].meta) : 0
            };
            return acc;
          }, {}),
          metaAnual: grand.metaAnual,
          utilidadAnual: grand.utilidadAnual,
          ventasAnual: grand.ventasAnual,
          faltanteAnual: grandFaltante,
          pctAnual: grandPct,
          estado: getStatusMetaInfo(grandPct)
        }
      };
    }

    return {
      isAll,
      quarterSelection: isAll ? 'ALL' : selectedQuarters[0],
      selectedQuarters,
      scope: scopeInfo.scope,
      directorName: scopeInfo.directorName,
      directores: scopeInfo.directores,
      quarters: quarterDatasets,
      consolidated
    };
  };

  function applyCorporateHeaderStyle(row) {
    row.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    row.height = 26;
    row.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F7891' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD4DDED' } },
        bottom: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD4DDED' } },
        right: { style: 'thin', color: { argb: 'FFD4DDED' } }
      };
    });
  }

  function applyStandardCellBorders(row) {
    row.eachCell((c) => {
      c.border = {
        top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
        bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
        left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
        right: { style: 'thin', color: { argb: 'FFE5E7EB' } }
      };
    });
  }

  function appendQuarterWorksheet(workbook, qDataset, scopeInfo, sheetName) {
    const qCfg = qDataset.quarter;
    const isGerencia = scopeInfo.scope === 'gerencia';
    const sheet = workbook.addWorksheet(sheetName);
    sheet.views = [{ showGridLines: true }];

    // Banner corporativo (mismo estilo visual que Informe de Bonos de Utilidad)
    sheet.mergeCells('A1:M2');
    const titleCell = sheet.getCell('A1');
    const scopeTitle = isGerencia
      ? 'Todos los Grupos Comerciales'
      : `Director: ${scopeInfo.directorName}`;
    titleCell.value = `PROVEXPRESS S.A.S. — INFORME META DE UTILIDAD TRIMESTRAL (${qCfg.label.toUpperCase()})\n${scopeTitle} | Fuente: API Power BI`;
    titleCell.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2B6B' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

    // Banda informativa de metas vigentes del Q
    sheet.mergeCells('A3:M3');
    const metaRefCell = sheet.getCell('A3');
    const mq = qCfg.monthlyQuotas;
    metaRefCell.value = `Metas Mensuales ${qCfg.id}: Enterprise ${formatCOPInline(mq.Enterprise)} (Q: ${formatCOPInline(mq.Enterprise * 3)})  •  Master ${formatCOPInline(mq.Master)} (Q: ${formatCOPInline(mq.Master * 3)})  •  Junior ${formatCOPInline(mq.Junior)} (Q: ${formatCOPInline(mq.Junior * 3)})`;
    metaRefCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FF1A2B6B' } };
    metaRefCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
    metaRefCell.alignment = { vertical: 'middle', horizontal: 'center' };
    sheet.getRow(3).height = 20;

    sheet.addRow([]); // Fila vacia

    const headerRow = sheet.addRow([
      'Director / Grupo',
      'Ejecutivo Comercial',
      'Categoría',
      `Cuota Mensual ${qCfg.id} ($)`,
      `Meta Trimestral ${qCfg.id} ($)`,
      `${qCfg.months[0].label} ($)`,
      `${qCfg.months[1].label} ($)`,
      `${qCfg.months[2].label} ($)`,
      `Utilidad Total ${qCfg.id} ($)`,
      `Ventas Totales ${qCfg.id} ($)`,
      `Faltante Meta ${qCfg.id} ($)`,
      `% Cumplimiento ${qCfg.id}`,
      `Estado Meta ${qCfg.id}`
    ]);
    applyCorporateHeaderStyle(headerRow);

    qDataset.groups.forEach(group => {
      group.rows.forEach(r => {
        const row = sheet.addRow([
          r.director,
          r.ejecutivo,
          r.categoria,
          r.cuotaMensual,
          r.metaQ,
          r.m1,
          r.m2,
          r.m3,
          r.utilidadQ,
          r.ventasQ,
          r.faltanteQ,
          r.pctQ,
          r.estado.label
        ]);

        row.height = 22;
        row.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' };
        row.getCell(1).font = { name: 'Arial', size: 10, bold: true };
        row.getCell(2).alignment = { vertical: 'middle', horizontal: 'left' };
        row.getCell(2).font = { name: 'Arial', size: 10, bold: true };
        row.getCell(3).alignment = { vertical: 'middle', horizontal: 'center' };
        row.getCell(3).font = { name: 'Arial', size: 9, bold: true };

        for (let col = 4; col <= 11; col++) {
          const c = row.getCell(col);
          c.numberFormat = '$ #,##0';
          c.alignment = { vertical: 'middle', horizontal: 'right' };
          if (col === 9) {
            c.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF047857' } };
          } else if (col === 5) {
            c.font = { name: 'Arial', size: 10, bold: true };
          }
        }

        const pctCell = row.getCell(12);
        pctCell.numberFormat = '0.0%';
        pctCell.alignment = { vertical: 'middle', horizontal: 'right' };
        pctCell.font = { name: 'Arial', size: 10, bold: true };

        const statusCell = row.getCell(13);
        statusCell.alignment = { vertical: 'middle', horizontal: 'center' };
        statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: r.estado.bg } };
        statusCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: r.estado.fg } };

        applyStandardCellBorders(row);
      });

      if (isGerencia) {
        const sub = group.subtotal;
        const subRow = sheet.addRow([
          'SUBTOTAL GRUPO',
          `Grupo ${group.director} (${group.execCount} Comerciales)`,
          '—',
          sub.cuotaMensual,
          sub.metaQ,
          sub.m1,
          sub.m2,
          sub.m3,
          sub.utilidadQ,
          sub.ventasQ,
          sub.faltanteQ,
          sub.pctQ,
          sub.estado.label
        ]);
        subRow.height = 24;
        subRow.eachCell((c, colNum) => {
          c.font = { name: 'Arial', size: 9, bold: true };
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
          c.border = {
            top: { style: 'thin', color: { argb: 'FF93C5FD' } },
            bottom: { style: 'medium', color: { argb: 'FF1D4ED8' } },
            left: { style: 'thin', color: { argb: 'FF93C5FD' } },
            right: { style: 'thin', color: { argb: 'FF93C5FD' } }
          };
          if (colNum >= 4 && colNum <= 11) {
            c.numberFormat = '$ #,##0';
            c.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colNum === 12) {
            c.numberFormat = '0.0%';
            c.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colNum === 13) {
            c.alignment = { vertical: 'middle', horizontal: 'center' };
            c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: sub.estado.bg } };
            c.font = { name: 'Arial', size: 9, bold: true, color: { argb: sub.estado.fg } };
          }
        });
        sheet.addRow([]);
      }
    });

    // Fila Total
    const t = qDataset.totals;
    const totalRow = sheet.addRow([
      isGerencia ? 'TOTAL CONSOLIDADO' : 'TOTAL GRUPO',
      isGerencia ? `GERENCIA GENERAL (${t.execCount} Comerciales)` : `${scopeInfo.directorName} (${t.execCount} Comerciales)`,
      '—',
      t.cuotaMensual,
      t.metaQ,
      t.m1,
      t.m2,
      t.m3,
      t.utilidadQ,
      t.ventasQ,
      t.faltanteQ,
      t.pctQ,
      t.estado.label
    ]);
    totalRow.height = 26;
    totalRow.eachCell((c, colNum) => {
      c.font = { name: 'Arial', size: 10, bold: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
      c.border = {
        top: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        bottom: { style: 'double', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
      };
      if (colNum >= 4 && colNum <= 11) {
        c.numberFormat = '$ #,##0';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 12) {
        c.numberFormat = '0.0%';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 13) {
        c.alignment = { vertical: 'middle', horizontal: 'center' };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: t.estado.bg } };
        c.font = { name: 'Arial', size: 9, bold: true, color: { argb: t.estado.fg } };
      }
    });

    sheet.columns = [
      { width: 22 },
      { width: 30 },
      { width: 13 },
      { width: 20 },
      { width: 22 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 22 },
      { width: 22 },
      { width: 20 },
      { width: 17 },
      { width: 18 }
    ];
  }

  function appendConsolidatedAllQuartersSheet(workbook, dataset) {
    const isGerencia = dataset.scope === 'gerencia';
    const cons = dataset.consolidated;
    const sheet = workbook.addWorksheet('Consolidado Q1-Q4');
    sheet.views = [{ showGridLines: true }];

    sheet.mergeCells('A1:T2');
    const titleCell = sheet.getCell('A1');
    const scopeTitle = isGerencia
      ? 'Todos los Grupos Comerciales'
      : `Director: ${dataset.directorName}`;
    titleCell.value = `PROVEXPRESS S.A.S. — CONSOLIDADO ANUAL META DE UTILIDAD POR TRIMESTRE (Q1 – Q4 2026)\n${scopeTitle} | Fuente: API Power BI`;
    titleCell.font = { name: 'Arial', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2B6B' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };

    sheet.mergeCells('A3:T3');
    const refCell = sheet.getCell('A3');
    refCell.value = 'Cuotas Mensuales por Q — Q1: Ent $42M / Mas $28M / Jun $18M  •  Q2 y Q3: Ent $48M / Mas $28M / Jun $18M  •  Q4 (Vigente): Ent $53M / Mas $30M / Jun $20M';
    refCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FF1A2B6B' } };
    refCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
    refCell.alignment = { vertical: 'middle', horizontal: 'center' };
    sheet.getRow(3).height = 20;

    sheet.addRow([]);

    const headerRow = sheet.addRow([
      'Director / Grupo',
      'Ejecutivo Comercial',
      'Categoría',
      'Meta Q1 ($)',
      'Utilidad Q1 ($)',
      '% Q1',
      'Meta Q2 ($)',
      'Utilidad Q2 ($)',
      '% Q2',
      'Meta Q3 ($)',
      'Utilidad Q3 ($)',
      '% Q3',
      'Meta Q4 ($)',
      'Utilidad Q4 ($)',
      '% Q4',
      'Meta Anual 2026 ($)',
      'Utilidad Total 2026 ($)',
      'Faltante Anual ($)',
      '% Anual',
      'Estado Anual'
    ]);
    applyCorporateHeaderStyle(headerRow);

    const moneyCols = new Set([4, 5, 7, 8, 10, 11, 13, 14, 16, 17, 18]);
    const pctCols = new Set([6, 9, 12, 15, 19]);
    const greenCols = new Set([5, 8, 11, 14, 17]);

    cons.groups.forEach(group => {
      group.rows.forEach(r => {
        const row = sheet.addRow([
          r.director,
          r.ejecutivo,
          r.categoria,
          r.byQ.Q1.meta,
          r.byQ.Q1.utilidad,
          r.byQ.Q1.pct,
          r.byQ.Q2.meta,
          r.byQ.Q2.utilidad,
          r.byQ.Q2.pct,
          r.byQ.Q3.meta,
          r.byQ.Q3.utilidad,
          r.byQ.Q3.pct,
          r.byQ.Q4.meta,
          r.byQ.Q4.utilidad,
          r.byQ.Q4.pct,
          r.metaAnual,
          r.utilidadAnual,
          r.faltanteAnual,
          r.pctAnual,
          r.estado.label
        ]);

        row.height = 22;
        row.getCell(1).font = { name: 'Arial', size: 10, bold: true };
        row.getCell(2).font = { name: 'Arial', size: 10, bold: true };
        row.getCell(3).alignment = { vertical: 'middle', horizontal: 'center' };
        row.getCell(3).font = { name: 'Arial', size: 9, bold: true };

        moneyCols.forEach(col => {
          const c = row.getCell(col);
          c.numberFormat = '$ #,##0';
          c.alignment = { vertical: 'middle', horizontal: 'right' };
          if (greenCols.has(col)) {
            c.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF047857' } };
          }
        });
        pctCols.forEach(col => {
          const c = row.getCell(col);
          c.numberFormat = '0.0%';
          c.alignment = { vertical: 'middle', horizontal: 'right' };
          c.font = { name: 'Arial', size: 10, bold: true };
        });

        const statusCell = row.getCell(20);
        statusCell.alignment = { vertical: 'middle', horizontal: 'center' };
        statusCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: r.estado.bg } };
        statusCell.font = { name: 'Arial', size: 9, bold: true, color: { argb: r.estado.fg } };

        applyStandardCellBorders(row);
      });

      if (isGerencia) {
        const sub = group.subtotal;
        const subRow = sheet.addRow([
          'SUBTOTAL GRUPO',
          `Grupo ${group.director} (${group.execCount} Comerciales)`,
          '—',
          sub.byQ.Q1.meta,
          sub.byQ.Q1.utilidad,
          sub.byQ.Q1.pct,
          sub.byQ.Q2.meta,
          sub.byQ.Q2.utilidad,
          sub.byQ.Q2.pct,
          sub.byQ.Q3.meta,
          sub.byQ.Q3.utilidad,
          sub.byQ.Q3.pct,
          sub.byQ.Q4.meta,
          sub.byQ.Q4.utilidad,
          sub.byQ.Q4.pct,
          sub.metaAnual,
          sub.utilidadAnual,
          sub.faltanteAnual,
          sub.pctAnual,
          sub.estado.label
        ]);
        subRow.height = 24;
        subRow.eachCell((c, colNum) => {
          c.font = { name: 'Arial', size: 9, bold: true };
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
          c.border = {
            top: { style: 'thin', color: { argb: 'FF93C5FD' } },
            bottom: { style: 'medium', color: { argb: 'FF1D4ED8' } },
            left: { style: 'thin', color: { argb: 'FF93C5FD' } },
            right: { style: 'thin', color: { argb: 'FF93C5FD' } }
          };
          if (moneyCols.has(colNum)) {
            c.numberFormat = '$ #,##0';
            c.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (pctCols.has(colNum)) {
            c.numberFormat = '0.0%';
            c.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colNum === 20) {
            c.alignment = { vertical: 'middle', horizontal: 'center' };
            c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: sub.estado.bg } };
            c.font = { name: 'Arial', size: 9, bold: true, color: { argb: sub.estado.fg } };
          }
        });
        sheet.addRow([]);
      }
    });

    const t = cons.totals;
    const totalRow = sheet.addRow([
      isGerencia ? 'TOTAL CONSOLIDADO' : 'TOTAL GRUPO',
      isGerencia ? `GERENCIA GENERAL (${t.execCount} Comerciales)` : `${dataset.directorName} (${t.execCount} Comerciales)`,
      '—',
      t.byQ.Q1.meta,
      t.byQ.Q1.utilidad,
      t.byQ.Q1.pct,
      t.byQ.Q2.meta,
      t.byQ.Q2.utilidad,
      t.byQ.Q2.pct,
      t.byQ.Q3.meta,
      t.byQ.Q3.utilidad,
      t.byQ.Q3.pct,
      t.byQ.Q4.meta,
      t.byQ.Q4.utilidad,
      t.byQ.Q4.pct,
      t.metaAnual,
      t.utilidadAnual,
      t.faltanteAnual,
      t.pctAnual,
      t.estado.label
    ]);
    totalRow.height = 26;
    totalRow.eachCell((c, colNum) => {
      c.font = { name: 'Arial', size: 10, bold: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
      c.border = {
        top: { style: 'medium', color: { argb: 'FF1A2B6B' } },
        bottom: { style: 'double', color: { argb: 'FF1A2B6B' } },
        left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
        right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
      };
      if (moneyCols.has(colNum)) {
        c.numberFormat = '$ #,##0';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (pctCols.has(colNum)) {
        c.numberFormat = '0.0%';
        c.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (colNum === 20) {
        c.alignment = { vertical: 'middle', horizontal: 'center' };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: t.estado.bg } };
        c.font = { name: 'Arial', size: 9, bold: true, color: { argb: t.estado.fg } };
      }
    });

    sheet.columns = [
      { width: 22 }, { width: 30 }, { width: 13 },
      { width: 18 }, { width: 18 }, { width: 11 },
      { width: 18 }, { width: 18 }, { width: 11 },
      { width: 18 }, { width: 18 }, { width: 11 },
      { width: 18 }, { width: 18 }, { width: 11 },
      { width: 22 }, { width: 22 }, { width: 20 }, { width: 12 }, { width: 18 }
    ];
  }

  window.exportQuarterlyUtilidadReportToExcel = async function (options) {
    const opts = options || {};
    if (typeof ExcelJS === 'undefined') {
      if (typeof alert === 'function') alert('Cargando librería de Excel, por favor intenta de nuevo en un momento.');
      return null;
    }

    const quarterSelection = String(opts.quarter || 'ALL').toUpperCase();
    const quartersToLoad = (quarterSelection === 'ALL' || quarterSelection === 'TODOS')
      ? QUARTER_ORDER
      : [QUARTERLY_QUOTA_CONFIG[quarterSelection] ? quarterSelection : getCurrentQuarterId()];

    // Asegurar que los meses del/los Q estén disponibles en API_UTILIDAD_MESES
    if (typeof window.fetchUtilidadForMonth === 'function') {
      const missingMonths = [];
      quartersToLoad.forEach(qId => {
        QUARTERLY_QUOTA_CONFIG[qId].months.forEach(m => {
          if (!window.API_UTILIDAD_MESES || !window.API_UTILIDAD_MESES[m.key] || !window.API_UTILIDAD_MESES[m.key].vendedores) {
            missingMonths.push(m.key);
          }
        });
      });
      if (missingMonths.length) {
        await Promise.all(missingMonths.map(mKey => window.fetchUtilidadForMonth(mKey)));
      }
    }

    const dataset = window.buildQuarterlyReportDataset(quarterSelection, opts.scope, opts.directorName);
    const workbook = new ExcelJS.Workbook();

    if (dataset.isAll) {
      appendConsolidatedAllQuartersSheet(workbook, dataset);
      QUARTER_ORDER.forEach(qId => {
        appendQuarterWorksheet(workbook, dataset.quarters[qId], dataset, QUARTERLY_QUOTA_CONFIG[qId].shortLabel);
      });
    } else {
      const qId = dataset.quarterSelection;
      appendQuarterWorksheet(workbook, dataset.quarters[qId], dataset, `Meta Utilidad ${qId}`);
    }

    const safeDirector = (dataset.directorName || 'Director')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_|_$/g, '');
    const periodSlug = dataset.isAll ? 'Todos_Los_Q' : dataset.quarterSelection;
    const filename = dataset.scope === 'gerencia'
      ? `Reporte_Meta_Utilidad_Gerencia_${periodSlug}_2026.xlsx`
      : `Reporte_Meta_Utilidad_Director_${safeDirector}_${periodSlug}_2026.xlsx`;

    const buffer = await workbook.xlsx.writeBuffer();
    if (!opts.returnBufferOnly && typeof document !== 'undefined' && typeof Blob !== 'undefined' && window.URL && window.URL.createObjectURL) {
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      a.click();
      window.URL.revokeObjectURL(url);
    }

    return { filename, buffer, dataset, sheetNames: workbook.worksheets.map(ws => ws.name) };
  };

  // ============================================================================
  // 10. MODAL INTERACTIVO DE FILTRO Y DESCARGA POR Q (GERENCIA Y DIRECTOR)
  // ============================================================================
  let quarterModalState = {
    scope: 'gerencia',
    directorName: '',
    selectedQuarter: getCurrentQuarterId()
  };

  function renderQuarterModalContent() {
    const modal = typeof document !== 'undefined' ? document.getElementById('quarter-utilidad-modal') : null;
    if (!modal) return;

    const dataset = window.buildQuarterlyReportDataset(
      quarterModalState.selectedQuarter,
      quarterModalState.scope,
      quarterModalState.directorName
    );
    const isGerencia = dataset.scope === 'gerencia';
    const isAll = dataset.isAll;
    const totals = isAll ? dataset.consolidated.totals : dataset.quarters[dataset.quarterSelection].totals;
    const metaValue = isAll ? totals.metaAnual : totals.metaQ;
    const utilValue = isAll ? totals.utilidadAnual : totals.utilidadQ;
    const pctValue = (isAll ? totals.pctAnual : totals.pctQ) * 100;

    const scopeLabel = isGerencia
      ? `Gerencia General · Todos los grupos (${totals.execCount} comerciales)`
      : `Director: ${dataset.directorName} · Tu equipo (${totals.execCount} comerciales)`;

    const optionsList = [
      { id: 'Q1', title: 'Q1', sub: 'Ene – Mar', hint: 'Ent $42M · Mas $28M · Jun $18M' },
      { id: 'Q2', title: 'Q2', sub: 'Abr – Jun', hint: 'Ent $48M · Mas $28M · Jun $18M' },
      { id: 'Q3', title: 'Q3', sub: 'Jul – Sep', hint: 'Ent $48M · Mas $28M · Jun $18M' },
      { id: 'Q4', title: 'Q4', sub: 'Oct – Dic', hint: 'Ent $53M · Mas $30M · Jun $20M' },
      { id: 'ALL', title: 'Todos los Q', sub: 'Q1 – Q4', hint: 'Consolidado + 4 hojas Q a Q' }
    ];

    const selectedSummaryText = isAll
      ? 'Generará un Excel con 5 hojas: Consolidado Anual Q1–Q4 + detalle mes a mes de Q1, Q2, Q3 y Q4 aplicando las metas de cada trimestre (Q4 con meta vigente $53M / $30M / $20M).'
      : (() => {
          const q = QUARTERLY_QUOTA_CONFIG[dataset.quarterSelection];
          const mq = q.monthlyQuotas;
          return `Aplicando metas mensuales de ${q.label}: Enterprise ${formatCOPInline(mq.Enterprise)} (Q: ${formatCOPInline(mq.Enterprise * 3)}) · Master ${formatCOPInline(mq.Master)} (Q: ${formatCOPInline(mq.Master * 3)}) · Junior ${formatCOPInline(mq.Junior)} (Q: ${formatCOPInline(mq.Junior * 3)}).`;
        })();

    const ctaLabel = isAll
      ? 'Descargar Excel (Todos los Q)'
      : `Descargar Excel (${dataset.quarterSelection})`;

    modal.innerHTML = `
      <div class="quarter-modal-card" role="dialog" aria-modal="true" aria-labelledby="quarter-modal-title" onclick="event.stopPropagation()">
        <div class="quarter-modal-header">
          <div>
            <div class="quarter-modal-eyebrow">META DE UTILIDAD TRIMESTRAL • API POWER BI</div>
            <h3 id="quarter-modal-title" class="quarter-modal-title">Descargar Informe de Utilidad por Q</h3>
            <div class="quarter-modal-scope">${escapeModalHtml(scopeLabel)}</div>
          </div>
          <button type="button" class="quarter-modal-close" onclick="closeQuarterUtilidadModal()" aria-label="Cerrar">×</button>
        </div>

        <div class="quarter-modal-section-label">Selecciona un trimestre (Q a Q) o descarga Todos los Q:</div>
        <div class="quarter-option-grid">
          ${optionsList.map(opt => {
            const active = quarterModalState.selectedQuarter === opt.id;
            return `<button type="button" class="quarter-option-btn ${active ? 'active' : ''} ${opt.id === 'ALL' ? 'quarter-option-btn--all' : ''}" onclick="selectQuarterUtilidadOption('${opt.id}')">
              <div class="quarter-option-title">${escapeModalHtml(opt.title)}</div>
              <div class="quarter-option-sub">${escapeModalHtml(opt.sub)}</div>
              <div class="quarter-option-hint">${escapeModalHtml(opt.hint)}</div>
            </button>`;
          }).join('')}
        </div>

        <div class="quarter-preview-box">
          <div class="quarter-preview-kpis">
            <div class="quarter-preview-kpi">
              <span>Meta Utilidad ${isAll ? 'Anual' : dataset.quarterSelection}</span>
              <strong>${formatCOPInline(metaValue)}</strong>
            </div>
            <div class="quarter-preview-kpi">
              <span>Utilidad Lograda API</span>
              <strong style="color:var(--corp-green)">${formatCOPInline(utilValue)}</strong>
            </div>
            <div class="quarter-preview-kpi">
              <span>% Cumplimiento</span>
              <strong>${pctValue.toFixed(1)}%</strong>
            </div>
            <div class="quarter-preview-kpi">
              <span>En Meta (≥100%)</span>
              <strong>${totals.metCount} / ${totals.execCount}</strong>
            </div>
          </div>
          <div class="quarter-preview-note">${escapeModalHtml(selectedSummaryText)}</div>
        </div>

        <div class="quarter-modal-footer">
          <button type="button" class="quarter-modal-cancel" onclick="closeQuarterUtilidadModal()">Cancelar</button>
          <button type="button" id="btn-confirm-quarter-export" class="btn-excel-export btn-excel-export--quarter" onclick="confirmQuarterUtilidadDownload()">
            <span>📥</span><span>${escapeModalHtml(ctaLabel)}</span>
          </button>
        </div>
      </div>
    `;
  }

  window.openQuarterUtilidadModal = function (scope, directorName) {
    if (typeof document === 'undefined') return;
    const scopeInfo = resolveQuarterScope(scope, directorName);
    quarterModalState = {
      scope: scopeInfo.scope,
      directorName: scopeInfo.directorName,
      selectedQuarter: quarterModalState.selectedQuarter || getCurrentQuarterId()
    };

    let modal = document.getElementById('quarter-utilidad-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'quarter-utilidad-modal';
      modal.className = 'quarter-modal-backdrop';
      modal.addEventListener('click', () => window.closeQuarterUtilidadModal());
      document.body.appendChild(modal);
    }
    renderQuarterModalContent();
    modal.style.display = 'flex';
  };

  window.selectQuarterUtilidadOption = function (quarterId) {
    const q = String(quarterId || 'ALL').toUpperCase();
    quarterModalState.selectedQuarter = (q === 'ALL' || QUARTERLY_QUOTA_CONFIG[q]) ? q : getCurrentQuarterId();
    renderQuarterModalContent();
  };

  window.closeQuarterUtilidadModal = function () {
    const modal = typeof document !== 'undefined' ? document.getElementById('quarter-utilidad-modal') : null;
    if (modal) modal.style.display = 'none';
  };

  window.confirmQuarterUtilidadDownload = async function () {
    const btn = typeof document !== 'undefined' ? document.getElementById('btn-confirm-quarter-export') : null;
    if (btn) {
      btn.disabled = true;
      btn.style.opacity = '0.7';
    }
    try {
      await window.exportQuarterlyUtilidadReportToExcel({
        quarter: quarterModalState.selectedQuarter,
        scope: quarterModalState.scope,
        directorName: quarterModalState.directorName
      });
      window.closeQuarterUtilidadModal();
    } catch (err) {
      console.error('Error exportando Meta de Utilidad por Q:', err);
      if (typeof alert === 'function') alert('No se pudo generar el Excel de Meta de Utilidad por Q: ' + (err && err.message ? err.message : err));
    } finally {
      if (btn) {
        btn.disabled = false;
        btn.style.opacity = '';
      }
    }
  };

  if (typeof document !== 'undefined' && typeof document.addEventListener === 'function') {
    document.addEventListener('keydown', (event) => {
      if (event && event.key === 'Escape') {
        const modal = document.getElementById('quarter-utilidad-modal');
        if (modal && modal.style.display === 'flex') {
          window.closeQuarterUtilidadModal();
        }
      }
    });
  }

})();