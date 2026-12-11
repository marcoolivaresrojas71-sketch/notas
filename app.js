    // Utilidades
    const $ = (id) => document.getElementById(id);
    const fileInput = $('fileInput');
    const sheetField = $('sheetField');
    const sheetSelect = $('sheetSelect');
    const statusEl = $('status');
    const tbody = $('tbody');
    const btnPrint = $('btnPrint');
    const includeWithdrawnEl = $('includeWithdrawn');

    let currentWorkbook = null; // workbook de SheetJS
    let currentFileName = '';

    function setStatus(msg, isError) {
      statusEl.textContent = msg || '';
      statusEl.className = 'status' + (isError ? ' error' : '');
    }

    function norm(v) {
      return String(v == null ? '' : v).trim().toLowerCase();
    }

    function isNum(v) {
      return typeof v === 'number' && isFinite(v);
    }

    function parseNumber(v) {
      if (isNum(v)) return v;
      if (typeof v === 'string') {
        const s = v.trim().replace(',', '.');
        if (s === '') return null;
        const n = Number(s);
        if (isFinite(n)) return n;
      }
      return null;
    }

    function fmtPct(n) {
      return (Math.round(n * 10) / 10).toFixed(1).replace('.', ',') + '%';
    }

    function fmtNum(n, decimals) {
      if (n === null || n === undefined || !isFinite(n)) return '-';
      const d = decimals != null ? decimals : 1;
      return Number(n).toFixed(d).replace('.', ',');
    }

    function median(values) {
      if (!values.length) return null;
      const sorted = values.slice().sort((a,b) => a-b);
      const mid = Math.floor(sorted.length / 2);
      return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
    }

    function stddev(values) {
      if (!values.length) return null;
      const mean = values.reduce((a,b) => a+b, 0) / values.length;
      const variance = values.reduce((a,b) => a + Math.pow(b - mean, 2), 0) / values.length; // poblacional
      return Math.sqrt(variance);
    }

    function escapeHtml(s) {
      return String(s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }
    function sheetToMatrix(ws) {
      // Devuelve una matriz de filas (arrays) usando SheetJS
      return XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    }

    function detectSubjectColumns(matrix) {
      // Busca la fila que contiene celdas 'XF' (sub-encabezado de notas)
      let subHeaderIdx = -1;
      for (let r = 0; r < Math.min(matrix.length, 40); r++) {
        const row = matrix[r] || [];
        let xfCount = 0;
        for (let c = 0; c < row.length; c++) {
          if (norm(row[c]) === 'xf') xfCount++;
        }
        if (xfCount >= 2) { subHeaderIdx = r; break; }
      }
      if (subHeaderIdx === -1) return { error: 'No se encontró una fila de encabezados con columnas "XF" (nota final). Verifica el formato del archivo.' };

      // Busca la fila de nombres de asignatura: la más cercana hacia arriba (hasta 5 filas)
      // que tenga texto no numérico distinto de los encabezados comunes.
      let subjectRowIdx = -1;
      for (let r = subHeaderIdx - 1; r >= Math.max(0, subHeaderIdx - 6); r--) {
        const row = matrix[r] || [];
        let nameCount = 0;
        for (let c = 0; c < row.length; c++) {
          const v = row[c];
          if (typeof v === 'string') {
            const t = v.trim();
            const ln = norm(t);
            if (t && !['primer semestre','segundo semestre','promedios','promedio','n1','n2','n3','n4','n5','n6','n7','n8','n9','x1','x2','xf'].includes(ln)) {
              nameCount++;
            }
          }
        }
        if (nameCount >= 1) { subjectRowIdx = r; break; }
      }
      if (subjectRowIdx === -1) {
        // fallback: usar la misma fila o la anterior inmediata
        subjectRowIdx = Math.max(0, subHeaderIdx - 2);
      }

      const subjectRow = matrix[subjectRowIdx] || [];
      const subHeaderRow = matrix[subHeaderIdx] || [];
      const maxCols = Math.max(subjectRow.length, subHeaderRow.length);

      // Propagar nombres de asignatura hacia la derecha (celdas combinadas quedan como null)
      const subjectAt = [];
      let last = '';
      for (let c = 0; c < maxCols; c++) {
        const v = subjectRow[c];
        if (typeof v === 'string' && v.trim() !== '') {
          last = v.trim();
        }
        subjectAt[c] = last;
      }

      // Recolectar columnas XF por asignatura y ubicar el promedio general del alumno.
      const cols = [];
      let averageCol = -1;
      for (let c = 0; c < subHeaderRow.length; c++) {
        if (norm(subHeaderRow[c]) === 'xf') {
          const subj = (subjectAt[c] || '').trim();
          if (!subj) continue;
          const ln = norm(subj);
          if (ln === 'promedio estudiante' || ln === 'promedio general' || ln === 'promedio final') {
            averageCol = c;
          } else {
            cols.push({ subject: subj, col: c });
          }
        }
      }

      if (cols.length === 0) {
        return { error: 'No se detectaron columnas de asignaturas con nota final (XF).' };
      }

      return { cols, subHeaderIdx, subjectRowIdx, averageCol };
    }

    function cellRef(r, c) {
      // r,c base 0 -> A1
      return XLSX.utils.encode_cell({ r: r, c: c });
    }

    function isRedRgb(rgb) {
      if (typeof rgb !== 'string' || rgb.length < 6) return false;
      const hex = rgb.length === 8 ? rgb.slice(2) : (rgb.length === 6 ? rgb : rgb.slice(-6));
      if (hex.length !== 6) return false;
      const rr = parseInt(hex.slice(0,2), 16);
      const gg = parseInt(hex.slice(2,4), 16);
      const bb = parseInt(hex.slice(4,6), 16);
      if (isNaN(rr) || isNaN(gg) || isNaN(bb)) return false;
      // Rojo: canal rojo alto, otros bajos (cubre FF0000, rojo oscuro, etc.)
      return rr >= 140 && gg <= 120 && bb <= 120;
    }

    function isWithdrawnRow(ws, r, nameCol, numCol) {
      // Considera "retirado" si el nombre (o N°/RUN) está tachado o en rojo.
      // También si el nombre contiene marca explícita "(retirado/a)".
      if (!ws) return false;
      // Marca textual explícita
      const nameAddr = cellRef(r, nameCol);
      const nameCell = ws[nameAddr];
      if (nameCell && typeof nameCell.v === 'string') {
        const nv = norm(nameCell.v);
        if (nv.includes('(retirado') || nv.includes('retirada)') || nv.includes('(retirada')) return true;
      }
      const colsToCheck = [nameCol, numCol, 0, 1, 2, 3, 4, 5, 6, 7, 8]; // revisar primeras columnas
      for (const c of colsToCheck) {
        const addr = cellRef(r, c);
        const cell = ws[addr];
        if (!cell || !cell.s) continue;
        const font = cell.s.font || {};
        if (font.strike) return true;
        const color = font.color || {};
        if (isRedRgb(color.rgb)) return true;
        // Algunos formatos guardan el color en lugares alternativos
        if (font.color && typeof font.color === 'object') {
          if (isRedRgb(font.color.rgb)) return true;
        }
      }
      return false;
    }

    function detectStudentRows(matrix, subHeaderIdx, ws, withdrawnSet, includeWithdrawn) {
      // Busca filas de estudiantes después del subheader.
      // Criterio: columna B (índice 2) tiene nombre (string) y columna A (índice 0) tiene número o hay nombre.
      const rows = [];
      const withdrawnRows = [];
      let nameCol = 2; // "Estudiantes" suele estar en índice 2
      let numCol = 0;

      // Intentar detectar columnas por encabezado
      for (let r = Math.max(0, subHeaderIdx - 2); r <= subHeaderIdx; r++) {
        const row = matrix[r] || [];
        for (let c = 0; c < row.length; c++) {
          const ln = norm(row[c]);
          if (ln === 'estudiantes' || ln === 'estudiante' || ln === 'nombre' || ln === 'nombres') nameCol = c;
          if (ln === 'n°' || ln === 'nº' || ln === 'n' || ln === 'no') numCol = c;
        }
      }

      for (let r = subHeaderIdx + 1; r < matrix.length; r++) {
        const row = matrix[r] || [];
        const name = row[nameCol];
        const num = row[numCol];
        const nameStr = typeof name === 'string' ? name.trim() : '';
        if (!nameStr) continue;
        // evitar filas de totales/resumen
        const ln = norm(nameStr);
        if (ln.startsWith('promedio') || ln.startsWith('total') || ln === '%') continue;
        // debe parecer fila de alumno: tiene número de lista o al menos un nombre con espacio
        const hasNum = isNum(num) || (typeof num === 'string' && /^\d+$/.test(num.trim()));
        const looksLikeName = nameStr.length >= 3;
        if (looksLikeName && (hasNum || nameStr.includes(' '))) {
          const byStyle = withdrawnSet && withdrawnSet.has(r);
          const byCell = isWithdrawnRow(ws, r, nameCol, numCol);
          const nameLower = norm(nameStr);
          const byText = nameLower.includes('retirad'); // marca textual por si acaso
          const isWithdrawn = byStyle || byCell || byText;
          if (isWithdrawn) withdrawnRows.push(r);
          if (!isWithdrawn || includeWithdrawn) {
            rows.push(r);
          }
        }
      }
      return { rows, withdrawnRows, nameCol, numCol };
    }
    function extractMeta(matrix) {
      const meta = { colegio: '-', curso: '-', profe: '-', periodo: '-', fecha: '-' };
      const valueAfterLabel = (row, col, value) => {
        const inlineValue = value.includes(':') ? value.replace(/^[^:]*:\s*/, '').trim() : '';
        if (inlineValue) return inlineValue;
        for (let c = col + 1; c < row.length; c++) {
          if (row[c] != null && String(row[c]).trim()) return String(row[c]).trim();
        }
        return '';
      };
      const parseDate = (value) => {
        if (isNum(value)) {
          const d = XLSX.SSF && XLSX.SSF.parse_date_code ? XLSX.SSF.parse_date_code(value) : null;
          return d ? String(d.d).padStart(2, '0') + '/' + String(d.m).padStart(2, '0') + '/' + d.y : String(value);
        }
        return String(value).trim();
      };
      const maxR = Math.min(matrix.length, 15);
      for (let r = 0; r < maxR; r++) {
        const row = matrix[r] || [];
        for (let c = 0; c < row.length; c++) {
          const v = row[c];
          const ln = norm(v);
          if (ln.includes('colegio') && typeof v === 'string' && v.trim().length > 5) {
            meta.colegio = v.trim();
          }
          if (typeof v === 'string' && /^curso\s*(?::|$)/i.test(v.trim())) {
            const value = valueAfterLabel(row, c, v.trim());
            if (value) meta.curso = value;
          }
          if (typeof v === 'string' && /^profesor(?:\(a\))?\s*jefe\s*(?::|$)/i.test(v.trim())) {
            const value = valueAfterLabel(row, c, v.trim());
            if (value) meta.profe = value;
          }
          if (typeof v === 'string' && /^per[ií]odo\s*(?::|$)/i.test(v.trim())) {
            const value = valueAfterLabel(row, c, v.trim());
            if (value) meta.periodo = value;
          }
          if (typeof v === 'string' && /^fecha\s*(?::|$)/i.test(v.trim())) {
            const value = valueAfterLabel(row, c, v.trim());
            if (value) meta.fecha = parseDate(value);
          }
        }
      }
      return meta;
    }

    function computeStats(matrix, ws, withdrawnSet) {
      const detection = detectSubjectColumns(matrix);
      if (detection.error) return { error: detection.error };

      const { cols, subHeaderIdx, averageCol } = detection;
      const includeWithdrawn = !!(includeWithdrawnEl && includeWithdrawnEl.checked);
      const { rows, withdrawnRows } = detectStudentRows(matrix, subHeaderIdx, ws, withdrawnSet, includeWithdrawn);
      if (rows.length === 0) {
        return { error: 'No se encontraron filas de estudiantes en la hoja. Verifica que la hoja contenga la lista de alumnos.' };
      }

      const subjects = [];
      for (const item of cols) {
        let bajo = 0, medio = 0, alto = 0, total = 0;
        const values = [];
        let pendientes = 0;
        let r39 = 0, r49 = 0, r59 = 0, r70 = 0;
        for (const r of rows) {
          const row = matrix[r] || [];
          const val = parseNumber(row[item.col]);
          // Pendiente: sin nota final registrada (vacío, no numérico o 0)
          if (val === null || val === 0 || val < 1 || val > 7) {
            pendientes++;
            continue;
          }
          total++;
          values.push(val);
          if (val <= 3.9) { bajo++; r39++; }
          else if (val <= 4.9) { medio++; r49++; }
          else if (val <= 5.9) { medio++; r59++; }
          else { alto++; r70++; } // <= 7.0
        }
        const pct = (n) => total ? (n * 100 / total) : 0;
        const avg = values.length ? values.reduce((a,b)=>a+b,0) / values.length : null;
        subjects.push({
          name: item.subject,
          total, bajo, medio, alto,
          pBajo: pct(bajo), pMedio: pct(medio), pAlto: pct(alto),
          min: values.length ? Math.min(...values) : null,
          max: values.length ? Math.max(...values) : null,
          avg,
          mediana: median(values),
          desv: stddev(values),
          r39, r49, r59, r70,
          pendientes,
          retirados: withdrawnRows.length,
          considered: rows.length
        });
      }

      // Mostrar todas las asignaturas detectadas (incluidas las sin notas)
      const withData = subjects;

      // Estadística general del curso basada en el promedio final del alumno (XF de "Promedio estudiante")
      // Si no existe esa columna, se usa el promedio de los XF por alumno calculado desde las asignaturas detectadas.
      const generalValues = [];
      let generalPendientes = 0;
      for (const r of rows) {
        const row = matrix[r] || [];
        let val = null;
        if (averageCol >= 0) {
          val = parseNumber(row[averageCol]);
        } else {
          // fallback: promedio de notas XF válidas del alumno en las asignaturas detectadas
          const vals = [];
          for (const item of cols) {
            const vv = parseNumber(row[item.col]);
            if (vv !== null && vv !== 0 && vv >= 1 && vv <= 7) vals.push(vv);
          }
          if (vals.length) val = vals.reduce((a,b)=>a+b,0) / vals.length;
        }
        if (val === null || val === 0 || val < 1 || val > 7) {
          generalPendientes++;
          continue;
        }
        generalValues.push(val);
      }
      let gR39=0,gR49=0,gR59=0,gR70=0;
      for (const v of generalValues) {
        if (v <= 3.9) gR39++; else if (v <= 4.9) gR49++; else if (v <= 5.9) gR59++; else gR70++;
      }
      const general = {
        considered: rows.length,
        retirados: withdrawnRows.length,
        total: generalValues.length,
        min: generalValues.length ? Math.min(...generalValues) : null,
        max: generalValues.length ? Math.max(...generalValues) : null,
        avg: generalValues.length ? generalValues.reduce((a,b)=>a+b,0)/generalValues.length : null,
        mediana: median(generalValues),
        desv: stddev(generalValues),
        r39: gR39, r49: gR49, r59: gR59, r70: gR70,
        pendientes: generalPendientes
      };

      const meta = extractMeta(matrix);
      meta.studentCount = rows.length;
      meta.withdrawnCount = withdrawnRows.length;
      return { subjects: withData, meta, totalRows: rows.length, detected: cols.length, withdrawnCount: withdrawnRows.length, general };
    }
    function render(result, fileName, sheetName) {
      const { subjects, meta, totalRows, detected } = result;

      // Meta
      $('metaPanel').style.display = 'block';
      $('fileBadge').textContent = fileName + ' · ' + sheetName;
      $('mColegio').textContent = meta.colegio || '-';
      $('mCurso').textContent = meta.curso || '-';
      $('mProfe').textContent = meta.profe || '-';
      $('mPeriodo').textContent = meta.periodo || '-';
      $('mFecha').textContent = meta.fecha || '-';
      const inc = !!(includeWithdrawnEl && includeWithdrawnEl.checked);
      const withdrawn = meta.withdrawnCount || 0;
      const considered = meta.studentCount || 0;
      // si se incluyen retirados, "considered" ya los contiene; la lista total es la misma cantidad
      const listaTotal = inc ? considered : (considered + withdrawn);
      $('mLista').textContent = listaTotal ? (listaTotal + ' alumnos') : '-';
      $('mConsiderados').textContent = considered ? (considered + (inc && withdrawn ? ' (incluye retirados)' : '')) : '-';
      $('mRetirados').textContent = withdrawn ? (withdrawn + (inc ? ' (incluidos)' : ' (excluidos)')) : '0';

      // Table
      if (!subjects.length) {
        tbody.innerHTML = '<tr><td colspan="8" class="empty"><strong>No se encontraron asignaturas con notas finales.</strong><br>Revisa que el archivo tenga columnas "XF" con notas numéricas.</td></tr>';
        $('countBadge').textContent = 'Sin datos';
        $('summary').style.display = 'none';
        $('footNote').textContent = '';
        $('tfoot').style.display = 'none';
        $('tfoot').innerHTML = '';
        return;
      }

      tbody.innerHTML = subjects.map(s => `
        <tr>
          <td class="subject">${escapeHtml(s.name)}</td>
          <td class="num">${s.total}</td>
          <td class="num"><span class="pill pill-red">${s.bajo}</span></td>
          <td class="num">${fmtPct(s.pBajo)}</td>
          <td class="num"><span class="pill pill-yellow">${s.medio}</span></td>
          <td class="num">${fmtPct(s.pMedio)}</td>
          <td class="num"><span class="pill pill-green">${s.alto}</span></td>
          <td class="num">${fmtPct(s.pAlto)}</td>
        </tr>
      `).join('');

      // Totales generales
      const tot = subjects.reduce((a, s) => ({
        total: a.total + s.total,
        bajo: a.bajo + s.bajo,
        medio: a.medio + s.medio,
        alto: a.alto + s.alto
      }), { total: 0, bajo: 0, medio: 0, alto: 0 });
      const tfoot = $('tfoot');
      if (tot.total > 0) {
        const p = (n) => tot.total ? (n * 100 / tot.total) : 0;
        tfoot.style.display = 'table-footer-group';
        tfoot.innerHTML = `
          <tr style="background:#f7f9fc; font-weight:700; border-top:2px solid #d7e3f2;">
            <td class="subject">TOTAL GENERAL</td>
            <td class="num">${tot.total}</td>
            <td class="num"><span class="pill pill-red">${tot.bajo}</span></td>
            <td class="num">${fmtPct(p(tot.bajo))}</td>
            <td class="num"><span class="pill pill-yellow">${tot.medio}</span></td>
            <td class="num">${fmtPct(p(tot.medio))}</td>
            <td class="num"><span class="pill pill-green">${tot.alto}</span></td>
            <td class="num">${fmtPct(p(tot.alto))}</td>
          </tr>`;
      } else {
        tfoot.style.display = 'none';
        tfoot.innerHTML = '';
      }

      $('countBadge').textContent = subjects.length + ' asignatura' + (subjects.length === 1 ? '' : 's');

      // Summary (porcentaje promedio entre asignaturas, solo las que tienen notas)
      const withGrades = subjects.filter(s => s.total > 0);
      const avg = (key) => withGrades.length ? (withGrades.reduce((a, s) => a + s[key], 0) / withGrades.length) : 0;
      $('summary').style.display = 'grid';
      $('sAsignaturas').textContent = withGrades.length;
      $('sBajo').textContent = fmtPct(avg('pBajo'));
      $('sMedio').textContent = fmtPct(avg('pMedio'));
      $('sAlto').textContent = fmtPct(avg('pAlto'));

      const includeRet = !!(includeWithdrawnEl && includeWithdrawnEl.checked);
      const retNote = meta.withdrawnCount ? (' ' + (includeRet ? 'Se incluyeron ' : 'Se excluyeron ') + meta.withdrawnCount + ' alumno(s) retirado(s) (nombre tachado o en rojo).') : '';
      $('footNote').textContent = 'Nota: se consideran las notas finales anuales (XF) numéricas entre 1,0 y 7,0. Las celdas vacías o con valor 0 no se contabilizan. Se detectaron ' + detected + ' columnas XF y ' + totalRows + ' alumnos considerados.' + retNote;

      // General del curso
      renderGeneral(result.general);

      // Detalle estadístico
      renderDetail(subjects, meta);

      if (btnPrint) btnPrint.disabled = false;
    }

    function renderDetail(subjects, meta) {
      const panel = $('detailPanel');
      const tbodyD = $('tbodyDetail');
      if (!subjects.length) {
        panel.style.display = 'none';
        return;
      }
      panel.style.display = 'block';
      $('detailBadge').textContent = subjects.length + ' asignatura' + (subjects.length === 1 ? '' : 's');
      tbodyD.innerHTML = subjects.map(s => `
        <tr>
          <td class="subject">${escapeHtml(s.name)}</td>
          <td class="num">${s.considered}</td>
          <td class="num">${fmtNum(s.min, 1)}</td>
          <td class="num">${fmtNum(s.max, 1)}</td>
          <td class="num" style="font-weight:700;">${fmtNum(s.avg, 1)}</td>
          <td class="num">${fmtNum(s.mediana, 1)}</td>
          <td class="num">${fmtNum(s.desv, 3)}</td>
          <td class="num"><span class="pill pill-red">${s.r39}</span></td>
          <td class="num"><span class="pill pill-yellow">${s.r49}</span></td>
          <td class="num"><span class="pill pill-yellow">${s.r59}</span></td>
          <td class="num"><span class="pill pill-green">${s.r70}</span></td>
          <td class="num">${s.pendientes > 0 ? '<span class="pill" style="background:#f3f4f6;color:#374151;">'+s.pendientes+'</span>' : '<span class="muted">0</span>'}</td>
          <td class="num muted">${s.retirados}</td>
        </tr>
      `).join('');
    }

    function renderGeneral(g) {
      const panel = $('courseGeneral');
      const body = $('tbodyGeneral');
      if (!g || !g.considered) { panel.style.display = 'none'; return; }
      panel.style.display = 'block';
      body.innerHTML = `
        <tr>
          <td class="num" style="font-weight:700;">${g.considered}</td>
          <td class="num">${fmtNum(g.min, 1)}</td>
          <td class="num">${fmtNum(g.max, 1)}</td>
          <td class="num" style="font-weight:800; color:#173f6a;">${fmtNum(g.avg, 1)}</td>
          <td class="num">${fmtNum(g.mediana, 1)}</td>
          <td class="num">${fmtNum(g.desv, 3)}</td>
          <td class="num"><span class="pill pill-red">${g.r39}</span></td>
          <td class="num"><span class="pill pill-yellow">${g.r49}</span></td>
          <td class="num"><span class="pill pill-yellow">${g.r59}</span></td>
          <td class="num"><span class="pill pill-green">${g.r70}</span></td>
          <td class="num">${g.pendientes > 0 ? '<span class="pill" style="background:#f3f4f6;color:#374151;">'+g.pendientes+'</span>' : '<span class="muted">0</span>'}</td>
          <td class="num muted">${g.retirados}</td>
        </tr>`;
    }

    function renderError(msg, fileName, sheetName) {
      $('metaPanel').style.display = fileName ? 'block' : 'none';
      if (fileName) $('fileBadge').textContent = fileName + (sheetName ? ' · ' + sheetName : '');
      tbody.innerHTML = '<tr><td colspan="8" class="empty"><strong>No se pudo analizar el archivo.</strong><br>' + escapeHtml(msg) + '</td></tr>';
      $('countBadge').textContent = 'Error';
      $('summary').style.display = 'none';
      $('footNote').textContent = '';
      $('tfoot').style.display = 'none';
      $('tfoot').innerHTML = '';
      $('detailPanel').style.display = 'none';
      const cg = document.getElementById('courseGeneral');
      if (cg) cg.style.display = 'none';
      if (btnPrint) btnPrint.disabled = true;
    }

    async function analyzeCurrentSheet() {
      if (!currentWorkbook) return;
      const sheetName = sheetSelect.value || currentWorkbook.SheetNames[0];
      const ws = currentWorkbook.Sheets[sheetName];
      if (!ws) { renderError('No se pudo leer la hoja seleccionada.', currentFileName, sheetName); return; }
      const matrix = sheetToMatrix(ws);

      // Detectar retirados por estilo (tachado/rojo) desde el zip del xlsx
      let withdrawnSet = new Set();
      if (currentWorkbook.__buffer && currentFileName && !/\.csv$/i.test(currentFileName)) {
        withdrawnSet = await detectWithdrawnRowSet(currentWorkbook.__buffer, sheetName);
      }

      const result = computeStats(matrix, ws, withdrawnSet);
      if (result.error) {
        renderError(result.error, currentFileName, sheetName);
        setStatus('No se pudo analizar la hoja "' + sheetName + '": ' + result.error, true);
      } else {
        render(result, currentFileName, sheetName);
        const ignored = result.detected - result.subjects.length;
        let msg = 'Hoja "' + sheetName + '" analizada correctamente: ' + result.subjects.length + ' asignatura(s) con datos.';
        if (ignored > 0) msg += ' (' + ignored + ' asignatura(s) sin notas se omitieron.)';
        if (result.withdrawnCount > 0) {
          const inc = !!(includeWithdrawnEl && includeWithdrawnEl.checked);
          msg += inc
            ? ' Se incluyeron ' + result.withdrawnCount + ' alumno(s) retirado(s) (tachado/rojo) en la estadística.'
            : ' Se excluyeron ' + result.withdrawnCount + ' alumno(s) retirado(s) (tachado/rojo).';
        } else {
          msg += ' No se detectaron alumnos retirados por formato (tachado/rojo).';
        }
        setStatus(msg, false);
      }
    }

    async function detectWithdrawnRowSet(buffer, sheetName) {
      // Lee estilos del XLSX (zip) para detectar filas tachadas/en rojo.
      // Retorna un Set de índices de fila (base 0, como en la matriz).
      const result = new Set();
      if (typeof JSZip === 'undefined') return result;
      try {
        const zip = await JSZip.loadAsync(buffer);
        const stylesFile = zip.file('xl/styles.xml');
        if (!stylesFile) return result;
        const stylesXml = await stylesFile.async('string');
        const styleDoc = new DOMParser().parseFromString(stylesXml, 'application/xml');
        const byTag = (doc, name) => {
          let els = Array.from(doc.getElementsByTagName(name));
          if (els.length === 0) els = Array.from(doc.getElementsByTagNameNS('*', name));
          return els;
        };

        // Construir mapa de fontId -> {strike, red}
        const fonts = byTag(styleDoc, 'font');
        const fontFlags = fonts.map(font => {
          // <strike/> puede existir con val="0" (no tachado) en algunos xlsx
          let strike = false;
          const strikeEl = byTag(font, 'strike')[0];
          if (strikeEl) {
            const v = strikeEl.getAttribute('val');
            strike = (v === null || v === '' || v === '1' || v === 'true');
          }
          let red = false;
          const color = byTag(font, 'color')[0];
          if (color) {
            const rgb = color.getAttribute('rgb') || '';
            if (isRedRgb(rgb)) red = true;
          }
          return { strike, red };
        });

        // cellXfs: map xf index -> fontId
        const cellXfsEl = byTag(styleDoc, 'cellXfs')[0];
        const xfs = cellXfsEl ? byTag(cellXfsEl, 'xf') : [];
        const xfFlags = xfs.map(xf => {
          const fontId = parseInt(xf.getAttribute('fontId') || '0', 10);
          return fontFlags[fontId] || { strike: false, red: false };
        });

        // Resolver nombre de hoja -> archivo
        const wbFile = zip.file('xl/workbook.xml');
        const relsFile = zip.file('xl/_rels/workbook.xml.rels');
        if (!wbFile || !relsFile) return result;
        const wbDoc = new DOMParser().parseFromString(await wbFile.async('string'), 'application/xml');
        const relsDoc = new DOMParser().parseFromString(await relsFile.async('string'), 'application/xml');

        const rels = {};
        byTag(relsDoc, 'Relationship').forEach(rel => {
          rels[rel.getAttribute('Id')] = rel.getAttribute('Target');
        });

        const sheets = byTag(wbDoc, 'sheet');
        let target = null;
        for (const sh of sheets) {
          const name = sh.getAttribute('name');
          if (name === sheetName) {
            const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
            const t = rels[rid] || '';
            if (t.startsWith('/')) target = t.slice(1);
            else if (t.startsWith('xl/')) target = t;
            else target = 'xl/' + t;
            break;
          }
        }
        if (!target) return result;
        const sheetFile = zip.file(target);
        if (!sheetFile) return result;
        const sheetXml = await sheetFile.async('string');
        const sheetDoc = new DOMParser().parseFromString(sheetXml, 'application/xml');

        // Revisar filas: se considera retirada si las celdas de identificación (A-D: N°, RUN, Nombre, primera nota)
        // están tachadas o en rojo. Se exige que al menos 2 de esas columnas estén marcadas para evitar falsos positivos.
        const rowEls = byTag(sheetDoc, 'row');
        for (const rowEl of rowEls) {
          const rNum = parseInt(rowEl.getAttribute('r') || '0', 10); // 1-based
          if (!rNum) continue;
          const cells = byTag(rowEl, 'c');
          let marked = 0;
          let nameMarked = false;
          for (const cell of cells) {
            const ref = cell.getAttribute('r') || '';
            const m = ref.match(/^([A-Z]+)(\d+)$/i);
            if (!m) continue;
            const colLetters = m[1].toUpperCase();
            let colIdx = 0;
            for (let i = 0; i < colLetters.length; i++) colIdx = colIdx * 26 + (colLetters.charCodeAt(i) - 64);
            colIdx = colIdx - 1; // 0-based
            if (colIdx > 3) continue; // A-D: N°, RUN, Nombre, siguiente

            const sAttr = cell.getAttribute('s');
            if (sAttr == null || sAttr === '') continue;
            const sIdx = parseInt(sAttr, 10);
            if (isNaN(sIdx)) continue;
            const flag = xfFlags[sIdx];
            if (!flag) continue;
            if (flag.strike || flag.red) {
              marked++;
              if (colIdx === 2) nameMarked = true; // columna Nombre (C)
            }
          }
          if (nameMarked && marked >= 2) result.add(rNum - 1); // a base 0 (índice en matriz)
        }
      } catch (e) {
        console.warn('No se pudieron leer estilos para detectar retirados:', e);
      }
      return result;
    }

    async function loadWorkbookFromArrayBuffer(buffer, fileName) {
      try {
        // Copiar buffer antes de que XLSX lo lea (evita problemas si queda detached)
        const bufferCopy = (buffer instanceof ArrayBuffer) ? buffer.slice(0) : buffer;
        const wb = XLSX.read(bufferCopy.slice ? bufferCopy.slice(0) : bufferCopy, { type: 'array', cellDates: false });
        currentWorkbook = wb;
        currentFileName = fileName;
        // cache buffer for style detection
        currentWorkbook.__buffer = bufferCopy;

        // Mantener la hoja antigua como predeterminada si existe; en libros por curso,
        // seleccionar la primera hoja que tenga encabezados y alumnos analizables.
        const preferred = wb.SheetNames.find(n => norm(n) === 'calificaciones');
        sheetSelect.innerHTML = '';
        wb.SheetNames.forEach(name => {
          const opt = document.createElement('option');
          opt.value = name;
          opt.textContent = name;
          sheetSelect.appendChild(opt);
        });
        const firstAnalyzable = wb.SheetNames.find(name => {
          const matrix = sheetToMatrix(wb.Sheets[name]);
          const detection = detectSubjectColumns(matrix);
          if (detection.error) return false;
          return detectStudentRows(matrix, detection.subHeaderIdx, wb.Sheets[name], null, false).rows.length > 0;
        });
        const initialSheet = preferred || firstAnalyzable || wb.SheetNames[0];
        sheetSelect.value = initialSheet;
        sheetSelect.disabled = wb.SheetNames.length <= 1;
        sheetField.style.display = wb.SheetNames.length > 1 ? 'flex' : 'none';

        await analyzeCurrentSheet();
      } catch (err) {
        console.error(err);
        renderError('El archivo no se pudo leer. Asegúrate de que sea un XLSX/XLS/CSV válido. Detalle: ' + (err && err.message ? err.message : err), fileName);
        setStatus('Error al leer el archivo.', true);
      }
    }

    fileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      setStatus('Leyendo "' + file.name + '"...', false);
      const reader = new FileReader();
      reader.onload = async (ev) => {
        await loadWorkbookFromArrayBuffer(ev.target.result, file.name);
      };
      reader.onerror = () => {
        setStatus('No se pudo leer el archivo.', true);
      };
      reader.readAsArrayBuffer(file);
    });

    sheetSelect.addEventListener('change', async () => {
      if (currentWorkbook) await analyzeCurrentSheet();
    });

    if (btnPrint) {
      btnPrint.addEventListener('click', () => {
        window.print();
      });
    }

    if (includeWithdrawnEl) {
      includeWithdrawnEl.addEventListener('change', async () => {
        if (currentWorkbook) await analyzeCurrentSheet();
      });
    }

    // Soporte arrastrar y soltar sobre el input/área
    document.addEventListener('dragover', (e) => { e.preventDefault(); });
    document.addEventListener('drop', (e) => {
      e.preventDefault();
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (!file) return;
      // Asignar al input para coherencia visual (puede fallar en algunos navegadores, no crítico)
      try { const dt = new DataTransfer(); dt.items.add(file); fileInput.files = dt.files; } catch (_) {}
      setStatus('Leyendo "' + file.name + '"...', false);
      const reader = new FileReader();
      reader.onload = async (ev) => loadWorkbookFromArrayBuffer(ev.target.result, file.name);
      reader.readAsArrayBuffer(file);
    });
  
