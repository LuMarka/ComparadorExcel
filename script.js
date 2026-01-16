let dataContable = [];
let dataBanco = [];
let resultadosFinales = []; // Nueva variable para guardar lo que vamos a exportar

const btn = document.getElementById('btnConciliar');
const btnExportar = document.getElementById('btnExportar');
const inputContable = document.getElementById('fileContable');
const inputBanco = document.getElementById('fileBanco');

function procesarExcel(file, callback) {
    const reader = new FileReader();
    reader.onload = (e) => {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.SheetNames[0];
        const jsonData = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheet]);
        callback(jsonData);
    };
    reader.readAsArrayBuffer(file);
}

inputContable.addEventListener('change', (e) => {
    if (e.target.files[0]) {
        procesarExcel(e.target.files[0], (data) => {
            dataContable = data;
            verificarBoton();
        });
    }
});

inputBanco.addEventListener('change', (e) => {
    if (e.target.files[0]) {
        procesarExcel(e.target.files[0], (data) => {
            dataBanco = data;
            verificarBoton();
        });
    }
});

function verificarBoton() {
    if (dataContable.length > 0 && dataBanco.length > 0) btn.disabled = false;
}

// Lógica de comparación
btn.addEventListener('click', () => {
    const tbody = document.querySelector('#tablaResultados tbody');
    tbody.innerHTML = '';
    resultadosFinales = []; // Limpiar resultados anteriores
    let conciliados = 0;

    dataContable.forEach(reg => {
        const montoC = parseFloat(reg.Monto);
        const fechaC = String(reg.Fecha).trim();

        const coincidencia = dataBanco.find(b => {
            const montoB = parseFloat(b.Monto);
            const fechaB = String(b.Fecha).trim();
            return montoB === montoC && fechaB === fechaC;
        });

        const estadoStr = coincidencia ? 'Conciliado' : 'Pendiente';
        
        // Guardar para la exportación
        resultadosFinales.push({
            Fecha: fechaC,
            Referencia: reg.Referencia || reg.Concepto || 'S/R',
            Monto: montoC,
            Estado: estadoStr,
            Observacion: coincidencia ? 'OK' : 'No encontrado en extracto bancario'
        });

        // Mostrar en la tabla web
        const tr = document.createElement('tr');
        tr.className = coincidencia ? 'row-match' : 'row-missing';
        tr.innerHTML = `
            <td>${fechaC}</td>
            <td>${reg.Referencia || reg.Concepto || 'S/R'}</td>
            <td>$ ${montoC.toLocaleString('es-AR')}</td>
            <td class="${coincidencia ? 'text-success' : 'text-danger'}">${estadoStr}</td>
        `;
        tbody.appendChild(tr);
        if (coincidencia) conciliados++;
    });

    // Actualizar vista y mostrar botón de descarga
    document.getElementById('sumContable').innerText = dataContable.length;
    document.getElementById('sumOk').innerText = conciliados;
    document.getElementById('sumDiff').innerText = dataContable.length - conciliados;
    document.getElementById('resultsArea').style.display = 'block';
    btnExportar.style.display = 'block'; // Mostramos el botón de descargar
});

// FUNCIÓN PARA DESCARGAR EL EXCEL
btnExportar.addEventListener('click', () => {
    // 1. Crear una hoja de trabajo (Worksheet) a partir de nuestros resultados
    const ws = XLSX.utils.json_to_sheet(resultadosFinales);
    
    // 2. Crear un libro de trabajo (Workbook)
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Resultado Conciliación");
    
    // 3. Generar el archivo y disparar la descarga
    const fechaHoy = new Date().toISOString().slice(0,10);
    XLSX.writeFile(wb, `Conciliacion_${fechaHoy}.xlsx`);
});