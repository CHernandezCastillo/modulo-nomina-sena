// ----------------------------------------------------
// --- PARÁMETROS LEGALES DE COLOMBIA ---
// ----------------------------------------------------
const SMMLV = 1300000;      
const AUX_TRANSPORTE = 162000; 
const UVT = 47065;          
const DIAS_NOMINA = 30;     
const IBC_INTEGRAL_FACTOR = 0.7; 
const SALARIO_INTEGRAL_MINIMO = 13 * SMMLV; 

// Tasas Fijas SGSI / Parafiscales
const TASA_SALUD_TRAB = 0.04;
const TASA_PENSION_TRAB = 0.04;

// Factores de Horas Extra
const FACTOR_HED = 1.25; 
const FACTOR_HEN = 1.75; 
const FACTOR_HD = 1.75; 

let employees = [];

// ----------------------------------------------------
// --- UTILIDAD DE LIMPIEZA DE FECHA ---
// ----------------------------------------------------

/**
 * Intenta limpiar y formatear cualquier valor de fecha al formato estándar YYYY-MM-DD.
 */
function cleanAndFormatDate(fIngreso) {
    if (!fIngreso) return '';

    // 1. Ya es un objeto Date (del XLSX)
    if (fIngreso instanceof Date) {
        // Usa UTC para evitar problemas de zona horaria que cambien el día
        return fIngreso.toISOString().split('T')[0];
    }
    
    // 2. Número serial de Excel (del XLSX)
    if (typeof fIngreso === 'number' && fIngreso > 25569) { // 25569 es la fecha de inicio de Excel (1970)
        // Convertir número de serie de Excel a fecha, ajustando para zona horaria
        const excelDate = new Date(Math.round((fIngreso - 25569) * 86400 * 1000));
        return excelDate.toISOString().split('T')[0];
    }
    
    // Convertir a string y limpiar espacios
    let dateStr = String(fIngreso).trim();

    // 3. Ya está en formato correcto YYYY-MM-DD
    if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        return dateStr;
    }
    
    // 4. Formatos comunes Latam (DD/MM/YYYY o DD-MM-YYYY)
    let match = dateStr.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
    if (match) {
        const [_, d, m, y] = match;
        // Acolchar a dos dígitos
        const pad = (n) => String(n).padStart(2, '0');
        // Asume DD-MM-YYYY (LatAm/European) para la mayoría de archivos generados localmente
        return `${y}-${pad(m)}-${pad(d)}`; 
    }
    
    // 5. Fallback: intentar crear un objeto Date con el string que queda y formatear
    const dateObj = new Date(dateStr);
    if (!isNaN(dateObj) && dateObj.getFullYear() > 1900) {
        return dateObj.toISOString().split('T')[0];
    }

    // Si todo falla
    return '';
}


// ----------------------------------------------------
// --- PERSISTENCIA (localStorage) y UTILIDADES ---
// ----------------------------------------------------

function loadEmployees() {
    const storedEmployees = localStorage.getItem('senaNominaCompleta');
    if (storedEmployees) {
        employees = JSON.parse(storedEmployees).map(emp => ({
            ...emp,
            salarioIntegral: emp.salarioIntegral === true || emp.salarioIntegral === 'true',
            bonificacion: Number(emp.bonificacion || 0),
            fechaIngreso: emp.fechaIngreso || '' 
        }));
    }
}

function saveEmployees() {
    localStorage.setItem('senaNominaCompleta', JSON.stringify(employees));
}

function clearData() {
    if (confirm('¿Seguro que desea borrar TODOS los datos de empleados? Esta acción no se puede deshacer.')) {
        localStorage.removeItem('senaNominaCompleta');
        employees = [];
        if (document.getElementById('employee-list')) {
             renderEmployeeList();
        }
        alert('Datos eliminados y sistema restablecido.');
    }
}

function exportData() {
    if (employees.length === 0) { alert('No hay datos para exportar.'); return; }
    const dataStr = JSON.stringify(employees, null, 2);
    const dataUri = 'data:application/json;charset=utf-8,' + encodeURIComponent(dataStr);
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', 'nomina_empleados_sena.json');
    linkElement.click();
    alert('Datos exportados exitosamente.');
}

// ----------------------------------------------------
// --- IMPORTACIÓN CON ROBUSTEZ MEJORADA (FINAL) ---
// ----------------------------------------------------

function importData(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    const fileName = file.name.toLowerCase();
    let fileType = '';

    if (fileName.endsWith('.json')) {
        fileType = 'json';
    } else if (fileName.endsWith('.xlsx') || fileName.endsWith('.csv')) {
        fileType = 'excel';
    } else {
        alert('Formato de archivo no soportado. Por favor, use .json, .xlsx o .csv.');
        return;
    }

    reader.onload = function(e) {
        try {
            let data = e.target.result;
            let importedData = [];

            if (fileType === 'json') {
                importedData = JSON.parse(data);
            } else if (fileType === 'excel') {
                
                // --- ROBUSTEZ 1: Detectar y Corregir el Delimitador (CSV con punto y coma) ---
                if (fileName.endsWith('.csv')) {
                    const textData = new TextDecoder('utf-8').decode(new Uint8Array(data));
                    if (textData.includes(';')) {
                        // Reemplazar punto y coma por coma
                        data = textData.replace(/;/g, ','); 
                    } else {
                        data = textData;
                    }
                    
                    const workbook = XLSX.read(data, { type: 'string', cellDates: true, dateNF: 'yyyy-mm-dd' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    importedData = XLSX.utils.sheet_to_json(sheet);
                } else {
                    // Para XLSX binario, usamos el método original
                    const workbook = XLSX.read(data, { type: 'binary', cellDates: true, dateNF: 'yyyy-mm-dd' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    importedData = XLSX.utils.sheet_to_json(sheet);
                }
            }

            if (Array.isArray(importedData) && importedData.length > 0) {
                // --- ROBUSTEZ 2: Conversión de Claves a Minúsculas y Sin Tildes ---
                importedData = importedData.map(obj => {
                    const newObj = {};
                    for (const key in obj) {
                        if (Object.hasOwnProperty.call(obj, key)) {
                            const cleanKey = key.toLowerCase()
                                                .normalize("NFD") 
                                                .replace(/[\u0300-\u036f]/g, ""); 
                            newObj[cleanKey] = obj[key];
                        }
                    }
                    return newObj;
                });
                
                // Mapear, limpiar y validar la estructura de los datos importados
                employees = importedData.map(emp => {
                    
                    // --- ROBUSTEZ 3: Limpiar y Formatear la Fecha de Ingreso ---
                    const fIngreso = cleanAndFormatDate(emp.fechaingreso);
                    
                    // --- ROBUSTEZ 4: Limpieza de SalarioBase y Cédula ---
                    const rawSalario = String(emp.salariobase || 0);
                    const cleanedSalario = rawSalario.replace(/[^0-9.]/g, ''); // Elimina caracteres no numéricos
                    
                    return {
                        nombre: String(emp.nombre || '').trim(), // Limpia espacios
                        cedula: String(emp.cedula || '').trim(), // Limpia espacios
                        salarioBase: Number(cleanedSalario),     // Limpia y convierte
                        arlRisk: String(emp.arlrisk || '0.00522').replace('%', '').trim(), 
                        bonificacion: Number(emp.bonificacion || 0),
                        tipoContrato: String(emp.tipocontrato || 'indefinido'),
                        salarioIntegral: (emp.salariointegral === true || emp.salariointegral === 'true' || emp.salariointegral === 1),
                        fechaIngreso: fIngreso || '' 
                    };
                }).filter(item => item.cedula.length > 0 && item.salarioBase > 0); // Filtra los registros incompletos
                
                // Si la importación fue exitosa, guardamos y actualizamos la interfaz
                saveEmployees();
                if (document.getElementById('employee-list')) {
                    renderEmployeeList();
                }
                alert(`Se han importado ${employees.length} empleados de ${fileType.toUpperCase()} exitosamente.`);
            } else {
                alert('Error: No se encontraron datos válidos. Verifique que las columnas "cedula" y "salarioBase" tengan valores mayores a 0, sin símbolos de moneda o separadores de miles.');
            }
        } catch (error) {
            alert('Error al leer el archivo o parsear los datos: ' + error.message);
            console.error(error);
        }
    };
    
    if (fileType === 'excel' && fileName.endsWith('.xlsx')) {
        reader.readAsBinaryString(file);
    } else { 
        reader.readAsArrayBuffer(file);
    }
}

// ----------------------------------------------------
// --- CÁLCULO Y GENERACIÓN DE REPORTES (Comunes) ---
// ----------------------------------------------------

function calculateRetencion(IBC, deducSGSI) {
    let ingresoBruto = IBC;
    ingresoBruto -= deducSGSI;
    
    const maxRentaExenta = 240 * UVT;
    const rentaExenta = Math.min(ingresoBruto * 0.25, maxRentaExenta);
    let baseGravable = ingresoBruto - rentaExenta;
    
    if (baseGravable <= 0) return 0;

    const baseUVT = baseGravable / UVT;
    let retencion = 0;

    if (baseUVT > 95) {
        if (baseUVT <= 150) {
            retencion = (baseUVT - 95) * 0.19;
        } else if (baseUVT <= 360) {
            retencion = 10 + (baseUVT - 150) * 0.28;
        } else { 
            retencion = 69 + (baseUVT - 360) * 0.33;
        }
    }
    
    return Math.round(retencion * UVT);
}

function calculateFullNomina(employee, novedades = {}) {
    const SB = employee.salarioBase;
    const prl = parseFloat(employee.arlRisk);
    const isIntegral = employee.salarioIntegral || false; 
    const bonificacionFija = employee.bonificacion || 0; 

    const dias = novedades.diasTrabajadosPeriodo !== undefined ? novedades.diasTrabajadosPeriodo : DIAS_NOMINA;
    const otrasDeducciones = novedades.otrasDeduccionesPeriodo || 0;
    const bonificacionPeriodo = novedades.bonificacionPeriodo || 0; 
    const he_diurna = novedades.he_diurna || 0;
    const he_nocturna = novedades.he_nocturna || 0;
    const he_dominical = novedades.he_dominical || 0;
    
    const salarioDia = SB / DIAS_NOMINA;
    const salarioHora = salarioDia / 8;
    const salarioDevengadoOrdinario = salarioDia * dias;
    
    const valorHED = he_diurna * salarioHora * FACTOR_HED;
    const valorHEN = he_nocturna * salarioHora * FACTOR_HEN;
    const valorHD = he_dominical * salarioHora * FACTOR_HD;
    const valorHorasExtra = valorHED + valorHEN + valorHD;

    const bonifConstitutivaDevengada = bonificacionFija / DIAS_NOMINA * dias; 
    
    const auxTransporte = isIntegral ? 0 : ((SB < (2 * SMMLV) && dias === DIAS_NOMINA) ? AUX_TRANSPORTE : ((SB < (2 * SMMLV) && dias < DIAS_NOMINA) ? AUX_TRANSPORTE / DIAS_NOMINA * dias : 0));
    
    const totalDevengado = salarioDevengadoOrdinario + auxTransporte + bonifConstitutivaDevengada + valorHorasExtra + bonificacionPeriodo;

    const IBC_Base_PILA = salarioDevengadoOrdinario + bonifConstitutivaDevengada + valorHorasExtra; 
    let IBC_Ajustado = isIntegral ? (SB * IBC_INTEGRAL_FACTOR) : IBC_Base_PILA; 
    IBC_Ajustado = Math.max(IBC_Ajustado, SMMLV / DIAS_NOMINA * dias); 
    IBC_Ajustado = Math.round(IBC_Ajustado / 10) * 10; 

    const deducSalud = IBC_Ajustado * TASA_SALUD_TRAB;
    const deducPension = IBC_Ajustado * TASA_PENSION_TRAB;
    const deducSGSI = deducSalud + deducPension;

    const retencionFuente = calculateRetencion(IBC_Ajustado, deducSGSI);
    const totalDeducciones = deducSGSI + retencionFuente + otrasDeducciones;

    const salarioNeto = totalDevengado - totalDeducciones;
    
    return {
        salarioDevengadoOrdinario, bonifConstitutivaDevengada, auxTransporte, valorHorasExtra, bonificacionPeriodo, totalDevengado,
        dias, salarioHora, he_diurna, he_nocturna, he_dominical, 
        otrasDeducciones, IBC_Ajustado, deducSalud, deducPension, retencionFuente, totalDeducciones, salarioNeto,
        isIntegral, 
    };
}


function renderEmployeeList() {
    const listContainer = document.getElementById('employee-list');
    if (!listContainer) return; 

    if (employees.length === 0) {
        listContainer.innerHTML = '<p style="padding: 15px;">No hay empleados registrados.</p>';
        return;
    }
    
    let listHTML = `
        <div class="employee-header">
            <p>Nombre (Cédula)</p>
            <p>Salario Base</p>
            <p>Fecha Ingreso</p>
            <p>Tipo</p>
            <p>Acciones</p>
        </div>
    `;

    employees.forEach(emp => {
        const tipoSalario = emp.salarioIntegral ? 'Integral 🌟' : 'Ordinario';
        const fecha = emp.fechaIngreso || 'N/A';
        
        listHTML += `
            <div class="employee-row">
                <p><strong>${emp.nombre}</strong><br>C.C. ${emp.cedula}</p>
                <p>$${emp.salarioBase.toLocaleString('es-CO')}</p>
                <p>${fecha}</p>
                <p>${tipoSalario}</p>
                <button onclick="removeEmployee('${emp.cedula}')" class="delete-btn">Eliminar</button>
            </div>
        `;
    });

    listContainer.innerHTML = listHTML;
}

function removeEmployee(cedula) {
    if (!confirm('¿Seguro que desea eliminar a este empleado?')) return;
    employees = employees.filter(emp => emp.cedula !== cedula);
    saveEmployees();
    renderEmployeeList();
    const selectEmployee = document.getElementById('select-employee');
    if (selectEmployee) {
        const option = selectEmployee.querySelector(`option[value="${cedula}"]`);
        if (option) {
            selectEmployee.removeChild(option);
        }
        if (selectEmployee.value === cedula) {
             selectEmployee.value = '';
             if (document.getElementById('search-result-display')) document.getElementById('search-result-display').innerHTML = 'Empleado Seleccionado: Ninguno';
        }
    }
    alert('Empleado eliminado.');
}

function updateSelectedEmployeeDisplay(cedula) {
    const displayElement = document.getElementById('search-result-display');
    if (!displayElement) return;
    const employee = employees.find(emp => emp.cedula === cedula);

    if (employee) {
        const integralTag = employee.salarioIntegral ? ' (INTEGRAL 🌟)' : '';
        displayElement.innerHTML = `Empleado Seleccionado: <strong>${employee.nombre}</strong> (C.C. ${employee.cedula})${integralTag}<br>Salario Base: $${employee.salarioBase.toLocaleString('es-CO')} | Bonificación Fija: $${employee.bonificacion.toLocaleString('es-CO')}`;
    } else {
        displayElement.innerHTML = `Empleado Seleccionado: Ninguno`;
    }
}

/**
 * Función que busca el empleado por cédula/nombre y rellena la fecha de ingreso
 * si estamos en el módulo de liquidación.
 */
function searchEmployeeAndSelect() {
    const searchInput = document.getElementById('search-input').value.trim().toLowerCase();
    const selectEmployee = document.getElementById('select-employee');
    const reportOutput = document.getElementById('report-output');

    if (searchInput.length < 2) {
        alert('Ingrese al menos 2 caracteres para buscar.');
        return;
    }

    const foundEmployee = employees.find(emp => 
        emp.cedula.toLowerCase().includes(searchInput) ||
        emp.nombre.toLowerCase().includes(searchInput)
    );

    if (foundEmployee) {
        if (!selectEmployee.querySelector(`option[value="${foundEmployee.cedula}"]`)) {
             const option = document.createElement('option');
             option.value = foundEmployee.cedula;
             option.textContent = `${foundEmployee.nombre} (C.C. ${foundEmployee.cedula})`;
             selectEmployee.appendChild(option);
        }

        selectEmployee.value = foundEmployee.cedula; 
        updateSelectedEmployeeDisplay(foundEmployee.cedula);
        
        // --- LÓGICA DE AUTO-RELLENO DE FECHA PARA LIQUIDACIÓN ---
        // ESTO FUNCIONARÁ PERFECTAMENTE AHORA QUE LA FECHA ESTÁ EN YYYY-MM-DD
        const fechaIngresoInput = document.getElementById('fechaIngresoLiquidacion');
        
        if (fechaIngresoInput && foundEmployee.fechaIngreso) {
            fechaIngresoInput.value = foundEmployee.fechaIngreso;
        } else if (fechaIngresoInput) {
            fechaIngresoInput.value = '';
        }
        // ---------------------------------------------
        
        const msg = window.location.href.includes('liquidacion.html') ? 'Genere el reporte de liquidación.' : 'Ingrese novedades y genere un reporte.';
        if(reportOutput) reportOutput.textContent = `Empleado "${foundEmployee.nombre}" seleccionado. ${msg}`;
    } else {
        selectEmployee.value = ""; 
        updateSelectedEmployeeDisplay("");
        if(reportOutput) reportOutput.textContent = 'Empleado Seleccionado: Ninguno';
        alert('Error: No se encontró ningún empleado con ese nombre o cédula.');
    }
}


// ----------------------------------------------------
// --- MÓDULO NOMINA: GENERACIÓN DESPRENDIBLE PDF ---
// ----------------------------------------------------

async function generateDesprendible() {
    const cedula = document.getElementById('select-employee').value;
    const reportOutput = document.getElementById('report-output');

    if (!cedula) { 
        reportOutput.innerHTML = '<div style="color: #dc3545; font-weight: bold;">Por favor, seleccione un empleado (o use la barra de búsqueda).</div>'; 
        return; 
    }

    const employee = employees.find(emp => emp.cedula === cedula);

    const novedades = {
        diasTrabajadosPeriodo: parseInt(document.getElementById('diasTrabajadosPeriodo').value) || DIAS_NOMINA,
        otrasDeduccionesPeriodo: parseInt(document.getElementById('otrasDeduccionesPeriodo').value) || 0,
        bonificacionPeriodo: parseInt(document.getElementById('bonificacionPeriodo').value) || 0,
        he_diurna: parseInt(document.getElementById('he_diurna').value) || 0,
        he_nocturna: parseInt(document.getElementById('he_nocturna').value) || 0,
        he_dominical: parseInt(document.getElementById('he_dominical').value) || 0,
    };

    const nomina = calculateFullNomina(employee, novedades);
    
    const formatCurrency = (amount) => `$${Math.round(amount).toLocaleString('es-CO', { minimumFractionDigits: 0, maximumFractionDigits: 0 })}`;

    const tipoSalarioTag = nomina.isIntegral ? ' (SALARIO INTEGRAL)' : '';

    const totalHoras = nomina.he_diurna + nomina.he_nocturna + nomina.he_dominical;
    // Esto es una aproximación, la distribución debería ser por hora según la liquidación real.
    const valorHED_prop = totalHoras > 0 ? (nomina.valorHorasExtra * (nomina.he_diurna / totalHoras)) : 0;
    const valorHEN_prop = totalHoras > 0 ? (nomina.valorHorasExtra * (nomina.he_nocturna / totalHoras)) : 0;
    const valorHD_prop = totalHoras > 0 ? (nomina.valorHorasExtra * (nomina.he_dominical / totalHoras)) : 0;


    const tableHTML = `
        <div id="desprendible-pdf-content" style="padding: 15px;">
            <h2 style="text-align: center; color: #007bff; border-bottom: 2px solid #007bff; padding-bottom: 10px;">
                Soporte de Pago de Nómina (Desprendible)
            </h2>
            
            <table id="desprendible-table">
                <tr class="header-row">
                    <td colspan="4" class="centered" style="font-size: 14px;">
                        <span style="color: #007bff;">EMPLEADO:</span> ${employee.nombre} | 
                        <span style="color: #007bff;">CÉDULA:</span> ${employee.cedula}
                    </td>
                </tr>
                <tr>
                    <td style="width: 30%; background-color: #f8f9fa;">**SALARIO BASE:**</td>
                    <td class="righted">${formatCurrency(employee.salarioBase)}</td>
                    <td style="width: 30%; background-color: #f8f9fa;">**DIAS LIQUIDADOS:**</td>
                    <td class="righted">${nomina.dias} de ${DIAS_NOMINA}</td>
                </tr>
                <tr>
                    <td style="background-color: #f8f9fa;">**TIPO DE SALARIO:**</td>
                    <td colspan="3">${nomina.isIntegral ? 'Integral 🌟' : 'Ordinario'} ${tipoSalarioTag}</td>
                </tr>
                <tr>
                    <td style="background-color: #f8f9fa;">**IBC (Base Cotización PILA):**</td>
                    <td colspan="3" class="centered" style="font-weight: bold; color: #dc3545;">${formatCurrency(nomina.IBC_Ajustado)}</td>
                </tr>
            </table>

            <h3 style="color: #28a745; margin-top: 20px; border-bottom: 1px solid #ccc;">1. DEVENGADO (INGRESOS)</h3>
            <table id="desprendible-table">
                <tr>
                    <td>Salario Ordinario Devengado</td>
                    <td class="righted">${formatCurrency(nomina.salarioDevengadoOrdinario)}</td>
                    <td>Horas Extra Diurnas (${nomina.he_diurna}h)</td>
                    <td class="righted">${formatCurrency(valorHED_prop)}</td>
                </tr>
                <tr>
                    <td>Auxilio de Transporte</td>
                    <td class="righted">${formatCurrency(nomina.auxTransporte)}</td>
                    <td>Horas Extra Nocturnas (${nomina.he_nocturna}h)</td>
                    <td class="righted">${formatCurrency(valorHEN_prop)}</td>
                </tr>
                <tr>
                    <td>Bonificación Fija (Constitutiva)</td>
                    <td class="righted">${formatCurrency(nomina.bonifConstitutivaDevengada)}</td>
                    <td>Horas Dominicales (${nomina.he_dominical}h)</td>
                    <td class="righted">${formatCurrency(valorHD_prop)}</td>
                </tr>
                <tr style="background-color: #e6f0ff; font-weight: bold;">
                    <td>Bonificación No Constitutiva</td>
                    <td class="righted">${formatCurrency(nomina.bonificacionPeriodo)}</td>
                    <td colspan="1">TOTAL DEVENGADO</td>
                    <td class="righted">${formatCurrency(nomina.totalDevengado)}</td>
                </tr>
            </table>

            <h3 style="color: #dc3545; margin-top: 20px; border-bottom: 1px solid #ccc;">2. DEDUCCIONES</h3>
            <table id="desprendible-table">
                <tr>
                    <td style="width: 30%;">Aporte Salud (4% IBC)</td>
                    <td class="righted">${formatCurrency(nomina.deducSalud)}</td>
                    <td style="width: 30%;">Retención en la Fuente</td>
                    <td class="righted">${formatCurrency(nomina.retencionFuente)}</td>
                </tr>
                <tr>
                    <td>Aporte Pensión (4% IBC)</td>
                    <td class="righted">${formatCurrency(nomina.deducPension)}</td>
                    <td>Otras Deducciones (Préstamo)</td>
                    <td class="righted">${formatCurrency(nomina.otrasDeducciones)}</td>
                </tr>
                <tr style="background-color: #ffe6e6; font-weight: bold;">
                    <td colspan="2">TOTAL DEDUCCIONES</td>
                    <td colspan="2" class="righted">${formatCurrency(nomina.totalDeducciones)}</td>
                </tr>
            </table>

            <h3 style="margin-top: 20px;">3. RESUMEN DE PAGO</h3>
            <table id="desprendible-table">
                <tr class="total-neto-row">
                    <td style="text-align: center; width: 50%;">NETO A RECIBIR POR EL EMPLEADO</td>
                    <td style="text-align: center; width: 50%; font-size: 20px;">
                        ${formatCurrency(nomina.salarioNeto)}
                    </td>
                </tr>
            </table>
        </div>
    `;
    
    reportOutput.innerHTML = tableHTML;

    const { jsPDF } = window.jspdf;
    const contentToCapture = document.getElementById('desprendible-pdf-content'); 

    html2canvas(contentToCapture, { scale: 3 }).then(canvas => {
        const imgData = canvas.toDataURL('image/png');
        const pdf = new jsPDF('p', 'mm', 'a4'); 
        
        const pdfWidth = pdf.internal.pageSize.getWidth();
        const pdfHeight = pdf.internal.pageSize.getHeight();
        const margin = 10;
        const imgWidth = pdfWidth - 2 * margin; 
        const imgHeight = canvas.height * imgWidth / canvas.width;

        let scaleFactor = 1;
        if (imgHeight > pdfHeight - 2 * margin) {
             scaleFactor = (pdfHeight - 2 * margin) / imgHeight;
        }

        pdf.addImage(imgData, 'PNG', margin, margin, imgWidth * scaleFactor, imgHeight * scaleFactor);

        const fileName = `Desprendible_Pago_${employee.nombre.replace(/\s/g, '_')}_${employee.cedula}.pdf`;
        pdf.save(fileName); 
        alert('Desprendible de pago profesional generado y descargado en PDF.');
    });
}


// ----------------------------------------------------
// --- MÓDULO LIQUIDACIÓN: GENERACIÓN LIQUIDACIÓN PDF ---
// ----------------------------------------------------

async function generateLiquidacionAnual() {
    const cedula = document.getElementById('select-employee').value;
    const reportOutput = document.getElementById('report-output');
    
    const fechaIngresoInput = document.getElementById('fechaIngresoLiquidacion').value;
    const fechaCorteInput = document.getElementById('fechaCorteLiquidacion').value;

    if (!cedula) { 
        reportOutput.innerHTML = '<div style="color: #dc3545; font-weight: bold;">Por favor, seleccione un empleado.</div>'; 
        return; 
    }
    
    if (!fechaIngresoInput || !fechaCorteInput) {
         reportOutput.innerHTML = '<div style="color: #dc3545; font-weight: bold;">Debe ingresar la Fecha de Ingreso y la Fecha de Retiro/Corte para calcular la liquidación.</div>'; 
         return; 
    }

    const employee = employees.find(emp => emp.cedula === cedula);

    const fechaInicio = new Date(fechaIngresoInput);
    const fechaFin = new Date(fechaCorteInput);
    
    if (fechaInicio > fechaFin) {
        reportOutput.innerHTML = '<div style="color: #dc3545; font-weight: bold;">La Fecha de Retiro/Corte no puede ser anterior a la Fecha de Ingreso.</div>'; 
        return;
    }

    const salarioBase = employee.salarioBase;

    // Calcular días trabajados en el periodo (diferencia entre fechas, incluyendo el día de corte)
    const diffTime = Math.abs(fechaFin - fechaInicio);
    const diasTotal = Math.ceil(diffTime / (1000 * 60 * 60 * 24)) + 1; // +1 para incluir el día final
    
    // Sueldo promedio para liquidación (IBL)
    const auxTransporteLiquidacion = salarioBase < (2 * SMMLV) ? AUX_TRANSPORTE : 0;
    const IBL = employee.salarioIntegral ? 0 : (salarioBase + auxTransporteLiquidacion + employee.bonificacion); // Si es integral, las prestaciones se entienden pagadas, se pone 0.
    
    // CÁLCULO DE PRESTACIONES (Proporcional a Días Total)
    const cesantias = (IBL * diasTotal) / 360;
    const interesesCesantias = (cesantias * diasTotal * 0.12) / 360; 
    const primaServicios = (IBL * diasTotal) / 360; 

    // Vacaciones: (Salario Base * días) / 720 (No son factor IBL)
    const salarioBaseVacaciones = employee.salarioIntegral ? (SALARIO_INTEGRAL_MINIMO * 0.7) : salarioBase; 
    const vacaciones = (salarioBaseVacaciones * diasTotal) / 720; 

    const totalLiquidacion = cesantias + interesesCesantias + primaServicios + vacaciones;

    const formatCurrency = (amount) => `$${Math.round(amount).toLocaleString('es-CO')}`;

    // --- GENERACIÓN DEL REPORTE PROFESIONAL ---
    const diasVacaciones = (diasTotal / 720) * 15;
    const tableHTML = `
        <div id="liquidacion-pdf-content" style="padding: 15px; font-family: 'Arial', sans-serif;">
            <h2 style="text-align: center; color: #dc3545; border-bottom: 2px solid #dc3545; padding-bottom: 10px;">
                CERTIFICADO DE LIQUIDACIÓN DE CONTRATO
            </h2>
            
            <table style="width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 20px;">
                <tr style="background-color: #f0f8ff;">
                    <td style="padding: 8px; border: 1px solid #ddd;">**EMPLEADO:** ${employee.nombre}</td>
                    <td style="padding: 8px; border: 1px solid #ddd;">**CÉDULA:** ${employee.cedula}</td>
                </tr>
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd;">**FECHA INGRESO LIQ.:** ${fechaIngresoInput}</td>
                    <td style="padding: 8px; border: 1px solid #ddd;">**FECHA DE RETIRO/CORTE:** ${fechaCorteInput}</td>
                </tr>
                <tr style="background-color: #f8f8f8;">
                    <td style="padding: 8px; border: 1px solid #ddd;">**TOTAL DÍAS LIQUIDADOS:** ${diasTotal}</td>
                    <td style="padding: 8px; border: 1px solid #ddd;">**IBL (Base Liq. Prestaciones):** ${formatCurrency(IBL)}</td>
                </tr>
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd;">**SALARIO BASE:** ${formatCurrency(salarioBase)}</td>
                    <td style="padding: 8px; border: 1px solid #ddd; color: ${employee.salarioIntegral ? '#dc3545' : '#007bff'}; font-weight: bold;">**TIPO DE SALARIO:** ${employee.salarioIntegral ? 'INTEGRAL' : 'ORDINARIO'}</td>
                </tr>
            </table>

            <h3 style="color: #007bff; border-bottom: 1px solid #ccc; padding-bottom: 5px;">DETALLE DE PRESTACIONES LIQUIDADAS</h3>
            <table style="width: 100%; border-collapse: collapse; font-size: 13px;">
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd; width: 60%; background-color: #e6f0ff;">Cesantías (${diasTotal} Días)</td>
                    <td style="padding: 8px; border: 1px solid #ddd; text-align: right; width: 40%;">${formatCurrency(cesantias)}</td>
                </tr>
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd; background-color: #e6f0ff;">Intereses sobre Cesantías (12% E.A.)</td>
                    <td style="padding: 8px; border: 1px solid #ddd; text-align: right;">${formatCurrency(interesesCesantias)}</td>
                </tr>
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd; background-color: #e6f0ff;">Prima de Servicios (${diasTotal} Días)</td>
                    <td style="padding: 8px; border: 1px solid #ddd; text-align: right;">${formatCurrency(primaServicios)}</td>
                </tr>
                <tr>
                    <td style="padding: 8px; border: 1px solid #ddd; background-color: #e6f0ff;">Vacaciones Compensadas (${diasVacaciones.toFixed(2)} Días)</td>
                    <td style="padding: 8px; border: 1px solid #ddd; text-align: right;">${formatCurrency(vacaciones)}</td>
                </tr>
                <tr style="font-weight: bold; background-color: #ccffcc; font-size: 15px;">
                    <td style="padding: 10px; border: 1px solid #ddd;">TOTAL VALOR A PAGAR POR LIQUIDACIÓN</td>
                    <td style="padding: 10px; border: 1px solid #ddd; text-align: right;">${formatCurrency(totalLiquidacion)}</td>
                </tr>
            </table>
            <p style="margin-top: 20px; font-size: 10px; color: gray;">*Nota: Para Salario Integral, las prestaciones sociales están incluidas, excepto Vacaciones.</p>
        </div>
    `;

    reportOutput.innerHTML = tableHTML;

    const { jsPDF } = window.jspdf;
    const contentToCapture = document.getElementById('liquidacion-pdf-content'); 

    html2canvas(contentToCapture, { scale: 3 }).then(canvas => {
        const imgData = canvas.toDataURL('image/png');
        const pdf = new jsPDF('p', 'mm', 'a4'); 
        
        const pdfWidth = pdf.internal.pageSize.getWidth();
        const pdfHeight = pdf.internal.pageSize.getHeight();
        const margin = 10;
        const imgWidth = pdfWidth - 2 * margin; 
        const imgHeight = canvas.height * imgWidth / canvas.width;

        let scaleFactor = 1;
        if (imgHeight > pdfHeight - 2 * margin) {
             scaleFactor = (pdfHeight - 2 * margin) / imgHeight;
        }

        pdf.addImage(imgData, 'PNG', margin, margin, imgWidth * scaleFactor, imgHeight * scaleFactor);

        const fileName = `Liquidacion_Contrato_${employee.cedula}.pdf`;
        pdf.save(fileName); 
        alert('Liquidación de contrato generada y descargada en PDF.');
    });
}

// STUBS para las funcionalidades no implementadas
function generateCertificado220() {
    alert('Esta funcionalidad (Certificado 220) debe ser implementada.');
}

// --- Inicialización de Módulos ---
document.addEventListener('DOMContentLoaded', () => {
    loadEmployees();

    // Lógica de Login (simulada)
    const loginForm = document.getElementById('login-form');
    if (loginForm) {
        loginForm.addEventListener('submit', function(e) {
            e.preventDefault();
            const user = document.getElementById('username').value;
            const pass = document.getElementById('password').value;
            if (user === 'sena' && pass === '1234') {
                sessionStorage.setItem('isAuthenticated', 'true');
                window.location.href = 'menu.html';
            } else {
                alert('Credenciales incorrectas. Use sena / 1234');
            }
        });
    }

    // Configurar formulario de registro
    const employeeForm = document.getElementById('employee-form');
    if (employeeForm) {
        employeeForm.addEventListener('submit', function(e) {
            e.preventDefault();

            const nombre = document.getElementById('nombre').value;
            const cedula = document.getElementById('cedula').value;
            const salarioBase = parseInt(document.getElementById('salarioBase').value);
            const bonificacion = parseInt(document.getElementById('bonificacion').value) || 0;
            const arlRisk = document.getElementById('arlRisk').value;
            const tipoContrato = document.getElementById('tipoContrato').value;
            const salarioIntegral = document.getElementById('salarioIntegral').checked; 
            const fechaIngreso = document.getElementById('fechaIngreso').value;

            if (employees.some(emp => emp.cedula === cedula)) {
                alert('¡Error! Ya existe un empleado con esta cédula.');
                return;
            }
            if (salarioIntegral && salarioBase < SALARIO_INTEGRAL_MINIMO) {
                alert(`¡Error! El Salario Integral debe ser mínimo ${SALARIO_INTEGRAL_MINIMO.toLocaleString('es-CO')} (13 SMMLV).`);
                return;
            }
            if (!fechaIngreso) {
                alert('Debe ingresar la fecha de ingreso.');
                return;
            }

            const newEmployee = {
                nombre, cedula, salarioBase, arlRisk, bonificacion, 
                tipoContrato, salarioIntegral, fechaIngreso
            };

            employees.push(newEmployee);
            saveEmployees();
            renderEmployeeList();
            this.reset();
            document.getElementById('salarioBase').value = 1300000;
            document.getElementById('bonificacion').value = 0;
            alert(`Empleado ${nombre} registrado exitosamente.`);
        });
        
        renderEmployeeList();
    }
});