import React, { useState } from 'react';
import {
  FolderUp,
  Users,
  Info,
  ChevronDown,
  CloudUpload,
  User,
  AlertTriangle,
  CheckCircle2,
  XCircle,
  Loader2,
  FileSpreadsheet
} from 'lucide-react';
import logoImage from './assets/logo.jpeg'; // Ajusta la ruta o el nombre según tu archivo real en assets
import { validarEmpleados, exportarResultadosExcel } from './utils/validarEmpleados';
import './App.css';

export default function App() {
  const [historialFile, setHistorialFile] = useState(null);
  const [sharepointFile, setSharepointFile] = useState(null);
  const [isOpen, setIsOpen] = useState(true);
  const [isValidating, setIsValidating] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [error, setError] = useState(null);
  const [resultado, setResultado] = useState(null); // objeto completo que devuelve validarEmpleados()

  const ambosCargados = historialFile && sharepointFile;

  // ---------- Validación principal ----------

  const handleValidation = async () => {
    setError(null);
    setResultado(null);
    setIsValidating(true);

    try {
      const resultadoValidacion = await validarEmpleados(historialFile, sharepointFile);
      setResultado(resultadoValidacion);
    } catch (err) {
      console.error(err);
      setError(err.message || 'Ocurrió un error al procesar los archivos.');
    } finally {
      setIsValidating(false);
    }
  };

  // ---------- Exportar a Excel ----------

  const handleExportar = async () => {
    if (!resultado) return;
    setIsExporting(true);
    try {
      await exportarResultadosExcel(resultado);
    } catch (err) {
      console.error(err);
      setError('No se pudo generar el archivo Excel: ' + (err.message || ''));
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="app-container">
      {/* Header Corporativo */}
      <header className="app-header">
        <div className="logo-container">
          <img src={logoImage} alt="Solutions & Payroll Logo" className="header-logo-img" />
        </div>
        <div className="user-profile">
          <div className="user-btn">
            <User size={16} className="icon-inline" /> Bienvenido, Usuario
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="main-content">
        <div className="hero-section">
          <h1>Validador de Empleados</h1>
          <p>Carga el archivo de Historial de Alta y la Lista de Sharepoint para validar las novedades automáticamente.</p>
        </div>

        {/* Acordeón de Instrucciones */}
        <div className="accordion-card">
          <button
            className="accordion-header"
            onClick={() => setIsOpen(!isOpen)}
            aria-expanded={isOpen}
            aria-controls="instrucciones-content"
          >
            <div className="accordion-title">
              <Info size={20} className="icon-inline" />
              <span>¿Cómo usar esta aplicación?</span>
            </div>
            <ChevronDown size={18} className={`arrow ${isOpen ? 'open' : ''}`} />
          </button>

          {isOpen && (
            <div id="instrucciones-content" className="accordion-content">
              <p><strong>1. Cargar Archivo de Historial:</strong> Seleccione el archivo Excel (.xlsx) con el registro histórico de empleados (columna D debe contener las cédulas).</p>
              <p><strong>2. Cargar Archivo de Sharepoint:</strong> Exporte la lista de Sharepoint como CSV y selecciónelo aquí (columna A cédulas, columna B nombres).</p>
              <p><strong>3. Iniciar Validación:</strong> Presione el botón de validación para procesar la información.</p>
              <p><strong>4. Exportar Informe:</strong> Una vez completada la validación, puede exportar los resultados a Excel.</p>
            </div>
          )}
        </div>

        {/* Tarjetas de Carga */}
        <div className="cards-grid">
          <div className="upload-card">
            <div className="card-header-info">
              <h3><FolderUp size={18} className="icon-inline" /> Historial de Alta</h3>
              <p>Archivo con el registro histórico de empleados (.xlsx)</p>
            </div>
            <div className="dropzone">
              <div className="cloud-icon">
                <CloudUpload size={20} />
              </div>
              <p className="file-name">{historialFile ? historialFile.name : 'Sin archivo seleccionado'}</p>
              <label className="file-btn">
                Seleccionar Archivo
                <input
                  type="file"
                  accept=".xlsx"
                  onChange={(e) => setHistorialFile(e.target.files[0] || null)}
                  style={{ display: 'none' }}
                />
              </label>
            </div>
          </div>

          <div className="upload-card">
            <div className="card-header-info">
              <h3><Users size={18} className="icon-inline" /> Lista de Sharepoint</h3>
              <p>Archivo con el listado actual de empleados (.csv)</p>
            </div>
            <div className="dropzone">
              <div className="cloud-icon">
                <CloudUpload size={20} />
              </div>
              <p className="file-name">{sharepointFile ? sharepointFile.name : 'Sin archivo seleccionado'}</p>
              <label className="file-btn">
                Seleccionar Archivo
                <input
                  type="file"
                  accept=".csv"
                  onChange={(e) => setSharepointFile(e.target.files[0] || null)}
                  style={{ display: 'none' }}
                />
              </label>
            </div>
          </div>
        </div>

        {/* Sección de Acción */}
        <div className="action-section">
          <button
            className="btn-primary"
            disabled={!ambosCargados || isValidating}
            onClick={handleValidation}
          >
            {isValidating ? (
              <span className="btn-content">
                <Loader2 size={16} className="icon-spin" /> Validando...
              </span>
            ) : (
              'Iniciar Validación'
            )}
          </button>
          {!ambosCargados && (
            <span className="note">
              <AlertTriangle size={14} className="icon-inline" /> Ambos archivos deben estar cargados para habilitar la validación
            </span>
          )}
        </div>

        {/* Error */}
        {error && (
          <div className="result-card error-card">
            <XCircle size={20} className="icon-error" />
            <p>{error}</p>
          </div>
        )}

        {/* Resultado */}
        {resultado && (
          <div className="result-card">
            <div className="result-summary">
              <CheckCircle2 size={20} className="icon-success" />
              <div>
                <p className="result-summary-text">
                  <strong>{resultado.encontrados.length}</strong> de <strong>{resultado.totalSharepoint}</strong> empleados de Sharepoint fueron encontrados en el Historial de Alta.
                </p>
                <div className="result-progress">
                  <div className="result-progress-track">
                    <div
                      className="result-progress-fill"
                      style={{ width: `${resultado.porcentaje}%` }}
                    />
                  </div>
                  <span className="result-progress-label">{resultado.porcentaje}%</span>
                </div>
              </div>
            </div>

            {/* Botón de exportar */}
            <div className="export-section">
              <button
                className="btn-secondary"
                onClick={handleExportar}
                disabled={isExporting}
              >
                {isExporting ? (
                  <span className="btn-content">
                    <Loader2 size={16} className="icon-spin" /> Generando Excel...
                  </span>
                ) : (
                  <span className="btn-content">
                    <FileSpreadsheet size={16} /> Exportar Informe a Excel
                  </span>
                )}
              </button>
            </div>

            {resultado.no_encontrados.length > 0 ? (
              <div className="preview-section">
                <h4 className="result-title">
                  <AlertTriangle size={16} className="icon-warning" />
                  Empleados no encontrados en el historial ({resultado.no_encontrados.length})
                </h4>
                <div className="table-preview">
                  <table className="result-table">
                    <thead>
                      <tr>
                        <th>Cédula</th>
                        <th>Nombre</th>
                      </tr>
                    </thead>
                    <tbody>
                      {resultado.no_encontrados.map((r, idx) => (
                        <tr key={`${r.cedula}-${idx}`}>
                          <td className="cell-cedula">{r.cedula}</td>
                          <td>{r.nombre}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            ) : (
              <p className="result-ok">
                <CheckCircle2 size={16} className="icon-success" />
                Todos los empleados de Sharepoint están registrados en el historial.
              </p>
            )}
          </div>
        )}
      </main>
    </div>
  );
}