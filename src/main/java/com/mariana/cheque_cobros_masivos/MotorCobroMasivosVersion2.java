package com.mariana.cheque_cobros_masivos;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.util.IOUtils;

import java.io.*;
import java.math.BigDecimal;
import java.nio.file.*;
import java.time.YearMonth;
import java.time.format.DateTimeFormatter;
import java.util.*;

/*
 * ============================================================
 * MOTOR DE CONSOLIDACION DE COBROS MASIVOS
 * ============================================================
 *
 * OBJETIVO:
 *
 * 1. Leer archivos Excel enviados por la reparticion.
 *
 * 2. Obtener:
 *      - PRODUCTO
 *      - OP_GLOBAL
 *      - LINEA
 *      - FECHA_PAGO
 *      - CUENTA_CONTABLE
 *      - IMPORTE
 *
 * 3. Agrupar registros por NUMERO DE CHEQUE.
 *
 * 4. Generar UN CSV POR CADA CHEQUE.
 *
 * ============================================================
 *
 * FORMATO CSV:
 *
 * PROD;OP_GLOBAL;LINEA;FECHA_PAGO;CUENTA_CONTABLE;IMPORTE
 *
 * ============================================================
 */

public class MotorCobroMasivosVersion2 {
	
	// =====================================================
	// PERÍODO A PROCESAR
	// Cambiar únicamente estos valores cada mes.
	// =====================================================

	private static final int MES_PROCESAR = 2;
	private static final int ANIO_PROCESAR = 2026;

	// ============================================================
	// EXCEL MAESTRO POL GLOB
	// ============================================================

	private static final String EXCEL_POL_GLOB = "C:\\MARIANA ALCOBA COMPAÑIA DE SEGUROS\\PROYECTOS_MARIANA_COMPANIA_2025\\COBROS-MASIVOS-CHEQUES\\CASA_DE_GOB_2\\Linea Negocio-POL GLOB.xlsx";

	// ============================================================
	// CARPETA EXCELES VARIABLES
	// ============================================================

	private static final String CARPETA_EXCELES = "C:\\MARIANA ALCOBA COMPAÑIA DE SEGUROS\\PROYECTOS_MARIANA_COMPANIA_2025\\COBROS-MASIVOS-CHEQUES\\CASA_DE_GOB_2\\CARPETA_EXCELES_CHEQUES\\";

	// ============================================================
	// CARPETA SALIDA CSV
	// ============================================================

	private static final String CARPETA_SALIDA = "C:\\MARIANA ALCOBA COMPAÑIA DE SEGUROS\\PROYECTOS_MARIANA_COMPANIA_2025\\COBROS-MASIVOS-CHEQUES\\CASA_DE_GOB_2\\ARCHIVOS_DE_SALIDA\\";

	// ============================================================
	// FORMATO FECHA
	// ============================================================

	private static final DateTimeFormatter FORMATO_FECHA = DateTimeFormatter.ofPattern("dd/MM/yyyy");

	// ============================================================
	// MAIN
	// ============================================================

	public static void main(String[] args) {
		System.out.println("======================================");
		System.out.println("PERIODO A PROCESAR");
		System.out.println("Mes : " + MES_PROCESAR);
		System.out.println("Año : " + ANIO_PROCESAR);
		System.out.println("======================================");
		

		IOUtils.setByteArrayMaxOverride(500_000_000);

		try {

			// ====================================================
			// CARGAR MAESTRO POL GLOB
			// ====================================================

			List<RegistroPolGlob> maestroPolGlob = cargarMaestroPolGlob(EXCEL_POL_GLOB);

			// ====================================================
			// MAPA:
			//
			// KEY = NUMERO CHEQUE
			// VALUE = LISTA LINEAS CSV lote en proceso
			
			// ====================================================

			Map<String, List<String>> registrosPorCheque = new HashMap<>();

			// ====================================================
			// LEER CARPETA EXCELES
			// ====================================================

			File carpeta = new File(CARPETA_EXCELES);

			File[] archivos = carpeta.listFiles((dir, name) ->

			!name.startsWith("~$") && name.toLowerCase().endsWith(".xlsx"));

			if (archivos == null || archivos.length == 0) {

				System.out.println("No se encontraron archivos.");
				return;
				//se relee los string del prunt 1
			}
			

			// ====================================================
			// RECORRER EXCELES
		

			for (File archivoExcel : archivos) {

				System.out.println("\n===================================");
				System.out.println("Procesando: " + archivoExcel.getName());

				procesarArchivoVariable(archivoExcel, maestroPolGlob, registrosPorCheque);
			}

			// ====================================================
			// GENERAR CSV
			// ====================================================

			generarCsvPorCheque(registrosPorCheque);

			System.out.println("\n✅ PROCESO FINALIZADO");

		} catch (Exception e) {

			e.printStackTrace();
		}
	}

	// ============================================================
	// CARGAR MAESTRO POL GLOB
	// ============================================================

	private static List<RegistroPolGlob> cargarMaestroPolGlob(String ruta) throws Exception {

		List<RegistroPolGlob> lista = new ArrayList<>();

		try (FileInputStream fis = new FileInputStream(ruta);

				Workbook workbook = WorkbookFactory.create(fis)) {

			Sheet sheet = workbook.getSheetAt(0);

			for (int i = 1; i <= sheet.getLastRowNum(); i++) {

				Row row = sheet.getRow(i);

				if (row == null)
					continue;

				RegistroPolGlob reg = new RegistroPolGlob();

				// M = LINEA
				reg.linea = getCellAsString(row.getCell(12));

				// Q = OP GLOBAL PRODUCTO 50
				reg.opGlobal50 = getCellAsString(row.getCell(16));

				// S = OP GLOBAL PRODUCTO 23
				reg.opGlobal23 = getCellAsString(row.getCell(18));

				// T = JUR
				reg.jur = getCellAsString(row.getCell(19));

				// U = UDO
				reg.udo = getCellAsString(row.getCell(20));

				lista.add(reg);
			}
		}

		System.out.println("✅ Maestro POL GLOB cargado");

		return lista;
	}

	// ============================================================
	// PROCESAR ARCHIVO VARIABLE
	// ============================================================

	private static void procesarArchivoVariable(File archivoExcel, List<RegistroPolGlob> maestroPolGlob,
			Map<String, List<String>> registrosPorCheque) throws Exception {

		try (FileInputStream fis = new FileInputStream(archivoExcel);

				Workbook workbook = WorkbookFactory.create(fis)) {

			Sheet sheet = workbook.getSheetAt(0);
			int filasLeidas = 0;
			int filasProcesadas = 0;
			int filasDescartadas = 0;

			Map<String, BigDecimal> totalPorChequeArchivo =
			        new TreeMap<>();

			Map<String, Integer> filasPorChequeArchivo =
			        new TreeMap<>();

			// ====================================================
			// VERIFICAR SI ES ARCHIVO ESPECIAL
			// ====================================================

			boolean archivoEspecial = archivoExcel.getName().toUpperCase().contains("COMPAÑIA DE SEGUROS");

			// ====================================================
			// RECORRER FILAS
			// ====================================================

			for (int i = 1; i <= sheet.getLastRowNum(); i++) {

				Row row = sheet.getRow(i);
				filasLeidas++;

				if (row == null)
					continue;

				// =================================================
				// K = NUMERO CHEQUE
				// =================================================

				String numeroCheque = normalizarTexto(getCellAsString(row.getCell(10)));

				// =================================================
				// IGNORAR FILAS SIN CHEQUE
				// =================================================

				if (numeroCheque.isEmpty()
				        || numeroCheque.equalsIgnoreCase("Nro.")
				        || numeroCheque.equalsIgnoreCase("NRO")) {

				    filasDescartadas++;

				    continue;
				}

				// =================================================
				// PRODUCTO
				// =================================================

				String producto;

				if (!archivoEspecial) {

					String nombre = archivoExcel.getName().toUpperCase();

					// VIDA OBLIGATORIO = 23

					if (nombre.contains("VIDA OBLIGATORIO")) {

						producto = "23";

					}

					// TODO LO DEMAS = 50

					else {

						producto = "50";
					}

				}

				// =================================================
				// ARCHIVO ESPECIAL
				// =================================================

				else {

					producto = "0";
				}

				// =================================================
				// CUENTA CONTABLE
				// =================================================

				String cuentaContable;

				if (producto.equals("0")) {

					cuentaContable = "0";

				} else {

					cuentaContable = obtenerCuentaContable(producto);
				}

				// =================================================
				// F = JUR
				// =================================================

				String jur = getCellAsString(row.getCell(5));

				// =================================================
				// G = UDO
				// =================================================

				String udo = getCellAsString(row.getCell(6));

				// =================================================
				// M = IMPORTE
				// =================================================

				String importe = getCellAsString(row.getCell(12));

				// =================================================
				// IGNORAR FILAS SIN IMPORTE
				// =================================================

				if (importe.isEmpty()) {

				    System.out.println("⚠ Importe vacío fila: " + (i + 1));

				    filasDescartadas++;

				    continue;
				}
				// =================================================
				// N = MES
				// =================================================

				String mes = getCellAsString(row.getCell(13));

				// =================================================
				// O = AÑO
				// =================================================

				String anio = getCellAsString(row.getCell(14));

				// =================================================
				// =====================================================
				// FILTRO DEL PERÍODO
				// Solo se procesan las filas correspondientes al mes y
				// año definidos al inicio del programa.
				// =====================================================

				int mesFila = 0;
				int anioFila = 0;

				try {

				    mesFila = Integer.parseInt(mes.trim());
				    anioFila = Integer.parseInt(anio.trim());

				} catch (Exception e) {

				    // Si el mes o el año no son válidos, la fila no pertenece
				    // a un período válido y se descarta.
				    continue;
				}

				if (mesFila != MES_PROCESAR || anioFila != ANIO_PROCESAR) {

				    // La fila corresponde a otro período.
				    continue;
				}
				// FECHA
				// =================================================

				String fechaPago;

				boolean mesValido = mes.matches("\\d+");

				boolean anioValido = anio.matches("\\d+");

				boolean mesInvalido = mes.isEmpty() || mes.equals("0") || !mesValido;

				boolean anioInvalido = anio.isEmpty() || anio.equals("0") || !anioValido;

				// =================================================
				// FECHA INVALIDA
			
			
				
				// =================================================

				if (mesInvalido || anioInvalido) {

					System.out.println("⚠ Fecha inválida en fila: " + (i + 1) + " | MES=" + mes + " | AÑO=" + anio);

					fechaPago = "00/00/0000";

				}

				// =================================================
				// FECHA VALIDA
				// =================================================

				else {

					fechaPago = obtenerUltimoDiaMes(mes, anio);
				}

				// =================================================
				// VALORES DEFAULT
				// =================================================

				String linea = "0";
				String opGlobal = "0";
				

				// =================================================
				// SOLO PARA PRODUCTOS VALIDOS
				// =================================================

				if (!producto.equals("0")) {

					// =============================================
					// SI NO ENCUENTRA MATCH
					// DEFAULT = LINEA 5
					// =============================================

					linea = "5";

					// =============================================
					// OP GLOBAL DEFAULT SEGUN PRODUCTO
					// PARA LINEA 5
					// =============================================

					if (producto.equals("23")) {

						opGlobal = "731386";

					} else if (producto.equals("50")) {

						opGlobal = "717081";
					}

					// =============================================
					// BUSCAR MATCH JUR + UDO
					// =============================================

					for (RegistroPolGlob reg : maestroPolGlob) {

						boolean coincide = reg.jur.equals(jur) && reg.udo.equals(udo);

						if (coincide) {

							// =====================================
							// LINEA REAL
							// =====================================

							linea = reg.linea;

							// =====================================
							// OP GLOBAL REAL
							// =====================================

							if (producto.equals("23")) {

								if (!reg.opGlobal23.isEmpty()) {

									opGlobal = reg.opGlobal23;
								}

							} else if (producto.equals("50")) {

								if (!reg.opGlobal50.isEmpty()) {

									opGlobal = reg.opGlobal50;
								}
							}

							break;
						}
					}
				}
				// =================================================
				// ARMAR LINEA CSV
				// =================================================

				String lineaCsv = String.join(";", producto, opGlobal, linea, fechaPago, cuentaContable, importe);

				// =================================================
				// AGRUPAR POR CHEQUE
				// =================================================

				registrosPorCheque.computeIfAbsent(numeroCheque, k -> new ArrayList<>()).add(lineaCsv);
				filasProcesadas++;

				try {

				    BigDecimal imp =
				            new BigDecimal(importe);

				    totalPorChequeArchivo.merge(
				            numeroCheque,
				            imp,
				            BigDecimal::add);

				    filasPorChequeArchivo.merge(
				            numeroCheque,
				            1,
				            Integer::sum);

				} catch (Exception e) {

				    System.out.println(
				            "⚠ Error importe fila "
				                    + (i + 1));
				}
			}
			System.out.println();
			System.out.println("=========== AUDITORIA ===========");

			System.out.println(
			        "Filas leidas     : "
			                + filasLeidas);

			System.out.println(
			        "Filas procesadas : "
			                + filasProcesadas);

			System.out.println(
			        "Filas descartadas: "
			                + filasDescartadas);

			System.out.println();

			for (String cheque : totalPorChequeArchivo.keySet()) {

			    System.out.println(
			            "Cheque: "
			                    + cheque);

			    System.out.println(
			            "   Filas : "
			                    + filasPorChequeArchivo.get(cheque));

			    System.out.println(
			            "   Total : "
			                    + totalPorChequeArchivo.get(cheque));

			    System.out.println();
			   
			}
		}
		
	}
	

	// ============================================================
	// GENERAR CSV POR CHEQUE
	// ============================================================

	private static void generarCsvPorCheque(Map<String, List<String>> registrosPorCheque) throws Exception {

		for (String cheque : registrosPorCheque.keySet()) {

			String rutaSalida = CARPETA_SALIDA + cheque + ".csv";

			BigDecimal total = BigDecimal.ZERO;

			try (BufferedWriter writer = Files.newBufferedWriter(Paths.get(rutaSalida))) {

				for (String linea : registrosPorCheque.get(cheque)) {

					writer.write(linea);

					writer.newLine();

					// ============================================
					// SEPARAR CAMPOS CSV
					// ============================================

					String[] partes = linea.split(";");

					// ============================================
					// VALIDAR IMPORTE
					// ============================================

					if (partes.length > 5) {

						String importe = partes[5];

						if (!importe.isEmpty()) {

							total = total.add(new BigDecimal(importe));
						}

					} else {

						System.out.println("⚠ Línea CSV incompleta: " + linea);
					}
				}

				// ================================================
				// TOTAL FINAL
				// ================================================

				writer.newLine();

				writer.write("TOTAL;;;;;" + total.toPlainString());
			}

			System.out.println("✅ CSV generado: " + cheque);
		}
	}

	// ============================================================
	// CUENTA CONTABLE
	// ============================================================

	private static String obtenerCuentaContable(String producto) {

		switch (producto) {

		case "23":

			return "1030101010100040000";

		case "50":

			return "1030101010100070000";

		default:

			return "0";
		}
	}

	// ============================================================
	// OBTENER ULTIMO DIA MES
	// ============================================================

	private static String obtenerUltimoDiaMes(String mesStr, String anioStr) {

		int mes = Integer.parseInt(mesStr);

		int anio = Integer.parseInt(anioStr);

		YearMonth yearMonth = YearMonth.of(anio, mes);

		return yearMonth.atEndOfMonth().format(FORMATO_FECHA);
	}

	// ============================================================
	// LEER CELDA STRING
	// ============================================================

	private static String getCellAsString(Cell cell) {

		if (cell == null)
			//
			return "";

		switch (cell.getCellType()) {

		case STRING:

			return cell.getStringCellValue().trim();

		case NUMERIC:

			double val = cell.getNumericCellValue();

			BigDecimal bd = BigDecimal.valueOf(val);

			return bd.stripTrailingZeros().toPlainString();

		case BOOLEAN:

			return String.valueOf(cell.getBooleanCellValue());

		default:

			return "";
		
			
		}
	}

	// ============================================================
	// NORMALIZAR TEXTO
	// ============================================================

	private static String normalizarTexto(String texto) {

		if (texto == null) {
			return "";
		}

		return texto.trim().replace(".0", "");
	}

	// ============================================================
	// CLASE AUXILIAR
	// ============================================================

	static class RegistroPolGlob {

		String linea;

		String opGlobal23;

		String opGlobal50;

		String jur;

		String udo;
	}
}