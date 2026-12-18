/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Main.java to edit this template
 */
package main;

/**
 *
 * @author Santiago Efrain Itzincab Poot
 */
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import org.apache.poi.ss.usermodel.*;
import java.io.IOException;
import java.io.BufferedReader;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.EncryptedDocumentException;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;


public class main {
    public static void main(String[] args) throws IOException {
        // Especifica la ruta del archivo txt que contiene las ubicaciones de los archivos Excel
        String rutaArchivoTxt = "Variables.txt";
        
        
        // Variables para almacenar las ubicaciones de los archivos xls
        String ubicacionArchivo1 = null; // Archivo académicos
        String ubicacionArchivo2 = null; // Archivo alumnos
        String ubicacionArchivo3 = null; // Archivo salida
        
        int z1 = 0, z2 = 0, z3 = 0, z4 = 0; //comentarios academicos
        int x1 = 0, x2 = 0, x3 = 0, x4 = 0; // comentarios alumnos
        
        try (BufferedReader br = new BufferedReader(new FileReader(rutaArchivoTxt))) {
            String line;
            while ((line = br.readLine()) != null) {
            // Ignorar las líneas que comienzan con "#" o "//"
            if (line.trim().startsWith("#") || line.trim().startsWith("//")) {
                continue;
            }
            // Asignar los valores a las variables según corresponda
            if (ubicacionArchivo1 == null) {
                ubicacionArchivo1 = line;
            } 
            else if (ubicacionArchivo2 == null) {
                ubicacionArchivo2 = line;
            } 
            else if (ubicacionArchivo3 == null) {
                ubicacionArchivo3 = line;
                String archivoOriginal = ubicacionArchivo3;
        
        DateTimeFormatter formato =
        DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss");
        String fecha = LocalDateTime.now().format(formato);
        String archivoCopia = archivoOriginal.replace(
        ".xlsx",
        "_" + fecha + ".xlsx");
        Files.copy(
        Path.of(archivoOriginal),
        Path.of(archivoCopia),
        StandardCopyOption.REPLACE_EXISTING
);
        // A partir de aquí el programa trabajará con la copia
        ubicacionArchivo3 = archivoCopia;
            } 
            else if (z1 == 0) {
                z1 = Integer.parseInt(line);
            } 
            else if (z2 == 0) {
                z2 = Integer.parseInt(line);
            } 
            else if (z3 == 0) {
                z3 = Integer.parseInt(line);
            }  
            else if (z4 == 0) {
                z4 = Integer.parseInt(line);
            } 
            else if (x1 == 0) {
                x1 = Integer.parseInt(line);
            } 
            else if (x2 == 0) {
                x2 = Integer.parseInt(line);
            } 
            else if (x3 == 0) {
                x3 = Integer.parseInt(line);
            } 
            else if (x4 == 0) {
                x4 = Integer.parseInt(line);
            }
            }
        } 
        catch (IOException e) {
            e.printStackTrace();
        }
        // Verifica si las ubicaciones de los archivos xls se han leído correctamente
        if (ubicacionArchivo1 != null && ubicacionArchivo2 != null) {
            try {
                // Cargar archivos Excel
                FileInputStream fileInputStream1 = new FileInputStream(ubicacionArchivo1);
                FileInputStream fileInputStream2 = new FileInputStream(ubicacionArchivo2);
                Workbook workbook1 = WorkbookFactory.create(fileInputStream1);
                Workbook workbook2 = WorkbookFactory.create(fileInputStream2);

                // pagina de comentarios, descomentar
                copiarColumna(workbook1, ubicacionArchivo3, z1, z2, z3, z4, "Academicos");
                copiarColumna(workbook2, ubicacionArchivo3, x1, x2, x3, x4, "Alumnos");                                

                // Cerrar los InputStream y liberar recursos
                fileInputStream1.close();
                fileInputStream2.close();
                workbook1.close();
                workbook2.close();
                
                //preguntas
                preguntas(ubicacionArchivo1, ubicacionArchivo3, ubicacionArchivo2);
                
                //promedios
                promedios(ubicacionArchivo3);
                
                //Resultados
                resultados(ubicacionArchivo3);
                
                //Tabla final
                tablaFinal(ubicacionArchivo3);
                
                System.out.println("Archivo de salida.");
            } catch (IOException | EncryptedDocumentException e) {
                e.printStackTrace();
            }
        } else {
            System.out.println("Error al leer las ubicaciones de los archivos xls.");
        }
        
    }
    
    //funcion para copiar comentarios
    private static void copiarColumna(Workbook workbook, String ubicacionArchivo3, int columnaComentario, int columnaNombre, int columnaApellido, int columnaCorreo, String origen) {
    if (ubicacionArchivo3 != null) {
            try {
                    FileInputStream fileInputStream3 = new FileInputStream(ubicacionArchivo3);
                    Workbook workbook3 = WorkbookFactory.create(fileInputStream3);    
                    Sheet hojaSalida = workbook3.getSheetAt(4); // Índice 4 para la hoja 5
                    // Obtener la última fila de la hoja de salida
                    int rowNum = hojaSalida.getLastRowNum();
    // Obtener la hoja del archivo de entrada (supongamos que es la primera hoja)
    Sheet hojaEntrada = workbook.getSheetAt(0);
    // Iterar sobre las filas y copiar los datos de las columnas especificadas a la hoja de salida, comenzando desde la fila 2
    for (int i = 1; i <= hojaEntrada.getLastRowNum(); i++) {
        Row row = hojaEntrada.getRow(i);
        if (row != null) {
            // Crear nueva fila en la hoja de salida
            Row filaSalida = hojaSalida.createRow(++rowNum);           
            // Copiar celda de comentario a la columna E (índice 4) en la hoja de salida
            Cell celdaComentario = row.getCell(columnaComentario);
            if (celdaComentario != null) {
                Cell celdaSalidaComentario = filaSalida.createCell(4); // Columna E (índice 4)
                celdaSalidaComentario.setCellValue(celdaComentario.getStringCellValue());
            }
            // Copiar celda de nombre a la columna A (índice 0) en la hoja de salida
            Cell celdaNombre = row.getCell(columnaNombre);
            if (celdaNombre != null) {
                Cell celdaSalidaNombre = filaSalida.createCell(5); // Columna A (índice 0)
                celdaSalidaNombre.setCellValue(celdaNombre.getStringCellValue());
            }
            // Copiar celda de apellido a la columna B (índice 1) en la hoja de salida
            Cell celdaApellido = row.getCell(columnaApellido);
            if (celdaApellido != null) {
                Cell celdaSalidaApellido = filaSalida.createCell(6); // Columna B (índice 1)
                celdaSalidaApellido.setCellValue(celdaApellido.getStringCellValue());
            }
            // Copiar celda de correo a la columna C (índice 2) en la hoja de salida
            Cell celdaCorreo = row.getCell(columnaCorreo);
            if (celdaCorreo != null) {
                Cell celdaSalidaCorreo = filaSalida.createCell(7); // Columna C (índice 2)
                celdaSalidaCorreo.setCellValue(celdaCorreo.getStringCellValue());
            }
            // Asignar el origen en la columna D (índice 3) en la hoja de salida
            Cell celdaOrigen = filaSalida.createCell(3); // Columna D (índice 3)
            celdaOrigen.setCellValue(origen);
        }
        }
                 // Guardar el archivo de salida
                FileOutputStream fileOutputStream = new FileOutputStream(ubicacionArchivo3);
                workbook3.write(fileOutputStream);
                // Cerrar los InputStream y liberar recursos
                fileInputStream3.close();
                workbook3.close();

            } catch (IOException | EncryptedDocumentException e) {
                e.printStackTrace();
            }
        } else {
            System.out.println("Error al leer las ubicaciones del archivos salida xls.");
        }   
    }
    
    private static void preguntas(String ubicacionArchivo,String ubicacionArchivo3, String ubicacionArchivo2){
        String ArchivoSalida = ubicacionArchivo3;
        String ArchivoEntrada = ubicacionArchivo;
        String ArchivoEntrada2 = ubicacionArchivo2;
        String rutaArchivoTxt = "PreguntasAcademicos.txt";
        String rutaArchivoTxt2 = "PreguntasAlumnos.txt";
        int fin = 0;
        if (ArchivoSalida != null) {
            try {
                FileInputStream fileInputStream3 = new FileInputStream(ArchivoSalida);
                Workbook workbook3 = WorkbookFactory.create(fileInputStream3);
                Sheet hojapreguntas = workbook3.getSheetAt(0);// Índice 0 para la hoja 1
                fin = hojapreguntas.getLastRowNum();               
                FileOutputStream fileOutputStream = new FileOutputStream(ArchivoSalida);
                workbook3.write(fileOutputStream);
                fileInputStream3.close();
                workbook3.close();
            } catch (IOException | EncryptedDocumentException e) {
                e.printStackTrace();
            }
        }
         else {
            System.out.println("Error al leer las ubicaciones del archivos salida xls.");
        }
        System.out.println(fin);
        fin= fin + 1;
        try (BufferedReader br = new BufferedReader(new FileReader(rutaArchivoTxt))) {
            String linea;
            Integer line1 = null, line2 = null;

            while ((linea = br.readLine()) != null) {
                // Ignorar las líneas que comienzan con "#" o "//"
                if (linea.trim().startsWith("#") || linea.trim().startsWith("//")) {
                    continue;
                }

                if (line1 == null) {
                    line1 = Integer.parseInt(linea);
                } else if (line2 == null) {
                    line2 = Integer.parseInt(linea);
                    copiar(ArchivoEntrada,line1, line2, ArchivoSalida, fin, "Academicos");
                    line1 = null; // Reiniciar line1 para leer el siguiente par
                    line2 = null; // Reiniciar line2 para leer el siguiente par
                }
            }
        }catch (IOException e) {
            e.printStackTrace();
        }     
        
        if (ArchivoSalida != null) {
            try {
                FileInputStream fileInputStream3 = new FileInputStream(ArchivoSalida);
                Workbook workbook3 = WorkbookFactory.create(fileInputStream3);
                Sheet hojapreguntas = workbook3.getSheetAt(0);// Índice 0 para la hoja 5
                fin = hojapreguntas.getLastRowNum();               
                FileOutputStream fileOutputStream = new FileOutputStream(ArchivoSalida);
                workbook3.write(fileOutputStream);
                fileInputStream3.close();
                workbook3.close();
            } catch (IOException | EncryptedDocumentException e) {
                e.printStackTrace();
            }
        }
         else {
            System.out.println("Error al leer las ubicaciones del archivos salida xls.");
        }
        System.out.println(fin);
        fin = fin + 1;
        try (BufferedReader br = new BufferedReader(new FileReader(rutaArchivoTxt2))) {
            String linea;
            Integer line1 = null, line2 = null;

            while ((linea = br.readLine()) != null) {
                // Ignorar las líneas que comienzan con "#" o "//"
                if (linea.trim().startsWith("#") || linea.trim().startsWith("//")) {
                    continue;
                }

                if (line1 == null) {
                    line1 = Integer.parseInt(linea);
                } else if (line2 == null) {
                    line2 = Integer.parseInt(linea);
                    copiar(ArchivoEntrada2,line1, line2, ArchivoSalida, fin, "Alumnos");
                    line1 = null; // Reiniciar line1 para leer el siguiente par
                    line2 = null; // Reiniciar line2 para leer el siguiente par
                }
            }
        }catch (IOException e) {
            e.printStackTrace();
        }
    }
    private static void copiar(String ArchivoEntrada,int linea1, int linea2, String ArchivoSalida, int inicio, String usuario){
        if (ArchivoSalida != null && ArchivoEntrada != null) {
            try {
                FileInputStream fileInputStream3 = new FileInputStream(ArchivoSalida);
                Workbook workbook3 = WorkbookFactory.create(fileInputStream3);
                FileInputStream fileInputStream1 = new FileInputStream(ArchivoEntrada);
                Workbook workbook = WorkbookFactory.create(fileInputStream1);
                Sheet hojapreguntas = workbook3.getSheetAt(0);// Índice 0 para la hoja 5
                System.out.println("Linea 1: " + linea1);
                System.out.println("Linea 2: " + linea2);
                
                
        // Obtener la hoja del archivo de entrada (supongamos que es la primera hoja)
        Sheet hojaEntrada = workbook.getSheetAt(0);
        int filaInicioSalida = inicio;
        
        
         // Fila de inicio en la hoja de salida
for (int i = 1; i <= hojaEntrada.getLastRowNum(); i++) { // Empieza en la fila 1 de la hoja de entrada
    Row row = hojaEntrada.getRow(i);
    if (row != null) {
        // Obtener la fila correspondiente en la hoja de salida
        Row filaSalida = hojapreguntas.getRow(filaInicioSalida);
        
        // Si la fila no existe, se crea.
        if (filaSalida == null) {
            filaSalida = hojapreguntas.createRow(filaInicioSalida);
        }
        Cell celdaUsuario = filaSalida.createCell(0); // Columna A
        celdaUsuario.setCellValue(usuario);
        // Obtener la celda de comentario en la columna (índice) en la hoja de entrada
        Cell celdaComentario = row.getCell(linea1);

        // Crear o reutilizar la celda en la hoja de salida
        Cell celdaSalidaComentario = filaSalida.createCell(linea2); // Columna (índice)
        
        if (celdaComentario != null) {
            // Si la celda no es nula, copiar el valor
            celdaSalidaComentario.setCellValue(celdaComentario.getNumericCellValue());
        } else {
            // Si la celda es nula, establecerla como vacía (opcional)
            celdaSalidaComentario.setBlank();
        }

        // Incrementar el índice de fila de salida para la siguiente iteración
        filaInicioSalida++;
    }
}

// Imprimir el valor final de filaInicioSalida después de que termine el bucle
System.out.println("Valor final de filaInicioSalida: " + filaInicioSalida);

                // Guardar el archivo de salida
                FileOutputStream fileOutputStream = new FileOutputStream(ArchivoSalida);
                workbook3.write(fileOutputStream);

                // Cerrar los InputStream y liberar recursos
                fileInputStream3.close();
                workbook3.close();
                fileInputStream1.close();
                workbook.close(); 
            } catch (IOException | EncryptedDocumentException e) {
                e.printStackTrace();
            }
        }
         else {
            System.out.println("Error al leer las ubicaciones del archivos salida xls.");
        }       
    }
    
    private static void promedios(String ubicacionArchivo3) {
        try {
            String excelFilePath = ubicacionArchivo3;
            String txtFilePath = "Promedios.txt";
            insertFormulasFromTxt(excelFilePath, txtFilePath);
        } catch (IOException e) {
            e.printStackTrace();
        }
    }
    public static void insertFormulasFromTxt(String excelFilePath, String txtFilePath) throws IOException {
        try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
            String line;
            while ((line = br.readLine()) != null) {
                String[] parts = line.split(" ", 3);
                if (parts.length == 3) {
                    String column = parts[0];
                    int startRow = Integer.parseInt(parts[1]) - 1;
                    String formula = parts[2];
                    insertValuesInColumn(excelFilePath, column, startRow, formula);
                }
            }
        }
    }
    public static void insertValuesInColumn(String excelFilePath, String column, int startRow, String formula) throws IOException {
        FileInputStream fileInputStream = new FileInputStream(excelFilePath);
        Workbook workbook = new XSSFWorkbook(fileInputStream);
        Sheet sheet = workbook.getSheetAt(0);

        int columnIndex = CellReference.convertColStringToIndex(column);
        int lastRowNum = sheet.getLastRowNum();

        for (int i = startRow; i <= lastRowNum; i++) {
            Row row = sheet.getRow(i);
            if (row == null) {
                row = sheet.createRow(i);
            }

            Cell cell = row.createCell(columnIndex);

            // Calcular el promedio según la fórmula
            double result = calculateAverage(sheet, formula, i + 1);
            cell.setCellValue(result);
        }

        fileInputStream.close();
        FileOutputStream fileOutputStream = new FileOutputStream(excelFilePath);
        workbook.write(fileOutputStream);
        fileOutputStream.close();
        workbook.close();
    }
    private static double calculateAverage(Sheet sheet, String formula, int row) {
    String cleanFormula = formula.replace("{row}", String.valueOf(row));
    String[] ranges = cleanFormula.split("PROMEDIO\\(|\\)|,|:");

    double sum = 0;
    int count = 0;

    for (String part : ranges) {
        part = part.trim();
        if (!part.isEmpty()) {
            try {
                String columnPart = part.replaceAll("\\d+", ""); // Extrae la parte de columna (letras)
                String rowPart = part.replaceAll("\\D+", ""); // Extrae la parte de fila (números)
                
                if (!columnPart.isEmpty() && !rowPart.isEmpty()) {
                    int colIndex = CellReference.convertColStringToIndex(columnPart);
                    int rowIndex = Integer.parseInt(rowPart) - 1;

                    Row sheetRow = sheet.getRow(rowIndex);
                    if (sheetRow != null) {
                        Cell cell = sheetRow.getCell(colIndex);
                        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
                            sum += cell.getNumericCellValue();
                            count++;
                        }
                    }
                }
            } catch (NumberFormatException e) {
                System.err.println("Error de formato en la fórmula: " + formula);
                e.printStackTrace();
            }
        }
    }

    return count == 0 ? 0 : sum / count;
}

    public static void tablaFinal(String ubicacionArchivo3) throws IOException{
        String excelFilePath = ubicacionArchivo3;
        String txtFilePath = "Resultados.txt";
        lineaResultados(excelFilePath, txtFilePath);
    }
    public static void lineaResultados(String excelFilePath, String txtFilePath)throws IOException{
        try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
            String line;
            while ((line = br.readLine()) != null) {
                String[] parts = line.split(" ", 3);
                if (parts.length == 3) {
                    String column = parts[0];
                    int startRow = Integer.parseInt(parts[1]) - 1;
                    String formula = parts[2];
                    insertarFinal(excelFilePath, column, startRow, formula);
                }
            }
        }   
    }
    public static void insertarFinal(String excelFilePath, String column, int startRow, String formula) throws IOException {
        try (FileInputStream fis = new FileInputStream(excelFilePath);
             Workbook workbook = new XSSFWorkbook(fis)) {
            Sheet sheet = workbook.getSheetAt(2); // Selecciona la hoja 3 (índice basado en 0)

            int columnIndex = CellReference.convertColStringToIndex(column); // Convierte la letra de columna a índice

            Row row = sheet.getRow(startRow);
            if (row == null) {
                row = sheet.createRow(startRow);
            }
            Cell cell = row.getCell(columnIndex);
            if (cell == null) {
                cell = row.createCell(columnIndex);
            }
            cell.setCellFormula(formula); // Inserta la fórmula en la celda

            try (FileOutputStream fos = new FileOutputStream(excelFilePath)) {
                workbook.write(fos); // Guarda el archivo con las fórmulas insertadas
            }
        }
    }
    
    public static void resultados(String ubicacionArchivo3) throws IOException {
        String excelFilePath = ubicacionArchivo3;
        String txtFilePath = "Evaluacion.txt";
        String txtFilePath2 = "Evaluacion2.txt";
        lineasFormulas(excelFilePath, txtFilePath);
        lineaEvaluacion(excelFilePath, txtFilePath2);
    }
    public static void lineasFormulas(String excelFilePath, String txtFilePath) throws IOException {
    try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
        String line;
        while ((line = br.readLine()) != null) {
            String[] parts = line.split(" ");
            if (parts.length == 7) {
                String column = parts[0];
                int startRow = Integer.parseInt(parts[1]) - 1;
                String tipoValor = parts[2]; // "Academicos" o "Alumnos"
                String startCell = parts[3];
                String endCell = parts[4];
                String criterio1 = parts[5]; // <=5
                String criterio2 = parts[6]; // <6
                
                // Obtener el resultado aplicando los criterios y filtros
                int resultado = evaluarFormula(tipoValor, startCell, endCell, criterio1, criterio2, excelFilePath);
                
                // Insertar el resultado en el archivo Excel
                insertarResultado(excelFilePath, column, startRow, resultado);
            }
        }
    }
}
    public static void insertarResultado(String excelFilePath, String column, int startRow, int resultado) throws IOException {
        try (FileInputStream fis = new FileInputStream(excelFilePath);
             XSSFWorkbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(1); // Hoja "Datos"
            int columnIndex = column.charAt(0) - 'A';

            // Escribir el resultado en la celda especificada
            Row row = sheet.getRow(startRow);
            if (row == null) {
                row = sheet.createRow(startRow);
            }
            Cell cell = row.getCell(columnIndex, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
            cell.setCellValue(resultado);

            // Guardar los cambios en el archivo Excel
            try (FileOutputStream fos = new FileOutputStream(excelFilePath)) {
                workbook.write(fos);
            }
        }
    }
    public static int evaluarFormula(String tipoValor, String startCell, String endCell, String criterio1, String criterio2, String excelFilePath) throws IOException {
    try (FileInputStream fis = new FileInputStream(excelFilePath);
         Workbook workbook = new XSSFWorkbook(fis)) {

        Sheet sheet = workbook.getSheetAt(0); // Hoja "Datos"
        int count = 0;

        // Convertir el rango a índices
        int startRow = Integer.parseInt(startCell.substring(1)) - 1;
        int endRow = Integer.parseInt(endCell.substring(1)) - 1;
        int colIndexA = 'A' - 'A'; // Columna A (para el tipo de valor)
        int colIndexB = startCell.charAt(0) - 'A'; // Columna B (para el valor numérico)

        // Extraer operador y valor numérico para cada criterio
        String[] parsedCriterio1 = parseCriterio(criterio1);
        String[] parsedCriterio2 = parseCriterio(criterio2);
        
        String operador1 = parsedCriterio1[0];
        double valor1 = Double.parseDouble(parsedCriterio1[1]);
        
        String operador2 = parsedCriterio2[0];
        double valor2 = Double.parseDouble(parsedCriterio2[1]);

        // Evaluar cada celda en el rango especificado
        for (int i = startRow; i <= endRow; i++) {
            Row row = sheet.getRow(i);
            if (row != null) {
                Cell cellTipo = row.getCell(colIndexA);
                Cell cellValor = row.getCell(colIndexB);

                // Verificar si el tipo de valor en A coincide con el tipo especificado en el archivo .txt
                if (cellTipo != null && cellTipo.getCellType() == CellType.STRING) {
                    String tipoActual = cellTipo.getStringCellValue().trim();
                    
                    // Filtrar solo si el tipoActual coincide con tipoValor
                    if (tipoActual.equalsIgnoreCase(tipoValor) && cellValor != null) {
                        double cellValue;

                        // Intentar convertir el valor de la celda a numérico si es posible
                        if (cellValor.getCellType() == CellType.NUMERIC) {
                            cellValue = cellValor.getNumericCellValue();
                        } else if (cellValor.getCellType() == CellType.STRING) {
                            try {
                                cellValue = Double.parseDouble(cellValor.getStringCellValue());
                            } catch (NumberFormatException e) {
                                continue; // Ignorar celdas no convertibles a número
                            }
                        } else {
                            continue; // Ignorar celdas de tipo no numérico y no string
                        }

                        // Aplicar ambos criterios en el mismo valor
                        boolean cumpleCriterio1 = evaluaCriterio(cellValue, operador1, valor1);
                        boolean cumpleCriterio2 = evaluaCriterio(cellValue, operador2, valor2);

                        // Incrementar contador solo si se cumplen ambos criterios
                        if (cumpleCriterio1 && cumpleCriterio2) {
                            count++;
                        }
                    }
                }
            }
        }
        return count;
    }
}
    public static String[] parseCriterio(String criterio) {
    String operador = "";
    String valor = "";

    if (criterio.startsWith("<=")) {
        operador = "<=";
        valor = criterio.substring(2);
    } else if (criterio.startsWith("<")) {
        operador = "<";
        valor = criterio.substring(1);
    } else if (criterio.startsWith(">=")) {
        operador = ">=";
        valor = criterio.substring(2);
    } else if (criterio.startsWith(">")) {
        operador = ">";
        valor = criterio.substring(1);
    } else if (criterio.startsWith("=")) {
        operador = "=";
        valor = criterio.substring(1);
    }

    return new String[] { operador, valor };
}
    public static boolean evaluaCriterio(double cellValue, String operador, double valor) {
    switch (operador) {
        case "<=":
            return cellValue <= valor;
        case "<":
            return cellValue < valor;
        case ">=":
            return cellValue >= valor;
        case ">":
            return cellValue > valor;
        case "=":
            return cellValue == valor;
        default:
            return false;
    }
}

    public static void lineaEvaluacion(String excelFilePath, String txtFilePath)throws IOException{
        try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
            String line;
            while ((line = br.readLine()) != null) {
                String[] parts = line.split(" ", 3);
                if (parts.length == 3) {
                    String column = parts[0];
                    int startRow = Integer.parseInt(parts[1]) - 1;
                    String formula = parts[2];
                    insertarEvaluacion(excelFilePath, column, startRow, formula);
                }
            }
        }   
    }
    public static void insertarEvaluacion(String excelFilePath, String column, int startRow, String formula) throws IOException {
        try (FileInputStream fis = new FileInputStream(excelFilePath);
             Workbook workbook = new XSSFWorkbook(fis)) {
            Sheet sheet = workbook.getSheetAt(1); // Selecciona la hoja 3 (índice basado en 0)

            int columnIndex = CellReference.convertColStringToIndex(column); // Convierte la letra de columna a índice

            Row row = sheet.getRow(startRow);
            if (row == null) {
                row = sheet.createRow(startRow);
            }
            Cell cell = row.getCell(columnIndex);
            if (cell == null) {
                cell = row.createCell(columnIndex);
            }
            cell.setCellFormula(formula); // Inserta la fórmula en la celda

            try (FileOutputStream fos = new FileOutputStream(excelFilePath)) {
                workbook.write(fos); // Guarda el archivo con las fórmulas insertadas
            }
        }
    }
}

