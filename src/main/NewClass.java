    public static void resultados(String ubicacionArchivo3) throws IOException{
        String excelFilePath = ubicacionArchivo3;
        String txtFilePath = "Evaluacion.txt";
        lineasFormulas(excelFilePath, txtFilePath);
    }
    public static void lineasFormulas(String excelFilePath, String txtFilePath)throws IOException{
        try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
            String line;
            while ((line = br.readLine()) != null) {
                String[] parts = line.split(" ", 3);
                if (parts.length == 3) {
                    String column = parts[0];
                    int startRow = Integer.parseInt(parts[1]) - 1;
                    String formula = parts[2];
                    insertarResultado(excelFilePath, column, startRow, formula);
                }
            }
        }   
    }
    public static void insertarResultado(String excelFilePath, String column, int startRow, String formula) throws IOException {
        // Abre el archivo Excel
        try (FileInputStream fis = new FileInputStream(excelFilePath);
             XSSFWorkbook workbook = new XSSFWorkbook(fis)) {
             
            // Selecciona la segunda hoja
            Sheet sheet = workbook.getSheetAt(1); // Hoja 2 es el índice 1
            
            // Convierte la letra de la columna a índice de columna
            int columnIndex = column.charAt(0) - 'A';
            
            // Obtiene la celda en la fila y columna especificadas
            Row row = sheet.getRow(startRow);
            if (row == null) {
                row = sheet.createRow(startRow);
            }
            Cell cell = row.getCell(columnIndex, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
            
            // Inserta la fórmula
            cell.setCellFormula(formula);
            
            // Escribe los cambios en el archivo Excel
            try (FileOutputStream fos = new FileOutputStream(excelFilePath)) {
                workbook.write(fos);
            }
        }
    }




    public static void resultados(String ubicacionArchivo3) throws IOException {
        String excelFilePath = ubicacionArchivo3;
        String txtFilePath = "Evaluacion.txt";
        lineasFormulas(excelFilePath, txtFilePath);
    }

    public static void lineasFormulas(String excelFilePath, String txtFilePath) throws IOException {
        try (BufferedReader br = new BufferedReader(new FileReader(txtFilePath))) {
            String line;
            while ((line = br.readLine()) != null) {
                String[] parts = line.split(" ");
                if (parts.length == 7) {
                    String column = parts[0];
                    int startRow = Integer.parseInt(parts[1]) - 1;
                    String tipoValor = parts[2]; // Tipo de valor a buscar ("alumno" o "academicos")
                    String startCell = parts[3];
                    String endCell = parts[4];
                    String criterio1 = parts[5];
                    String criterio2 = parts[6];
                    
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
                            System.out.println(count);
                        }
                    }
                }
            }
        }
        return count;
    }
}

// Función para extraer el operador y el número de un criterio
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

// Función para evaluar el criterio con el operador y el valor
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
