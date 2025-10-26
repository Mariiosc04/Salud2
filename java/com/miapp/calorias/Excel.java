package com.miapp.calorias;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.*;

import java.io.*;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;

public class Excel {

    private static final String BASE_NAME = "registro_calorias_";

   
    public static void exportToExcel(List<String[]> registros) throws IOException {
        if (registros == null || registros.isEmpty()) {
            throw new IOException("No hay registros para exportar.");
        }

        String fecha = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss"));
        String fileName = BASE_NAME + fecha + ".xlsx";

        XSSFWorkbook workbook = new XSSFWorkbook();
        XSSFSheet sheet = workbook.createSheet("Registro");

        
        Row header = sheet.createRow(0);
        String[] columnas = {"Fecha", "Tipo", "Comida", "Calorías", "Objetivo kcal"};
        for (int i = 0; i < columnas.length; i++) {
            Cell cell = header.createCell(i);
            cell.setCellValue(columnas[i]);
            CellStyle style = workbook.createCellStyle();
            XSSFFont font = workbook.createFont();
            font.setBold(true);
            style.setFont(font);
            cell.setCellStyle(style);
        }

        
        int rowIndex = 1;
        for (String[] datos : registros) {
            Row row = sheet.createRow(rowIndex++);
            for (int i = 0; i < datos.length; i++) {
                row.createCell(i).setCellValue(datos[i]);
            }
        }

       
        for (int i = 0; i < columnas.length; i++) {
            sheet.autoSizeColumn(i);
        }

        try (FileOutputStream fos = new FileOutputStream(fileName)) {
            workbook.write(fos);
        }
        workbook.close();

        System.out.println("Archivo exportado como " + fileName);
    }
}
