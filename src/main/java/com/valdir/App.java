package com.valdir;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;

public class App {
    public static void main(String[] args) {
        String caminho = "dados-teste/Recibo  Ana Paula Mendes Silva.xlsm";

        try (FileInputStream arquivo = new FileInputStream(caminho);
             XSSFWorkbook workbook = new XSSFWorkbook(arquivo)) {

            Sheet aba = workbook.getSheetAt(0);

            for (Row linha : aba) {
                for (Cell celula : linha) {
                    if (celula.getCellType() == CellType.STRING) {
                        String texto = celula.getStringCellValue();
                        if (texto.startsWith("Recebemos")) {
                            System.out.println(texto);
                        }
                    }
                }
            }

        } catch (IOException e) {
            System.out.println("Erro ao ler o arquivo: " + e.getMessage());
        }
    }
}