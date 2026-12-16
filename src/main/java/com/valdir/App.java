package com.valdir;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class App {

    public static void main(String[] args) {
        String pasta = args.length > 0 ? args[0] : "dados-teste";
        File[] arquivos = new File(pasta).listFiles();

        if (arquivos == null) {
            System.out.println("Pasta não encontrada: " + pasta);
            return;
        }

        int lidos = 0;
        List<String> falhas = new ArrayList<>();

        for (File f : arquivos) {
            String nome = f.getName();
            boolean ehPlanilha = nome.endsWith(".xlsx") || nome.endsWith(".xlsm");
            if (!ehPlanilha || nome.startsWith("~$")) {
                continue;
            }

            try {
                String frase = lerFraseRecebemos(f);
                if (frase == null) {
                    falhas.add(nome + " (sem a frase 'Recebemos')");
                } else {
                    System.out.println(frase);
                    lidos++;
                }
            } catch (Exception e) {
                falhas.add(nome + " (" + e.getMessage() + ")");
            }
        }

        System.out.println("\nLidos com sucesso: " + lidos);
        System.out.println("Com problema: " + falhas.size());
        for (String falha : falhas) {
            System.out.println(" - " + falha);
        }
    }

    static String lerFraseRecebemos(File arquivo) throws IOException {
        try (FileInputStream in = new FileInputStream(arquivo);
             XSSFWorkbook workbook = new XSSFWorkbook(in)) {

            for (Row linha : workbook.getSheetAt(0)) {
                for (Cell celula : linha) {
                    if (celula.getCellType() == CellType.STRING) {
                        String texto = celula.getStringCellValue();
                        if (texto.startsWith("Recebemos")) {
                            return texto;
                        }
                    }
                }
            }
        }
        return null; // não achou a frase
    }
}