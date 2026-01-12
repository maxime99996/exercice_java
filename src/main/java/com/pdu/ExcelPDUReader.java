import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.text.SimpleDateFormat;
import java.util.Date;

public class ExcelPDUReader {

    public static void main(String[] args) {

        if (args.length == 0) {
            System.out.println("Usage : java -jar excel-pdu-reader.jar <Histo_GT_DC_Bry1_19032023.xlsx>");
            return;
        }

        String filePath = args[0];

        try (FileInputStream fis = new FileInputStream(new File(filePath));
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheet("A01");

            if (sheet == null) {
                System.out.println("L'onglet A01 n'existe pas dans le fichier");
                return;
            }

            // ===== AFFICHAGE DU NOM DE L'ONGLET =====
            System.out.println(sheet.getSheetName());
            System.out.println("=".repeat(60));

            // ===== AFFICHAGE DU NOM DE LA COLONNE HEURE =====
            Row headerRow = sheet.getRow(0);
            if (headerRow != null) {
                String heureColumnName = headerRow.getCell(0).getStringCellValue();
                System.out.println(heureColumnName + " :");
            }

            // ===== LECTURE DES DONNÉES =====
            readPDUData(sheet);

        } catch (IOException e) {
            System.err.println("Erreur lors de la lecture du fichier : " + e.getMessage());
            e.printStackTrace();
        }
    }

    private static void readPDUData(Sheet sheet) {
        SimpleDateFormat dateTimeFormat = new SimpleDateFormat("dd/MM/yyyy HH:mm");

        int startRow = 2;

        for (int rowIndex = startRow; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) continue;

            Cell timeCell = row.getCell(0);
            String heure = "";

            if (timeCell != null && timeCell.getCellType() == CellType.NUMERIC) {
                if (DateUtil.isCellDateFormatted(timeCell)) {
                    Date date = timeCell.getDateCellValue();
                    heure = dateTimeFormat.format(date);
                } else {
                    heure = getCellValueAsString(timeCell);
                }
            } else {
                heure = getCellValueAsString(timeCell);
            }

            if (heure.trim().isEmpty()) {
                continue;
            }

            System.out.println("\n" + heure + " :");

            readPDUValues(row);
        }
    }

    private static void readPDUValues(Row row) {
        Sheet sheet = row.getSheet();
        Row headerRow = sheet.getRow(0);

        String ip11 = getCellValueAsString(headerRow.getCell(3));
        String courant11 = getCellValueAsString(row.getCell(3));
        String puissance11 = getCellValueAsString(row.getCell(4));
        String facteur11 = getCellValueAsString(row.getCell(5));
        String tension11 = getCellValueAsString(row.getCell(6));

        System.out.println("    PDU 1.1 : " + ip11 + " - " +
                courant11 + " A - " +
                puissance11 + " VA - " +
                facteur11 + " - " +
                tension11 + " V");

        String ip12 = getCellValueAsString(headerRow.getCell(15));
        String courant12 = getCellValueAsString(row.getCell(15));
        String puissance12 = getCellValueAsString(row.getCell(16));
        String facteur12 = getCellValueAsString(row.getCell(17));
        String tension12 = getCellValueAsString(row.getCell(18));

        System.out.println("    PDU 1.2 : " + ip12 + " - " +
                courant12 + " A - " +
                puissance12 + " VA - " +
                facteur12 + " - " +
                tension12 + " V");

        String ip21 = getCellValueAsString(headerRow.getCell(27));
        String courant21 = getCellValueAsString(row.getCell(27));
        String puissance21 = getCellValueAsString(row.getCell(28));
        String facteur21 = getCellValueAsString(row.getCell(29));
        String tension21 = getCellValueAsString(row.getCell(30));

        System.out.println("    PDU 2.1 : " + ip21 + " - " +
                courant21 + " A - " +
                puissance21 + " VA - " +
                facteur21 + " - " +
                tension21 + " V");

        String ip22 = getCellValueAsString(headerRow.getCell(39));
        String courant22 = getCellValueAsString(row.getCell(39));
        String puissance22 = getCellValueAsString(row.getCell(40));
        String facteur22 = getCellValueAsString(row.getCell(41));
        String tension22 = getCellValueAsString(row.getCell(42));

        System.out.println("    PDU 2.2 : " + ip22 + " - " +
                courant22 + " A - " +
                puissance22 + " VA - " +
                facteur22 + " - " +
                tension22 + " V");
    }

    private static String getCellValueAsString(Cell cell) {
        if (cell == null) {
            return "";
        }

        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    Date date = cell.getDateCellValue();
                    SimpleDateFormat sdf = new SimpleDateFormat("HH:mm:ss");
                    return sdf.format(date);
                } else {
                    double numValue = cell.getNumericCellValue();
                    if (numValue == Math.floor(numValue)) {
                        return String.valueOf((int) numValue);
                    }
                    return String.valueOf(numValue);
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                return cell.getCellFormula();
            case BLANK:
                return "";
            default:
                return "";
        }
    }
}
