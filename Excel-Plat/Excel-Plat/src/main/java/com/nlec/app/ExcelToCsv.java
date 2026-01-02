
package com.nlec.app;

import com.opencsv.CSVWriter;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.usermodel.Row.MissingCellPolicy;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.usermodel.DateUtil;

import org.apache.commons.cli.*;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.text.SimpleDateFormat;
import java.util.*;

/**
 * Programme CLI : lit un fichier Excel (XLS/XLSX) et écrit un fichier plat (CSV/TXT).
 *
 * Paramètres:
 *   --input <chemin>          (obligatoire) Fichier Excel d'entrée.
 *   --output <chemin>         (obligatoire) Fichier CSV/TXT de sortie.
 *   --sep <caractère|mot>     (optionnel) Séparateur: ';' (défaut), ',' , '	' , '|' , etc.
 *   --sheetindex <int>        (optionnel) Index de la feuille (0 par défaut).
 *   --sheetname <nom>         (optionnel) Nom de la feuille à lire (prioritaire sur index).
 *   --includeHeader <bool>    (optionnel) Inclure la première ligne (true par défaut). Si false, on saute la première ligne.
 *   --datefmt <pattern>       (optionnel) Format des dates Excel, ex: yyyy-MM-dd.
 *   --trim <bool>             (optionnel) Trim des valeurs (true par défaut).
 *
 * Exemple:
 *   java -jar excel-to-flatfile-1.0.0-shaded.jar  *       --input data.xlsx --output output.csv --sep ';' --sheetindex 0 --includeHeader true --datefmt yyyy-MM-dd --trim true
 */


public class ExcelToCsv {

    public static void main(String[] args) {
        Options options = buildOptions();
        CommandLineParser parser = new DefaultParser();
        HelpFormatter help = new HelpFormatter();
        help.setWidth(120);

        try {
            CommandLine cmd = parser.parse(options, args);

            if (!cmd.hasOption("input") || !cmd.hasOption("output")) {
                help.printHelp("excel-to-flatfile", options, true);
                System.exit(1);
            }

            String inputExcel = cmd.getOptionValue("input");
            String outputFlat = cmd.getOptionValue("output");
            String sepOpt = cmd.getOptionValue("sep", ";");
            char separator = parseSeparator(sepOpt);
            String sheetName = cmd.getOptionValue("sheetname", null);
            int sheetIndex = Integer.parseInt(cmd.getOptionValue("sheetindex", "0"));
            boolean includeHeader = Boolean.parseBoolean(cmd.getOptionValue("includeHeader", "true"));
            String dateFmt = cmd.getOptionValue("datefmt", "yyyy-MM-dd");
            boolean trim = Boolean.parseBoolean(cmd.getOptionValue("trim", "true"));

            convertExcelToFlat(inputExcel, outputFlat, separator, sheetName, sheetIndex, includeHeader, dateFmt, trim);
            System.out.println("Conversion terminée: " + outputFlat);
        } catch (ParseException e) {
            System.err.println("Erreur de paramètres: " + e.getMessage());
            help.printHelp("excel-to-flatfile", options, true);
            System.exit(2);
        } catch (Exception e) {
            System.err.println("Erreur durant la conversion: ");
            e.printStackTrace();
            System.exit(3);
        }
    }

    private static Options buildOptions() {
        Options options = new Options();
        options.addOption(Option.builder().longOpt("input").hasArg(true).desc("Chemin du fichier Excel d'entrée (XLS/XLSX)").build());
        options.addOption(Option.builder().longOpt("output").hasArg(true).desc("Chemin du fichier plat de sortie (CSV/TXT)").build());
        options.addOption(Option.builder().longOpt("sep").hasArg(true).desc("Séparateur (par ex. ';', ',', '\t', '|')").build());
        options.addOption(Option.builder().longOpt("sheetindex").hasArg(true).desc("Index de la feuille (0 par défaut)").build());
        options.addOption(Option.builder().longOpt("sheetname").hasArg(true).desc("Nom de la feuille à lire (prioritaire sur index)").build());
        options.addOption(Option.builder().longOpt("includeHeader").hasArg(true).desc("Inclure la première ligne (true par défaut)").build());
        options.addOption(Option.builder().longOpt("datefmt").hasArg(true).desc("Format des dates, ex: yyyy-MM-dd").build());
        options.addOption(Option.builder().longOpt("trim").hasArg(true).desc("Trim des valeurs (true par défaut)").build());
        return options;
    }

    /**
     * Convertit un fichier Excel vers un fichier plat.
     */

    public static void convertExcelToFlat(String inputExcel,
                                          String outputFlat,
                                          char separator,
                                          String sheetName,
                                          int sheetIndex,
                                          boolean includeHeader,
                                          String dateFmt,
                                          boolean trim) throws IOException {
        /*try (InputStream is = new FileInputStream(inputExcel);
             Workbook workbook = WorkbookFactory.create(is);
             OutputStream os = new FileOutputStream(outputFlat);
             OutputStreamWriter osw = new OutputStreamWriter(os, StandardCharsets.UTF_8);
             CSVWriter writer = new CSVWriter(osw, separator,
                     CSVWriter.DEFAULT_QUOTE_CHARACTER,
                     CSVWriter.DEFAULT_ESCAPE_CHARACTER,
                     CSVWriter.DEFAULT_LINE_END)) {*/

        try (InputStream is = new FileInputStream(C:\Users\b303ytw\OneDrive - Assicurazioni Generali S.p.A\Bureau\Excel-Plat\test_1.xlsx);
             Workbook workbook = WorkbookFactory.create(is);
             OutputStream os = new FileOutputStream(C:\Users\b303ytw\OneDrive - Assicurazioni Generali S.p.A\Bureau\Excel-Plat\flat.txt);
             OutputStreamWriter osw = new OutputStreamWriter(os, StandardCharsets.UTF_8);
             CSVWriter writer = new CSVWriter(osw, separator,
                     CSVWriter.DEFAULT_QUOTE_CHARACTER,
                     CSVWriter.DEFAULT_ESCAPE_CHARACTER,
                     CSVWriter.DEFAULT_LINE_END)) {
            Sheet sheet;
            if (sheetName != null && !sheetName.isEmpty()) {
                sheet = workbook.getSheet(sheetName);
                if (sheet == null) {
                    throw new IllegalArgumentException("Feuille non trouvée: " + sheetName);
                }
            } else {
                sheet = workbook.getSheetAt(Math.max(sheetIndex, 0));
            }

            DataFormatter formatter = new DataFormatter();
            SimpleDateFormat sdf = new SimpleDateFormat(dateFmt);

            int rowIndex = 0;
            for (Row row : sheet) {
                // Si on ne veut pas d'en-têtes, on saute la première ligne
                if (!includeHeader && rowIndex == 0) {
                    rowIndex++;
                    continue;
                }

                int lastCellNum = row.getLastCellNum();
                if (lastCellNum < 0) { // ligne vide
                    writer.writeNext(new String[0], false);
                    rowIndex++;
                    continue;
                }

                List<String> values = new ArrayList<>(lastCellNum);
                for (int c = 0; c < lastCellNum; c++) {
                    Cell cell = row.getCell(c, MissingCellPolicy.CREATE_NULL_AS_BLANK);
                    String text = formatCell(cell, formatter, sdf);
                    if (trim && text != null) {
                        text = text.trim();
                    }
                    values.add(text != null ? text : "");
                }

                writer.writeNext(values.toArray(new String[0]), false);
                rowIndex++;
            }
        }
    }

    private static String formatCell(Cell cell, DataFormatter formatter, SimpleDateFormat sdf) {
        if (cell == null) return "";
        try {
            if (cell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cell)) {
                Date date = cell.getDateCellValue();
                return sdf.format(date);
            }
            // DataFormatter gère la plupart des formats (nombres, formules évaluées, etc.)
            return formatter.formatCellValue(cell);
        } catch (Exception e) {
            // En cas d'anomalie, on tente un fallback simple
            switch (cell.getCellType()) {
                case STRING: return cell.getStringCellValue();
                case NUMERIC: return Double.toString(cell.getNumericCellValue());
                case BOOLEAN: return Boolean.toString(cell.getBooleanCellValue());
                case BLANK: return "";
                default: return formatter.formatCellValue(cell);
            }
        }
    }

    private static char parseSeparator(String sep) {
        if (sep == null || sep.isEmpty()) return ';';
        if ("\t".equals(sep) || "TAB".equalsIgnoreCase(sep)) return '	';
        return sep.charAt(0);
    }
}
