import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.SQLException;
import java.sql.Statement;
import java.sql.ResultSet;
import java.sql.PreparedStatement;
import java.util.Scanner;
import java.util.ArrayList;
import java.util.Random;
import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

// Базовый класс Listik
class Listik {
    protected ArrayList<Integer> randomList = new ArrayList<>();
    protected ArrayList<String> inputList = new ArrayList<>();

    // Метод для генерации 1000 случайных чисел
    public void random() {
        Random rand = new Random();
        for (int i = 0; i < 1000; i++) {
            randomList.add(rand.nextInt(10000));
        }
        System.out.println("Сгенерирован список из 1000 случайных чисел");
    }

    // Метод для ввода 10 строк с клавиатуры
    public void input() {
        Scanner scan = new Scanner(System.in);
        System.out.println("Введите 10 строк:");

        for (int i = 0; i < 10; i++) {
            System.out.print("Строка " + (i + 1) + ": ");
            inputList.add(scan.nextLine());
        }
        System.out.println("Введено 10 строк");
    }

    public ArrayList<Integer> getRandomList() {
        return randomList;
    }

    public ArrayList<String> getInputList() {
        return inputList;
    }
}

// Класс для работы со случайными числами
class RandomListHandler extends Listik {
    public void displayRandomList() {
        System.out.println("\nСписок случайных чисел (первые 20):");
        int count = 0;
        for (int num : randomList) {
            System.out.print(num + " ");
            count++;
            if (count % 10 == 0) System.out.println();
            if (count >= 20) break;
        }
        System.out.println("... всего " + randomList.size() + " элементов");
    }
}

// Класс для работы со строками
class StringListHandler extends Listik {
    public void displayInputList() {
        System.out.println("\nСписок введенных строк:");
        for (int i = 0; i < inputList.size(); i++) {
            System.out.println((i + 1) + ". " + inputList.get(i));
        }
    }
}

public class Main {
    protected static Scanner scan = new Scanner(System.in);
    protected static String mysqlURL = "jdbc:mysql://localhost:3306/laba4_2";
    protected static Connection conn;

    static {
        try {
            conn = DriverManager.getConnection(mysqlURL, "root", "Lenovo5");
            System.out.println("Подключение к базе данных успешно!");
        } catch (SQLException e) {
            System.out.println("Ошибка подключения: " + e.getMessage());
            System.exit(1);
        }
    }

    public static void main(String[] args) {
        int choice = 0;

        while (choice != 6) {
            System.out.println("\n===== МЕНЮ =====");
            System.out.println("1. Вывести все таблицы из БД");
            System.out.println("2. Создать таблицу в БД");
            System.out.println("3. Ввести списки и сохранить в БД");
            System.out.println("4. Удалить элемент по ID");
            System.out.println("5. Сохранить результаты в Excel");
            System.out.println("6. Выход");
            System.out.print("Выберите пункт меню: ");

            choice = scan.nextInt();
            scan.nextLine();

            if (choice == 1) {
                showAllTables();
            } else if (choice == 2) {
                createTable();
            } else if (choice == 3) {
                inputLists();
            } else if (choice == 4) {
                deleteElement();
            } else if (choice == 5) {
                saveToExcel();
            } else if (choice == 6) {
                System.out.println("Программа завершена!");
            } else {
                System.out.println("Неверный пункт меню!");
            }
        }

        try {
            if (conn != null) conn.close();
        } catch (SQLException e) {
            System.out.println("Ошибка закрытия соединения");
        }
    }

    // Пункт 1: Показать все таблицы
    public static void showAllTables() {
        try {
            Statement stmt = conn.createStatement();
            ResultSet rs = stmt.executeQuery("SHOW TABLES");

            System.out.println("\nТаблицы в базе данных:");
            while (rs.next()) {
                System.out.println("- " + rs.getString(1));
            }
            stmt.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    // Пункт 2: Создать таблицу
    public static void createTable() {
        System.out.print("Введите имя таблицы: ");
        String tableName = scan.next();

        try {
            Statement stmt = conn.createStatement();
            String sql = "CREATE TABLE IF NOT EXISTS " + tableName +
                    " (id INT AUTO_INCREMENT PRIMARY KEY, name VARCHAR(50))";
            stmt.executeUpdate(sql);
            System.out.println("Таблица создана!");
            stmt.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    // Пункт 3: Ввод списков
    public static void inputLists() {
        Listik listik = new Listik();

        // Генерируем случайные числа
        listik.random();
        RandomListHandler randomHandler = new RandomListHandler();
        randomHandler.randomList = listik.getRandomList();
        randomHandler.displayRandomList();

        // Сохраняем случайные числа в БД
        try {
            String sql = "INSERT INTO list_data (list_type, element_value, description) VALUES (?, ?, ?)";
            PreparedStatement pstmt = conn.prepareStatement(sql);

            for (int num : listik.getRandomList()) {
                pstmt.setString(1, "random");
                pstmt.setString(2, String.valueOf(num));
                pstmt.setString(3, "Случайное число");
                pstmt.addBatch();
            }
            pstmt.executeBatch();
            pstmt.close();
            System.out.println("Случайные числа сохранены в базу!");
        } catch (SQLException e) {
            System.out.println("Ошибка сохранения: " + e.getMessage());
        }

        // Вводим строки
        System.out.println();
        listik.input();
        StringListHandler stringHandler = new StringListHandler();
        stringHandler.inputList = listik.getInputList();
        stringHandler.displayInputList();

        // Сохраняем строки в БД
        try {
            String sql = "INSERT INTO list_data (list_type, element_value, description) VALUES (?, ?, ?)";
            PreparedStatement pstmt = conn.prepareStatement(sql);

            for (String str : listik.getInputList()) {
                pstmt.setString(1, "string");
                pstmt.setString(2, str);
                pstmt.setString(3, "Введенная строка");
                pstmt.addBatch();
            }
            pstmt.executeBatch();
            pstmt.close();
            System.out.println("Строки сохранены в базу!");
        } catch (SQLException e) {
            System.out.println("Ошибка сохранения: " + e.getMessage());
        }
    }

    // Пункт 4: Удаление элемента по ID
    public static void deleteElement() {
        System.out.print("Введите ID элемента для удаления: ");
        int id = scan.nextInt();

        try {
            String sql = "DELETE FROM list_data WHERE id = ?";
            PreparedStatement pstmt = conn.prepareStatement(sql);
            pstmt.setInt(1, id);
            int rows = pstmt.executeUpdate();

            if (rows > 0) {
                System.out.println("Элемент с ID " + id + " удален!");
            } else {
                System.out.println("Элемент с ID " + id + " не найден!");
            }

            pstmt.close();
        } catch (SQLException e) {
            System.out.println("Ошибка: " + e.getMessage());
        }
    }

    // Пункт 5: Сохранение в Excel (XLSX)
    public static void saveToExcel() {
        String filename = "lists_results.xlsx";

        try {
            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Lists");

            // Заголовки
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("Тип списка");
            header.createCell(2).setCellValue("Значение");
            header.createCell(3).setCellValue("Описание");

            // Данные из БД
            Statement stmt = conn.createStatement();
            ResultSet rs = stmt.executeQuery("SELECT * FROM list_data ORDER BY id");

            int rowNum = 1;
            int count = 0;
            while (rs.next()) {
                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(rs.getInt("id"));
                row.createCell(1).setCellValue(rs.getString("list_type"));
                row.createCell(2).setCellValue(rs.getString("element_value"));
                row.createCell(3).setCellValue(rs.getString("description"));
                count++;
            }

            // Автоширина колонок
            sheet.autoSizeColumn(0);
            sheet.autoSizeColumn(1);
            sheet.autoSizeColumn(2);
            sheet.autoSizeColumn(3);

            // Сохранение файла
            FileOutputStream out = new FileOutputStream(filename);
            workbook.write(out);
            out.close();
            workbook.close();

            System.out.println("\nДанные сохранены в файл: " + filename);
            System.out.println("Всего записей: " + count);

            // Вывод на экран
            System.out.println("\n===== ВСЕ ДАННЫЕ ИЗ БАЗЫ =====");
            Statement stmt2 = conn.createStatement();
            ResultSet rs2 = stmt2.executeQuery("SELECT * FROM list_data ORDER BY id");

            int displayed = 0;
            while (rs2.next() && displayed < 20) {
                System.out.println("[" + rs2.getInt("id") + "] " +
                        rs2.getString("list_type") + ": " +
                        rs2.getString("element_value"));
                displayed++;
            }

            rs.close();
            rs2.close();
            stmt.close();
            stmt2.close();

        } catch (SQLException e) {
            System.out.println("Ошибка БД: " + e.getMessage());
        } catch (IOException e) {
            System.out.println("Ошибка файла: " + e.getMessage());
        }
    }
}