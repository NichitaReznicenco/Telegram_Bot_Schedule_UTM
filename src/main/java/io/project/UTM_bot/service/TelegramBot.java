package io.project.UTM_bot.service;

import java.util.concurrent.*;

import javax.mail.Session;
import javax.mail.Transport;
import javax.mail.MessagingException;
import javax.mail.PasswordAuthentication;
import javax.mail.internet.MimeMessage;
import javax.mail.internet.InternetAddress;

import org.springframework.beans.factory.annotation.Value;
import org.telegram.telegrambots.meta.api.methods.commands.SetMyCommands;
import org.telegram.telegrambots.meta.api.methods.description.SetMyDescription;
import org.telegram.telegrambots.meta.api.methods.description.SetMyShortDescription;
import org.telegram.telegrambots.meta.api.objects.commands.*;

import com.itextpdf.text.Document;
import com.itextpdf.text.Font;
import io.project.UTM_bot.config.BotConfig;
import jakarta.mail.Authenticator;
import org.json.JSONObject;
import org.springframework.stereotype.Component;
import org.telegram.telegrambots.bots.TelegramLongPollingBot;
import org.telegram.telegrambots.meta.api.methods.commands.SetMyCommands;
import org.telegram.telegrambots.meta.api.methods.send.SendDocument;
import org.telegram.telegrambots.meta.api.methods.send.SendMessage;
import org.telegram.telegrambots.meta.api.objects.*;
import org.telegram.telegrambots.meta.api.objects.commands.BotCommand;
import org.telegram.telegrambots.meta.api.objects.commands.scope.BotCommandScopeDefault;
import org.telegram.telegrambots.meta.api.objects.replykeyboard.InlineKeyboardMarkup;
import org.telegram.telegrambots.meta.api.objects.replykeyboard.buttons.*;

import java.io.*;
import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.text.SimpleDateFormat;
import java.util.*;
import java.util.List;

import com.itextpdf.text.*;
import com.itextpdf.text.pdf.PdfWriter;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.telegram.telegrambots.meta.exceptions.TelegramApiException;


@Component
public class TelegramBot extends TelegramLongPollingBot {
    private final BotConfig config;
    private final Map<Long, UserState> userStates = new HashMap<>();
    private final ScheduledExecutorService scheduler = Executors.newScheduledThreadPool(1);
    private final Map<Long, ReminderState> reminderStates = new HashMap<>();
    private final Map<Long, List<String>> userReminders = new HashMap<>();
    private final Map<Long, String> pendingEmails = new HashMap<>();
    private final Map<Long, Boolean> verifiedUsers = new HashMap<>();
    private final Map<Long, String> pendingCodes = new HashMap<>();

    public TelegramBot(BotConfig config) {
        this.config = config;
        registerBotCommands();
        setBotDescription();
    }

    @Override
    public String getBotUsername() {
        return config.getBotName();
    }

    @Override
    public String getBotToken() {
        return config.getToken();
    }

    @Override
    public void onUpdateReceived(Update update) {
        if (update.hasMessage() && update.getMessage().hasText()) {
            Message message = update.getMessage();
            long chatId = message.getChatId();
            String text = message.getText().trim();

            if (text.equals("/cancel_auth")) {
                pendingCodes.remove(chatId);
                pendingEmails.remove(chatId);
                verifiedUsers.remove(chatId);
                sendMessage(chatId, "🔁 Авторизация отменена. Пожалуйста, введите свою корпоративную почту для авторизации:");
                return;
            }
            // Проверка авторизации
            if (!verifiedUsers.getOrDefault(chatId, false)) {
                if (pendingCodes.containsKey(chatId)) {
                    // Проверка кода
                    String expectedCode = pendingCodes.get(chatId);
                    if (text.equals(expectedCode)) {
                        verifiedUsers.put(chatId, true);
                        pendingCodes.remove(chatId);
                        sendMessage(chatId, "✅ Вы успешно прошли авторизацию.");
                        return;
                    } else {
                        sendMessage(chatId, "❌ Неверный код. Попробуйте снова или введите /cancel_auth, чтобы начать заново.");
                        return;
                    }
                }

                if (isValidUtmEmail(text)) {
                    if (!pendingCodes.containsKey(chatId)) {
                        String code = generateVerificationCode();
                        pendingCodes.put(chatId, code);
                        sendVerificationEmail(text, code);
                    }
                    sendMessage(chatId, "📩 На вашу почту отправлен код. Введите его здесь для подтверждения:");
                } else {
                    sendMessage(chatId, "📧 Пожалуйста, введите корпоративную почту.", true);
                }
                return;
            }

            if (text.equals("/start")) {
                if (verifiedUsers.getOrDefault(chatId, false)) {
                    sendMessage(chatId, "✅ Вы уже авторизованы.");
                } else {
                    sendMessage(chatId, "👋 Добро пожаловать! Пожалуйста, введите свою UTM почту для авторизации:");
                }
                return;
            }

            if (text.equals("/new_note")) {
                ReminderState rs = new ReminderState();
                reminderStates.put(chatId, rs);
                sendMessage(chatId, "✍️ Введите текст заметки:");
                return;
            }

            if (reminderStates.containsKey(chatId)) {
                ReminderState rs = reminderStates.get(chatId);
                switch (rs.getStep()) {
                    case AWAITING_TEXT -> {
                        rs.setReminderText(text);
                        rs.setStep(ReminderState.Step.AWAITING_CONFIRMATION);
                        SendMessage prompt = new SendMessage(String.valueOf(chatId), "⏳ Хотите установить время для этой заметки?");
                        InlineKeyboardMarkup markup = new InlineKeyboardMarkup();
                        markup.setKeyboard(List.of(
                                List.of(createInlineButton("✅Да", "remind_time_yes"), createInlineButton("❌Нет", "remind_time_no"))
                        ));
                        prompt.setReplyMarkup(markup);
                        executeMessage(prompt);
                    }
                    case AWAITING_TIME -> {
                        long delay = parseDurationToMillis(text);
                        if (delay <= 0) {
                            sendMessage(chatId, "❗ Неверный формат времени. Примеры: 10m, 2h");
                            return;
                        }
                        String reminder = rs.getReminderText();
                        userReminders.computeIfAbsent(chatId, k -> new ArrayList<>()).add(reminder);
                        scheduler.schedule(() -> sendMessage(chatId, "⏰ Напоминание: " + reminder), delay, TimeUnit.MILLISECONDS);
                        sendMessage(chatId, "✅ Напоминание установлено через " + text + ".");
                        reminderStates.remove(chatId);
                    }
                }
                return;
            }

            if (text.equals("/my_notes")) {
                List<String> reminders = userReminders.getOrDefault(chatId, new ArrayList<>());
                if (reminders.isEmpty()) {
                    sendMessage(chatId, "📭 У вас нет активных заметок.");
                } else {
                    StringBuilder sb = new StringBuilder("📋 Ваши заметки:\n\n");
                    for (int i = 0; i < reminders.size(); i++) {
                        sb.append(i + 1).append(". ").append(reminders.get(i)).append("\n");
                    }
                    sendMessage(chatId, sb.toString());
                }
                return;
            }

            if (text.startsWith("/delete_note")) {
                String[] parts = text.split("\\s+");
                if (parts.length != 2 || !parts[1].matches("\\d+")) {
                    sendMessage(chatId, "❗ Использование: /delete_note <номер>");
                    return;
                }

                int index = Integer.parseInt(parts[1]) - 1;
                List<String> reminders = userReminders.get(chatId);

                if (reminders == null || index < 0 || index >= reminders.size()) {
                    sendMessage(chatId, "❌ Неверный номер заметки.");
                    return;
                }

                String removed = reminders.remove(index);
                sendMessage(chatId, "🗑 Заметка удалена: " + removed);
                return;
            }

            if (text.equals("/schedule_for_the_day")) {
                UserState state = new UserState();
                state.setWeekly(false);
                userStates.put(chatId, state);
                sendMessage(chatId, "📘 Укажи, на каком ты курсе (1, 2, 3 и т.д.):");
                state.setStep(UserState.Step.AWAITING_COURSE);
                return;
            }

            if (text.equals("/weekly_schedule")) {
                UserState state = new UserState();
                state.setWeekly(true);
                userStates.put(chatId, state);
                sendMessage(chatId, "📘 Укажи, на каком ты курсе (1, 2, 3 и т.д.):");
                state.setStep(UserState.Step.AWAITING_COURSE);
                return;
            }

            UserState state = userStates.get(chatId);
            if (state != null) {
                handleUserStep(chatId, text, state);
                return;
            }

            sendMessage(chatId, "🤖 Я не бот для общения. Используйте команды меню.");
        }

        if (update.hasCallbackQuery()) {
            String callbackData = update.getCallbackQuery().getData();
            long chatId = update.getCallbackQuery().getMessage().getChatId();
            UserState state = userStates.get(chatId);

            switch (callbackData) {
                case "download_yes" -> sendFormatOptions(chatId);
                case "download_no" -> sendMessage(chatId, "🔁 Хорошо, выбери другую команду.");
                case "format_pdf" -> {
                    File file = generatePdfFromText(state.getLastWeeklySchedule(), state.getGroup(), state.getWeekParity());

                    sendFile(chatId, file);
                }
                case "format_txt" -> {
                    File file = generateTxtFromText(state.getLastWeeklySchedule(), state.getGroup(), state.getWeekParity());
                    sendFile(chatId, file);
                }
                case "format_xls" -> {
                    File file = generateExcelFromText(state.getLastWeeklySchedule(), state.getGroup(), state.getWeekParity().equals("Четная") ? "even" : "odd");
                    sendFile(chatId, file);
                }
            }

            if (callbackData.equals("remind_time_yes")) {
                ReminderState rs = reminderStates.get(chatId);
                if (rs != null) {
                    rs.setStep(ReminderState.Step.AWAITING_TIME);
                    sendMessage(chatId, "🕒 Введите время, через которое напомнить (например: 10m, 2h):");
                }
                return;
            }

            if (callbackData.equals("remind_time_no")) {
                ReminderState rs = reminderStates.get(chatId);
                if (rs != null) {
                    userReminders.computeIfAbsent(chatId, k -> new ArrayList<>()).add(rs.getReminderText());
                    sendMessage(chatId, "✅ Напоминание сохранено без времени.");
                    reminderStates.remove(chatId);
                }
                return;
            }

            if (callbackData.startsWith("course_")) {
                String course = callbackData.replace("course_", "");
                state = userStates.computeIfAbsent(chatId, k -> new UserState());
                state.setCourse(course + " курс");
                state.setStep(UserState.Step.AWAITING_GROUP);
                sendMessage(chatId, "✍️ Введите номер группы:");
            } else if (callbackData.startsWith("day_")) {
                String day = callbackData.replace("day_", "");
                if (state != null && state.getStep() == UserState.Step.AWAITING_DAY_OF_WEEK) {
                    state.setDayOfWeek(day);
                    state.setStep(UserState.Step.AWAITING_WEEK_PARITY);
                    sendWeekParityOptions(chatId);
                }
            } else if (callbackData.startsWith("week_")) {
                String parity = callbackData.replace("week_", "");
                if (state != null && state.getStep() == UserState.Step.AWAITING_WEEK_PARITY) {
                    state.setWeekParity(parity.equals("even") ? "Четная" : "Нечетная");
                    state.setStep(UserState.Step.COMPLETED);
                    if (state.isWeekly()) {
                        sendWeeklyScheduleFromJson(state, chatId);
                    } else {
                        sendScheduleFromJson(state, chatId);
                    }
                }
            }
        }
    }

    private boolean isValidUtmEmail(String email) {
        return email.matches("^[\\w.-]+@[\\w.-]+\\.utm\\.md$");
    }

    private String generateVerificationCode() {
        Random random = new Random();
        return String.format("%05d", random.nextInt(100000));
    }

    private void sendVerificationEmail(String email, String code) {
        final String fromEmail = config.getFromEmail();
        final String password = config.getPassword();

        Properties props = new Properties();
        props.put("mail.smtp.auth", "true");
        props.put("mail.smtp.starttls.enable", "true");
        props.put("mail.smtp.host", "smtp.gmail.com");
        props.put("mail.smtp.port", "587");

        Session session = Session.getInstance(props, new javax.mail.Authenticator() {
            @Override
            protected PasswordAuthentication getPasswordAuthentication() {
                return new PasswordAuthentication(fromEmail, password);
            }
        });

        try {
            javax.mail.Message message = new MimeMessage(session);
            message.setFrom(new InternetAddress(fromEmail));
            message.setRecipients(javax.mail.Message.RecipientType.TO, InternetAddress.parse(email));
            message.setSubject("Код подтверждения");
            message.setText("Ваш код подтверждения: " + code);

            Transport.send(message);
            System.out.println("📧 Код отправлен на: " + email);
        } catch (MessagingException e) {
            e.printStackTrace();
        }
    }



    private void handleReminderCommand(long chatId, String text) {
        String[] parts = text.split("\\s+", 3);
        if (parts.length < 3) {
            sendMessage(chatId, "❗ Использование: `/remind 10m Сделать лабораторную`", true);
            return;
        }

        String timePart = parts[1];
        String reminderText = parts[2];

        long delayInMillis = parseDurationToMillis(timePart);
        if (delayInMillis <= 0) {
            sendMessage(chatId, "❗ Неверный формат времени. Примеры: 10m, 1h, 2d", true);
            return;
        }

        sendMessage(chatId, "✅ Напоминание установлено через " + timePart + ".");

        scheduler.schedule(() -> {
            sendMessage(chatId, "⏰ Напоминание: " + reminderText);
        }, delayInMillis, TimeUnit.MILLISECONDS);
    }

    private long parseDurationToMillis(String input) {
        try {
            if (input.endsWith("s")) {
                return Integer.parseInt(input.replace("s", "")) * 1000L;
            } else if (input.endsWith("m")) {
                return Integer.parseInt(input.replace("m", "")) * 60_000L;
            } else if (input.endsWith("h")) {
                return Integer.parseInt(input.replace("h", "")) * 60 * 60_000L;
            } else if (input.endsWith("d")) {
                return Integer.parseInt(input.replace("d", "")) * 24 * 60 * 60_000L;
            }
        } catch (NumberFormatException ignored) {}
        return -1;
    }

    private File generatePdfFromText(String text, String group, String week) {
        try {
            String groupName = group.replaceAll("[^A-Za-z0-9]", "_");
            String weekSuffix = "Четная".equalsIgnoreCase(week) ? "even" : "odd";
            if (text.contains("Четная")) {
                weekSuffix = "even";
            } else if (text.contains("Нечетная")) {
                weekSuffix = "odd";
            }
            for (String line : text.split("\n")) {
                if (line.contains("группы")) {
                    String[] parts = line.split("группы");
                    if (parts.length > 1) {
                        groupName = parts[1].trim().replaceAll("[^A-Za-z0-9]", "_");
                        break;
                    }
                }
            }
            File file = File.createTempFile("schedule_" + groupName + "_" + weekSuffix + "_", ".pdf"); // или ".txt"

            Document doc = new Document();
            PdfWriter.getInstance(doc, new FileOutputStream(file));
            doc.open();
            Font font = FontFactory.getFont(FontFactory.HELVETICA, 12, BaseColor.BLACK);
            for (String line : text.split("\n")) {
                doc.add(new Paragraph(line, font));
            }
            doc.close();
            return file;
        } catch (Exception e) {
            e.printStackTrace(); return null;
        }
    }

    private File generateTxtFromText(String text, String group, String week) {
        try {
            String groupName = group.replaceAll("[^A-Za-z0-9]", "_");
            String weekSuffix = "Четная".equalsIgnoreCase(week) ? "even" : "odd";
            if (text.contains("Четная")) {
                weekSuffix = "even";
            } else if (text.contains("Нечетная")) {
                weekSuffix = "odd";
            }
            for (String line : text.split("\n")) {
                if (line.contains("группы")) {
                    String[] parts = line.split("группы");
                    if (parts.length > 1) {
                        groupName = parts[1].trim().replaceAll("[^A-Za-z0-9]", "_");
                        break;
                    }
                }
            }
            File file = File.createTempFile("schedule_" + groupName + "_" + weekSuffix + "_", ".txt"); // или ".txt"
            Files.write(file.toPath(), text.getBytes(StandardCharsets.UTF_8));
            return file;
        } catch (IOException e) {
            e.printStackTrace(); return null;
        }
    }

    private File generateExcelFromText(String text, String groupName, String weekSuffix) {
        try {
            groupName = groupName.replaceAll("[^A-Za-z0-9]", "_");
            for (String line : text.split("\n")) {
                if (line.contains("группы")) {
                    String[] parts = line.split("группы");
                    if (parts.length > 1) {
                        groupName = parts[1].trim().replaceAll("[^A-Za-z0-9]", "_");
                        break;
                    }
                }
            }

            weekSuffix = weekSuffix.replaceAll("[^A-Za-z0-9]", "_");
            if (text.contains("Четная")) {
                weekSuffix = "even";
            } else if (text.contains("Нечетная")) {
                weekSuffix = "odd";
            }

            File file = File.createTempFile("schedule_" + groupName + "_" + weekSuffix + "_", ".xlsx");
            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Schedule");

            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("Zilele");
            header.createCell(1).setCellValue("Orele");
            header.createCell(2).setCellValue("Informație");

            CellStyle wrapStyle = workbook.createCellStyle();
            wrapStyle.setWrapText(true);

            int rowNum = 1;
            String currentDay = null;
            String currentTime = null;
            String currentSubject = null;
            List<String> extraLines = new ArrayList<>();
            boolean dayPrinted = false;

            String[] lines = text.split("\n");
            for (int i = 0; i < lines.length; i++) {
                String line = lines[i].trim();

                if (line.startsWith("📆")) {
                    currentDay = line.replace("📆", "").replace("*", "").replace(":", "").trim();
                    dayPrinted = false;
                } else if (line.startsWith("⏰")) {
                    currentTime = line.replace("⏰", "").trim();
                } else if (line.startsWith("📚")) {
                    currentSubject = line.replace("📚", "").trim();
                    extraLines.clear();

                    // Собираем все строки после предмета, пока не встретим новую пару или день
                    for (int j = i + 1; j < lines.length; j++) {
                        String nextLine = lines[j].trim();
                        if (nextLine.startsWith("⏰") || nextLine.startsWith("📆") || nextLine.startsWith("📚") || nextLine.startsWith("---")) {
                            break;
                        }
                        extraLines.add(nextLine);
                    }

                    // Составляем строку информации
                    StringBuilder fullInfo = new StringBuilder(currentSubject);
                    for (String extra : extraLines) {
                        fullInfo.append("\n").append(extra);
                    }

                    Row row = sheet.createRow(rowNum++);
                    row.createCell(0).setCellValue(dayPrinted ? "" : currentDay);
                    row.createCell(1).setCellValue(currentTime);
                    Cell infoCell = row.createCell(2);
                    infoCell.setCellValue(fullInfo.toString().trim());
                    infoCell.setCellStyle(wrapStyle);
                    dayPrinted = true;
                }
            }

            // Автоматическая ширина столбцов
            for (int i = 0; i < 3; i++) {
                sheet.autoSizeColumn(i);
            }

            try (FileOutputStream output = new FileOutputStream(file)) {
                workbook.write(output);
            }
            workbook.close();
            return file;

        } catch (Exception e) {
            e.printStackTrace();
            return null;
        }
    }



    private void sendFile(long chatId, File file) {
        if (file == null || !file.exists()) {
            sendMessage(chatId, "❌ Не удалось создать файл.");
            return;
        }

        try {
            // Удаляем лишний числовой суффикс
            String originalName = file.getName().replaceAll("_\\d+\\.", ".");
            InputStream inputStream = new FileInputStream(file);
            InputFile inputFile = new InputFile(inputStream, originalName);

            SendDocument doc = new SendDocument();
            doc.setChatId(String.valueOf(chatId));
            doc.setDocument(inputFile);
            doc.setCaption("📎 Вот ваше расписание");

            execute(doc);
        } catch (Exception e) {
            e.printStackTrace();
            sendMessage(chatId, "❌ Ошибка при отправке файла.");
        }
    }

    private void setBotDescription() {
        String description = """
Nu stii unde ai pereche azi? Scrie-ți grupa și ți-o zic eu!🤓

Не знаешь, какая пара сегодня? Напиши свою группу — я подскажу!🤓

Forgot your schedule? Just tell me your group — I've got you!🤓
""";

        try {
            SetMyDescription setDescription = new SetMyDescription();
            setDescription.setDescription(description);
            execute(setDescription);
        } catch (TelegramApiException e) {
            e.printStackTrace();
        }

        try {
            SetMyShortDescription setShort = new SetMyShortDescription();
            setShort.setShortDescription("Расписание, напоминания и помощь студентам UTM 🎓");
            execute(setShort);
        } catch (TelegramApiException e) {
            e.printStackTrace();
        }
    }

    private void handleUserStep(long chatId, String text, UserState state) {
        switch (state.getStep()) {
            case AWAITING_COURSE:
                if (text.matches("[1-4]")) {
                    state.setCourse(text + " курс");
                    state.setStep(UserState.Step.AWAITING_GROUP);
                    sendMessage(chatId, "📚 Теперь укажи свою группу:");
                } else {
                    sendMessage(chatId, "❗ Введите корректный номер курса (1–4).");
                }
                break;

            case AWAITING_GROUP:
                state.setGroup(text.toUpperCase());
                if (state.isWeekly()) {
                    state.setStep(UserState.Step.AWAITING_WEEK_PARITY);
                    sendWeekParityOptions(chatId);
                } else {
                    state.setStep(UserState.Step.AWAITING_DAY_OF_WEEK);
                    sendDayOfWeekSelection(chatId);
                }
                break;

            case COMPLETED:
                sendMessage(chatId, "✅ Расписание уже получено. Введите /schedule_for_the_day или /weekly_schedule, чтобы начать заново.");
                break;
        }
    }

    private void sendDayOfWeekSelection(long chatId) {
        SendMessage message = new SendMessage(String.valueOf(chatId), "Выберите день недели:");
        InlineKeyboardMarkup markup = new InlineKeyboardMarkup();

        Map<String, String> days = new LinkedHashMap<>();
        days.put("Luni", "Luni");
        days.put("Martí", "Martí");
        days.put("Miercuri", "Miercuri");
        days.put("Joi", "Joi");
        days.put("Vineri", "Vineri");
        days.put("Sâmbătă", "Sâmbătă");

        List<List<InlineKeyboardButton>> rows = new ArrayList<>();
        for (Map.Entry<String, String> entry : days.entrySet()) {
            InlineKeyboardButton button = new InlineKeyboardButton();
            button.setText(entry.getValue());               // что видит пользователь
            button.setCallbackData("day_" + entry.getKey()); // что сохраняется
            rows.add(Collections.singletonList(button));
        }

        markup.setKeyboard(rows);
        message.setReplyMarkup(markup);
        executeMessage(message);
    }

    private void registerBotCommands() {
        List<BotCommand> commands = List.of(
                new BotCommand("/schedule_for_the_day", "Расписание на день"),
                new BotCommand("/weekly_schedule", "Расписание на неделю"),
                new BotCommand("/new_note", "Добавить заметку"),
                new BotCommand("/my_notes", "Посмотреть заметки"),
                new BotCommand("/delete_note", "Удалить заметку"),
                new BotCommand("/cancel_auth", "Отменить авторизацию")
        );

        try {
            execute(new SetMyCommands(commands, new BotCommandScopeDefault(), null));
        } catch (TelegramApiException e) {
            e.printStackTrace();
        }
    }
    private void sendWeekParityOptions(long chatId) {
        SendMessage message = new SendMessage(String.valueOf(chatId), "Выберите неделю:");
        InlineKeyboardMarkup markup = new InlineKeyboardMarkup();
        markup.setKeyboard(List.of(
                List.of(createInlineButton("Четная (нижнее)", "week_even"), createInlineButton("Нечетное (верхнее)", "week_odd"))
        ));
        message.setReplyMarkup(markup);
        executeMessage(message);
    }

    private void sendScheduleFromJson(UserState state, long chatId) {
        sendScheduleBlock(state, chatId, state.getDayOfWeek());
    }

    private void sendWeeklyScheduleFromJson(UserState state, long chatId) {
        StringBuilder fullSchedule = new StringBuilder();
        fullSchedule.append("📓 *Полное недельное расписание* для группы ")
                .append(state.getGroup())
                .append(":\n\n");

        List<String> days = List.of("Luni", "Martí", "Miercuri", "Joi", "Vineri", "Sâmbătă");

        String courseNumber = state.getCourse().replaceAll("\\D+", "");
        String filePath = "src/main/resources/schedule_" + courseNumber + ".json";
        String group = state.getGroup();
        String week = state.getWeekParity();
        String mappedWeek = "Четная".equalsIgnoreCase(week) ? "Even" : "Odd";

        try {
            if (!Files.exists(Paths.get(filePath))) {
                sendMessage(chatId, "Файл не найден: " + filePath);
                return;
            }

            String content = Files.readString(Paths.get(filePath));
            JSONObject json = new JSONObject(content);

            if (!json.has(group)) {
                sendMessage(chatId, "Группа не найдена в расписании.");
                return;
            }

            JSONObject groupSchedule = json.getJSONObject(group);

            for (int i = 0; i < days.size(); i++) {
                String day = days.get(i);
                fullSchedule.append("📆 *").append(day).append("*:\n");

                if (!groupSchedule.has(day)) {
                    fullSchedule.append("😌 Пусто. Можно отдыхать!\n");
                } else {
                    JSONObject daySchedule = groupSchedule.getJSONObject(day);
                    List<String> timeSlots = new ArrayList<>();
                    Iterator<String> keys = daySchedule.keys();
                    while (keys.hasNext()) timeSlots.add(keys.next());

                    timeSlots.sort(Comparator.comparing(s -> {
                        try {
                            return new SimpleDateFormat("HH.mm").parse(s.split("-")[0]);
                        } catch (Exception e) {
                            return new Date(0);
                        }
                    }));

                    boolean found = false;

                    for (String timeSlot : timeSlots) {
                        Object entryObj = daySchedule.get(timeSlot);
                        if (entryObj instanceof JSONObject jsonEntry) {
                            String value = null;
                            if (jsonEntry.has(mappedWeek) && !jsonEntry.isNull(mappedWeek)) {
                                value = jsonEntry.getString(mappedWeek);
                            } else if (jsonEntry.has("Both") && !jsonEntry.isNull("Both")) {
                                value = jsonEntry.getString("Both");
                            }

                            if (value != null && !value.isBlank()) {
                                fullSchedule.append("⏰ ").append(timeSlot).append("\n");
                                fullSchedule.append("📚 ").append(value).append("\n");
                                found = true;
                            }
                        }
                    }

                    if (!found) {
                        fullSchedule.append("Пары отсутсвуют. Можно отдыхать!😌");
                    }
                }

                if (i < days.size() - 1) {
                    fullSchedule.append("-----------------------------------------------\n");
                }
            }

            state.setLastWeeklySchedule(fullSchedule.toString().trim());
            sendMessage(chatId, state.getLastWeeklySchedule(), true);
            sendDownloadOptions(chatId);

        } catch (Exception e) {
            sendMessage(chatId, "⚠️ Ошибка при обработке расписания: " + e.getMessage());
        }
    }

    private void sendDownloadOptions(long chatId) {
        SendMessage message = new SendMessage(String.valueOf(chatId), "Хотите ли вы скачать расписание?");
        InlineKeyboardMarkup markup = new InlineKeyboardMarkup();
        markup.setKeyboard(List.of(
                List.of(createInlineButton("✅Да", "download_yes"), createInlineButton("❌Нет", "download_no"))
        ));
        message.setReplyMarkup(markup);
        executeMessage(message);
    }

    private void sendFormatOptions(long chatId) {
        SendMessage message = new SendMessage(String.valueOf(chatId), "Выберите формат для скачивания:");
        InlineKeyboardMarkup markup = new InlineKeyboardMarkup();
        markup.setKeyboard(List.of(
                List.of(
                        createInlineButton("PDF", "format_pdf"),
                        createInlineButton("TXT", "format_txt"),
                        createInlineButton("Excel", "format_xls")
                )
        ));
        message.setReplyMarkup(markup);
        executeMessage(message);
    }

    private void sendScheduleBlock(UserState state, long chatId, String day) {
        String courseNumber = state.getCourse().replaceAll("\\D+", "");
        String filePath = "src/main/resources/schedule_" + courseNumber + ".json";

        String group = state.getGroup();
        String week = state.getWeekParity();

        String mappedWeek = null;
        if ("Четная".equalsIgnoreCase(week)) mappedWeek = "Even";
        else if ("Нечетная".equalsIgnoreCase(week)) mappedWeek = "Odd";

        try {
            if (!Files.exists(Paths.get(filePath))) {
                sendMessage(chatId, "Файл не найден: " + filePath);
                return;
            }

            String content = Files.readString(Paths.get(filePath));
            JSONObject json = new JSONObject(content);

            if (!json.has(group)) {
                sendMessage(chatId, "Группа не найдена в расписании.");
                return;
            }

            JSONObject groupSchedule = json.getJSONObject(group);

            StringBuilder result = new StringBuilder("📆 *" + day + "*:\n");
            boolean found = false;

            if (groupSchedule.has(day)) {
                JSONObject daySchedule = groupSchedule.getJSONObject(day);
                List<String> timeSlots = new ArrayList<>();
                Iterator<String> keys = daySchedule.keys();
                while (keys.hasNext()) timeSlots.add(keys.next());

                timeSlots.sort(Comparator.comparing(s -> {
                    try {
                        return new SimpleDateFormat("HH.mm").parse(s.split("-")[0]);
                    } catch (Exception e) {
                        return new Date(0);
                    }
                }));

                for (String timeSlot : timeSlots) {
                    Object entryObj = daySchedule.get(timeSlot);
                    if (entryObj instanceof JSONObject jsonEntry) {
                        String value = null;
                        if (mappedWeek != null && jsonEntry.has(mappedWeek) && !jsonEntry.isNull(mappedWeek)) {
                            value = jsonEntry.getString(mappedWeek);
                        } else if (jsonEntry.has("Both") && !jsonEntry.isNull("Both")) {
                            value = jsonEntry.getString("Both");
                        }

                        if (value != null && !value.isBlank()) {
                            found = true;
                            result.append("⏰ ").append(timeSlot).append("\n");
                            result.append("📚 ").append(value).append("\n\n");
                        }
                    }
                }
            }

            if (!found) {
                result.append("😌 Пары отсутствуют. Можно отдыхать!");
            }

            sendMessage(chatId, result.toString().trim(), true);

        } catch (Exception e) {
            sendMessage(chatId, "⚠️ Ошибка при обработке расписания: " + e.getMessage());
        }
    }


    private void sendMessage(long chatId, String text, boolean markdown) {
        SendMessage message = new SendMessage(String.valueOf(chatId), text);
        if (markdown) message.setParseMode("Markdown");
        executeMessage(message);
    }

    private void sendMessage(long chatId, String text) {
        sendMessage(chatId, text, false);
    }

    private void executeMessage(SendMessage message) {
        try {
            execute(message);
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private InlineKeyboardButton createInlineButton(String text, String callbackData) {
        InlineKeyboardButton button = new InlineKeyboardButton();
        button.setText(text);
        button.setCallbackData(callbackData);
        return button;
    }

    private static class UserState {
        public String getLastWeeklySchedule() {
            return lastWeeklySchedule;
        }

        public void setLastWeeklySchedule(String lastWeeklySchedule) {
            this.lastWeeklySchedule = lastWeeklySchedule;
        }

        enum Step {
            AWAITING_COURSE,
            AWAITING_GROUP,
            AWAITING_DAY_OF_WEEK,
            AWAITING_WEEK_PARITY,
            COMPLETED
        }

        private Step step = Step.AWAITING_COURSE;
        private boolean weekly = false;
        private String course;
        private String group;
        private String dayOfWeek;
        private String weekParity;
        private String lastWeeklySchedule;

        public Step getStep() { return step; }
        public void setStep(Step step) { this.step = step; }
        public boolean isWeekly() { return weekly; }
        public void setWeekly(boolean weekly) { this.weekly = weekly; }
        public String getCourse() { return course; }
        public void setCourse(String course) { this.course = course; }
        public String getGroup() { return group; }
        public void setGroup(String group) { this.group = group; }
        public String getDayOfWeek() { return dayOfWeek; }
        public void setDayOfWeek(String dayOfWeek) { this.dayOfWeek = dayOfWeek; }
        public String getWeekParity() { return weekParity; }
        public void setWeekParity(String weekParity) { this.weekParity = weekParity; }
    }
}
