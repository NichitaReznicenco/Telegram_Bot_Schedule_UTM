# UTM Schedule Bot

**A Telegram bot that gives students of the Technical University of Moldova their class schedule.**

A student signs in with a university email, chooses the year, group and week, and gets the schedule for a day or for the whole week. The weekly schedule can be downloaded as a file, and the bot also keeps notes and sends reminders.

Bachelor's thesis project, Technical University of Moldova. The bot's messages are in Russian; the schedule data is in Romanian.

## Contents

- [Features](#features)
- [Commands](#commands)
- [How it works](#how-it-works)
- [Tech stack](#tech-stack)
- [Getting started](#getting-started)
- [Schedule data](#schedule-data)
- [Project structure](#project-structure)
- [Limitations](#limitations)
- [Author](#author)

## Features

- **Daily and weekly schedules** by year, group and odd or even week.
- **University sign-in.** The bot accepts only addresses on `utm.md` subdomains and confirms them with a one-time code sent by email.
- **Export** of the weekly schedule to PDF, XLSX and TXT.
- **Notes and reminders.** A note can be saved as is or with a reminder, for example in `10m`, `2h` or `1d`.
- **Inline buttons** for choosing the day, week and file format.

## Commands

| Command | What it does |
|---|---|
| `/start` | Start the bot and sign in |
| `/schedule_for_the_day` | Show the schedule for one day |
| `/weekly_schedule` | Show the schedule for a week and offer a download |
| `/new_note` | Add a note, with or without a reminder |
| `/my_notes` | List saved notes |
| `/delete_note <number>` | Delete a note by its number in the list |
| `/cancel_auth` | Sign out or restart the sign-in |

## How it works

```mermaid
flowchart LR
    U["Student"] <-->|"messages, buttons"| T["Telegram"]
    T <-->|"long polling"| B["TelegramBot<br/>Spring Boot"]
    B -->|"one-time code"| E["Gmail SMTP"]
    J[("Schedule JSON<br/>one file per year")] --> B
    B -->|"PDF, XLSX, TXT"| T
```

1. The student enters a university email and confirms it with a five-digit code.
2. The bot asks for the year (1–4) and group, then for the week type. A daily request also asks for the day.
3. The bot reads the schedule file for that year and picks the classes for the chosen week, along with those held every week.

Each chat moves through its own sequence of steps, so different students can use the bot at the same time.

## Tech stack

| Area | Technologies |
|---|---|
| Language and framework | Java 21, Spring Boot 3.5 |
| Telegram | TelegramBots 6.9.7.1, long polling |
| Email | JavaMail, Gmail SMTP |
| Export | iText 5 (PDF), Apache POI (XLSX) |
| Build | Maven, Maven Wrapper |

## Getting started

### Requirements

- JDK 21 or newer
- A bot token from [@BotFather](https://t.me/BotFather)
- A Gmail account with an [app password](https://support.google.com/accounts/answer/185833)

### 1. Clone the repository

```bash
git clone https://github.com/NichitaReznicenco/Telegram_Bot_Schedule_UTM.git
cd Telegram_Bot_Schedule_UTM
```

### 2. Configure the bot

Create `src/main/resources/application.properties`:

```properties
spring.application.name=UTM_bot
bot.name=${BOT_NAME}
bot.token=${BOT_TOKEN}
```

Then set the environment variables:

| Variable | Value |
|---|---|
| `BOT_NAME` | Bot username from BotFather |
| `BOT_TOKEN` | Bot token from BotFather |
| `EMAIL_USERNAME` | Gmail address that sends the codes |
| `EMAIL_PASSWORD` | App password of that Gmail account |

`application.properties` is listed in `.gitignore`. Never commit tokens or passwords.

### 3. Run the bot

Linux and macOS:

```bash
sh mvnw spring-boot:run
```

Windows:

```powershell
.\mvnw.cmd spring-boot:run
```

Run the bot from the project root, because it reads the schedule files by a relative path.

## Schedule data

Schedules are stored in `src/main/resources/schedule_<year>.json`: 96 groups in total. Year 4 currently covers only the FAF groups.

```json
{
  "MN-231": {
    "Luni": {
      "8.00-9.30": null,
      "11.30-13.00": {
        "Odd": "lab. ME Lupan Cr. 422",
        "Even": "lab. CI Litra D. 406",
        "Both": null
      }
    }
  }
}
```

- The first level is the group, the second is the day in Romanian, the third is the time slot.
- `Odd` and `Even` are classes held in odd or even weeks, `Both` is a class held every week.
- `null` means there is no class.

The JSON was prepared from images of the official schedule with a separate Python pipeline: OpenCV finds the table cells, EasyOCR and the OpenAI API read the text, and the cell geometry shows whether a class belongs to an odd or even week. The pipeline is not included in this repository.

## Project structure

```text
src/main/java/io/project/UTM_bot/
├── UtmBotApplication.java      Application entry point
├── config/
│   ├── BotConfig.java          Bot and email settings
│   └── BotInitializer.java     Bot registration in Telegram
└── service/
    ├── TelegramBot.java        Commands, sign-in, schedules, export, notes
    └── ReminderState.java      Steps for creating a note
src/main/resources/
└── schedule_1.json … schedule_4.json
```

## Limitations

- Sign-ins, notes and reminders are kept in memory and are lost when the bot restarts.
- Deleting a note does not cancel a reminder that is already scheduled.
- PDF export uses a standard Helvetica font, so Cyrillic text and emoji are missing from the file. XLSX and TXT are not affected.
- The schedule is a snapshot and has to be updated by replacing the JSON files.

## Author

[Nichita Reznicenco](https://github.com/NichitaReznicenco)
