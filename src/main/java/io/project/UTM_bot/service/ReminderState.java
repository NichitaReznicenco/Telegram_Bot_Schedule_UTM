package io.project.UTM_bot.service;

public class ReminderState {
    enum Step {
        AWAITING_TEXT,
        AWAITING_CONFIRMATION,
        AWAITING_TIME
    }

    private Step step = Step.AWAITING_TEXT;
    private String reminderText;

    public Step getStep() { return step; }
    public void setStep(Step step) { this.step = step; }
    public String getReminderText() { return reminderText; }
    public void setReminderText(String reminderText) { this.reminderText = reminderText; }
}
