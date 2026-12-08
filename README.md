# TimeTrack Entry Helper

TimeTrack Entry Helper is a Windows app that helps you remember your day when you fill out a TimeTrack entry. With **Follow TimeTrack date** turned on, the helper automatically shows the day you select in the TimeTrack application. When you change dates in TimeTrack, the helper updates to show that day's projects and screens from Visual Studio and Visual Studio Code, alongside meetings and events scheduled in Outlook. Use these reminders to decide what to enter; the helper does not calculate or submit your hours.

## Getting started

Double-click `Start TimeTrack Entry Helper.cmd`. Leave **Follow TimeTrack date** checked to review the day shown in TimeTrack, or uncheck it to choose another date.

## Reading your daily activity

- **You worked on** shows the projects and screens you visited in Visual Studio or Visual Studio Code. After a gap of **three hours or more** in a project's activity, a screen not yet listed for that project that day starts a new row.
- **Meetings/Events scheduled** shows the subject and scheduled time from your classic Outlook calendar. Use it to recall the meetings you attended.
- **Quick Notes** shows reminders you add yourself. For example, after helping a teammate troubleshoot an issue, select that day and click **Quick Note**. The note stays with that date, even after you close the app. Notes are kept for today and the previous 30 days.

## Future scope

Future versions could use the full commit history of GitHub repositories you have permission to access to show what changed and which Azure DevOps tasks or change requests those changes relate to.

The helper could also use those details to prepare and automatically save draft entries in TimeTrack. You would still review the description and confirm the hours before submitting, since commits alone do not show how long the work took.
