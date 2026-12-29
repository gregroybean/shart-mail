# Shart Mail

*I should have called it Send Mail. But, Shart Mail seemed more appropriate.*

Shart Mail is a Windows VBScript for sending repeatable test messages through an SMTP server using Microsoft Collaboration Data Objects (CDO). It reads a subject and content from local files, adds custom campaign headers, and logs each run. You can use it to check how a mail archive handles plain text, HTML, or an email attached to another message.

**Version 1.6** · November 3, 2021 · Written by Greg Webb

The original **Send Mail** name lives on in the source comments and log files.

## Before you run it

> [!WARNING]
> [Shart-Mail.vbs](./Shart-Mail.vbs) starts sending as soon as it runs. The default is **five messages** with no confirmation prompt. Open the script in a text editor first, replace the original mail settings, and set `SEND_COUNT` to `1` for your first test.

You'll need Windows Script Host with VBScript and `CDO.Message` available, a writable folder for the script and logs, and an SMTP relay you're authorized to use. The supplied configuration uses port 25 and does not explicitly enable authentication or TLS. Check your relay's requirements before testing.

## Send one test message

1. Save `Shart-Mail.vbs` in a working folder. Open it in a text editor.
2. Edit the existing settings below. Replace the example addresses with your approved test relay, sender, and inbox.
3. In `Main`, change `strFileNameSubject` to `"subject.txt"` and `strFileNameSource` to `"message.txt"`.
4. Review the `x-pdma-*` headers just above `objMessage.Fields.Update`. Replace their values with fictional test data or remove the header assignments if your application doesn't use them.
5. Create the two text files in the same folder as the script.

| Setting | Example for the first run |
| --- | --- |
| `SMTP_SERVER` | `"smtp.example.com"` |
| `SMTP_PORT` | `25` |
| `SEND_FROM` | `"Shart Mail Test <sender@example.com>"` |
| `SEND_TO` | `"test-inbox@example.com"` |
| `SEND_COUNT` | `1` |
| `PROGRESS_COUNT` | `1` |
| `LOG_ENABLED` | `True` |

**subject.txt** — only the first line becomes the subject.

```text
Archive test 001
```

**message.txt** — the entire file becomes the message body.

```text
This is a plain-text test from Shart Mail.
Please verify that the archive captured this message.
```

Open Command Prompt in the working folder and run the script once.

```bat
cscript //nologo Shart-Mail.vbs
```

Check the daily log and the test inbox or archive. A normal completion entry means the script finished. Verify delivery separately.

## Choose a message format

The extension of `strFileNameSource` determines how the script uses the file.

| Source file | What the recipient gets |
| --- | --- |
| `.txt` or another unrecognized extension | The file contents as plain text |
| `.htm` or `.html` | The file contents as an HTML message |
| `.eml` | A new message with the original email attached and its filename in the body |

For an EML attachment, the script adds a timestamp and sequence number to the outer message's subject, for example `Archive test 001 [03-NOV-2021 14:05:09][1]`. Plain-text and HTML messages keep the original subject.

The original filenames are `src-certified-service-subject.txt` and `src-certified-service.eml`. Supply those files yourself or change both names as shown above. The script resolves them relative to its own folder.

## Repeated sends and logging

- **`SEND_COUNT`** controls how many messages go to the configured recipient. It defaults to `5`.
- **`PROGRESS_COUNT`** controls how often the script logs progress. The default of `5` writes a progress entry after every fifth send. Use a positive integer.
- **`NEW_MSG_OBJ`** defaults to `False`, so the script reuses one CDO message. Set it to `True` for repeated EML tests to start each message with a fresh attachment list.
- **`LOG_ENABLED`** defaults to `True`. Leave it enabled while testing. The script stops on logged errors inside `LogEntry`. Disabling logging also skips that stop.

The script appends tab-separated entries to `SendMail_YYYY-MM-DD.txt` beside the script. Look for `ERROR` entries if a test fails. If no log appears, check folder permissions and `LOG_ENABLED`.

## Before publishing your copy

Remove credentials from active code and comments. Replace internal server names, addresses, and identifying values in the custom headers. Check sample emails and logs before committing them, too. Logs can contain file paths, the subject, and a preview of the message body.
