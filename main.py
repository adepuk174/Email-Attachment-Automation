import os
import win32com . client
from plyer import notification

save_path = r"C:\Saved Folder"
file_name = "test_file.pdf"
file_path = os . path . join(save_path , file_name)

def save_file():
    outlook = win32com . client . Dispatch("Outlook.Application") . GetNamespace("MAPI")
    inbox = outlook . GetDefaultFolder(6)

    messages = inbox . Items
    messages . Sort("[ReceivedTime]" , True)

    for message in list(messages)[:20]:
        if message . UnRead and "Specific Subject" in message . Subject:
            for attachment in message . Attachments:
                if attachment . Filename == file_name:
                    attachment . SaveAsFile(file_path)
                    message . UnRead = False

                    notification . notify(
                        title = "Successfully Saved File",
                        message = f"{file_name} has been successfully downloaded to C: Drive.",
                        app_name = "Daily Automator",
                        timeout = 5
                    )
                else:
                    notification . notify(
                        title = "File Not Found",
                        message = f"{file_name} not been sent to the mail yet.",
                        app_name = "Daily Automator",
                        timeout = 5
                    )
                    return

if __name__ == "__main__":
    if not os . path . exists(file_path):
        save_file()
    else:
        print("Inbox Does Not Have The File")
