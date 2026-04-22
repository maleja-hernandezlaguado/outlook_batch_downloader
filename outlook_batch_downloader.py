import win32com.client
import os

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

def list_top_level_folders():
    root_folder = outlook.Folders
    for folder in root_folder:
        print(f"Folder: {folder.Name}")

def get_paystubs_folder(mailbox_name):
    root_folder = outlook.Folders.Item(mailbox_name) 
    for folder in root_folder.Folders:
        if folder.Name == "": #Select the folder where you want to download
            return folder
    raise Exception("Folder not found")

# Define the folder where you want to save the attachments
download_folder = ""  # Update this path

list_top_level_folders()

mailbox_name = input("Enter the mailbox name found from the list: ")

paystubs_folder = get_paystubs_folder(mailbox_name)

messages = paystubs_folder.Items

for i in range(1, messages.Count + 1):
    try:
        message = messages.Item(i) 
        for attachment in message.Attachments:
            
            attachment_filename = os.path.join(download_folder, attachment.FileName)            
            attachment.SaveAsFile(attachment_filename)
            print(f"Downloaded: {attachment_filename}")
    except Exception as e:
        print(f"Error processing message: {e}")

print("All relevant attachments have been downloaded.")
