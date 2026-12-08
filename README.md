# SecureCRT Scripts

Scripts I use in SecureCRT for loading school labs on Cisco devices via SecureCRT.

## Scripts

### LoadLabs@Reload

Run this script after reloading a device, when it shows the "Would you like to enter the initial configuration dialog? [yes/no]:" prompt. It skips the setup dialog, enters privileged EXEC mode, and loads a lab into the running configuration. It will ask you which lab to load (e.g. `3a`). If the device has more than one file for that lab, include the device name too (e.g. `3a-R1`).

### LoadLabs@UserEXEC

This does the same thing as "load labs after reload", but you run it from user EXEC mode (e.g. `Switch>`) instead of the setup dialog.

### RenameTab

Run this script at a Cisco or Linux prompt to rename the SecureCRT tab to the device's hostname. This is a VBScript version of the python script [RenameTab.py](https://github.com/prof-lowe/SecureCRT)

## Usage

Download a script by opening it and clicking **Download raw file**. If your browser warns about the `.vbs` file, choose **Keep**.

To add a script as a button, open the **View** menu and turn on **Button Bar**. Right-click the button bar and choose **New Button...**, set **Function** to **Run Script**, select the `.vbs` file, give the button a label, then click **OK**. You can also run a script without a button from **Script** > **Run...**.
