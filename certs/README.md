Root certificates added to the Docker image.

Leave this folder empty unless an antivirus on this computer checks HTTPS traffic (for example Avast's
"Web Shield"). Then the build cannot download the packages and the app cannot reach Google Drive or the IremboPay
checkout. Export the antivirus root certificate (Base-64, .crt) into this folder and build again.

The .crt files stay on this computer: they are in .gitignore.
