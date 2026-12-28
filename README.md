# School Management System — Android APK

This Android app wraps the supplied Google Apps Script school management web app in an Android WebView.

## 1. Deploy the web app first
1. Visit https://script.google.com/ and create a new Apps Script project.
2. Replace the default script with the contents of `Code.gs`.
3. Add an HTML file named exactly `Index` (shown as `Index.html`) and paste the contents of `Index.html`.
4. Save the project.
5. Select function `setup` and click **Run** once. Approve the requested Google permissions.
6. Open **Execution log**. Save the initial Admin ID and temporary password privately.
7. Select **Deploy → New deployment → Web app**.
8. Set **Execute as** to **Me**. Choose an access level suitable for your school and deploy.
9. Copy the URL ending in `/exec`.

## 2. Connect the Android app
Open `app/src/main/java/com/schoolmanagement/app/MainActivity.java` and replace `PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE` with the exact deployed `/exec` URL, keeping the quotation marks. Commit the change to GitHub.

## 3. Upload to GitHub
Create a repository named `SchoolManagementAPK`. Upload the *contents* of this folder to the repository root, so `.github`, `app`, `build.gradle`, and `settings.gradle` are at the top level. Use branch `main`.

## 4. Build and download
1. Open **Actions** in the GitHub repository.
2. Select **Build Android APK**.
3. Click **Run workflow** and select `main`.
4. Open the completed green run.
5. Under **Artifacts**, download `School-Management-System-APK`.
6. Extract the downloaded ZIP and install `app-debug.apk` on your Android phone.

## Notes
- App display name: **School Management System**.
- Package ID: `com.schoolmanagement.app`.
- The workflow creates a debug APK for testing, not a Play Store release APK.
- Internet and a working Apps Script `/exec` deployment are required.
- If Apps Script code changes later, deploy a new version in Apps Script. The APK normally needs rebuilding only if the URL or Android project changes.
- Keep the admin password, deployment URL, spreadsheet permissions, and any signing key private.
