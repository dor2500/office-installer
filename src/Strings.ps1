# Strings.ps1
# Hebrew texts, keyed by the English text they replace. tests/Gui.Tests.ps1 fails when one is missing.
# {0}, {1} stand for values such as a product name.

function Get-OfficeInstallerHebrew {
    return @{
        # Window
        'Office Installer' = 'התקנת Office'
        'Which Office do you want to install?' = 'איזה Office להתקין?'
        'Apps' = 'אפליקציות'
        'Languages' = 'שפות'
        'Options' = 'אפשרויות'
        'Configuration file' = 'קובץ הגדרות'
        'Log' = 'יומן'
        'Office version' = 'גרסת Office'

        # Apps page
        'Edition' = 'מהדורה'
        'Update channel' = 'ערוץ עדכונים'
        'Not used by this version' = 'לא רלוונטי לגרסה הזו'
        'Architecture' = 'ארכיטקטורה'
        '64-bit' = '64 ביט'
        '32-bit' = '32 ביט'
        'Choose your apps' = 'אילו אפליקציות להתקין?'
        'Core apps' = 'אפליקציות בסיס'
        'Select all' = 'בחירת הכול'
        'Clear' = 'ניקוי'
        'Add Visio' = 'הוספת Visio'
        'Add Project' = 'הוספת Project'
        'None' = 'ללא'
        'Browse' = 'עיון'
        'Search again' = 'חיפוש חוזר'
        'ISO file or setup.exe' = 'קובץ ISO או setup.exe'
        'Path to your ISO file or setup.exe' = 'נתיב לקובץ ISO או setup.exe'
        'Found your copy of {0}' = 'נמצא העותק שלך של {0}'
        'Setup will run from here. You can choose a different one.' = 'ההתקנה תרוץ מכאן. אפשר גם לבחור עותק אחר.'
        '{0} installs from your own copy' = '{0} מותקן מעותק שברשותך'
        'Microsoft no longer offers it for download. Insert the disc, or put the ISO in Downloads, then search again.' = 'מיקרוסופט כבר לא מציעה אותו להורדה. יש להכניס את הדיסק או לשים את קובץ ה-ISO בתיקיית ההורדות, ואז לחפש שוב.'
        'Choose your Office ISO or setup.exe' = 'בחירת קובץ ISO או setup.exe של Office'
        'Office disc image or setup' = 'תמונת דיסק או תוכנית התקנה של Office'

        # Languages page
        '{0} selected' = 'נבחרו: {0}'
        'Search by name or code' = 'חיפוש לפי שם או קוד'
        'Search languages' = 'חיפוש שפות'
        'Clear selection' = 'ניקוי הבחירה'
        'Office opens in' = 'Office ייפתח בשפה'
        'Office display language' = 'שפת התצוגה של Office'
        'Choose a language below' = 'יש לבחור שפה למטה'
        'No language matches that search.' = 'לא נמצאה שפה מתאימה.'

        # Options page
        'During setup' = 'במהלך ההתקנה'
        'Accept the Microsoft license terms' = 'אישור תנאי הרישיון של מיקרוסופט'
        "Setup won't stop to ask." = 'ההתקנה לא תיעצר כדי לשאול.'
        'Install silently' = 'התקנה שקטה'
        "Hides Microsoft's own progress window." = 'מסתירה את חלון ההתקדמות של מיקרוסופט.'
        'Remove older MSI versions of Office' = 'הסרת גרסאות MSI ישנות של Office'
        'Uninstalls Office 2007 to 2016 copies that came from a disc or ISO.' = 'מסירה עותקים של Office 2007 עד 2016 שהותקנו מדיסק או מ-ISO.'
        'Keep Office up to date' = 'עדכון אוטומטי של Office'
        'Office downloads updates from Microsoft in the background.' = 'Office מוריד עדכונים ממיקרוסופט ברקע.'
        'Add proofing tools' = 'הוספת כלי הגהה'
        'Spelling and grammar for every language you selected.' = 'בדיקת איות ודקדוק לכל השפות שנבחרו.'
        'Add Service Pack 2 (Office 2010)' = 'הוספת Service Pack 2 (ל-Office 2010)'
        'Add Service Pack 2 to Office 2010' = 'הוספת Service Pack 2 ל-Office 2010'
        'Downloads about 650 MB from Microsoft after Office is installed.' = 'מוריד כ-650 מגה ממיקרוסופט אחרי התקנת Office.'
        'License and source' = 'רישיון ומקור'
        'Product key (optional)' = 'מפתח מוצר (לא חובה)'
        'Product key' = 'מפתח מוצר'
        'Leave empty to sign in or activate later.' = 'אפשר להשאיר ריק ולהתחבר או להפעיל אחר כך.'
        'Folder for Office files (optional)' = 'תיקייה לקובצי Office (לא חובה)'
        'Folder for Office files' = 'תיקייה לקובצי Office'
        'Stream from Microsoft' = 'הורדה ישירה ממיקרוסופט'
        'Download only saves to this folder. Install then reads from it, so you can install offline.' = '"הורדה בלבד" שומרת לתיקייה הזו. ההתקנה קוראת ממנה, כך שאפשר להתקין בלי אינטרנט.'
        'Company name (Office 2007 and 2010)' = 'שם חברה (Office 2007 ו-2010)'
        'Company name' = 'שם חברה'
        'Choose a folder for the Office installation files' = 'בחירת תיקייה לקובצי ההתקנה של Office'

        # Configuration file and log
        'Copy' = 'העתקה'
        'Save as' = 'שמירה בשם'
        "This is the file handed to Microsoft's setup. It updates as you change your choices." = 'זה הקובץ שמועבר לתוכנית ההתקנה של מיקרוסופט. הוא מתעדכן עם כל שינוי בבחירה.'
        'XML files' = 'קובצי XML'
        'Clear log' = 'ניקוי היומן'
        'Each step of the download and installation.' = 'כל שלב בהורדה ובהתקנה.'
        'Nothing has run yet. Steps appear here when you install or download.' = 'עדיין לא הופעל דבר. השלבים יופיעו כאן בזמן התקנה או הורדה.'

        # Summary
        'Start over' = 'התחלה מחדש'
        'Light theme' = 'מצב בהיר'
        'Dark theme' = 'מצב כהה'
        'Go back to the recommended setup: Office 2024, 64-bit, core apps' = 'חזרה להגדרות המומלצות: Office 2024, 64 ביט, אפליקציות בסיס'
        'Subscription' = 'מנוי'
        'Support ended {0}' = 'התמיכה הסתיימה ב-{0}'
        'Supported to {0}' = 'נתמך עד {0}'
        'No language yet' = 'עדיין לא נבחרה שפה'
        '{0} and {1} more' = '{0} ועוד {1}'
        'With {0}' = 'בתוספת {0}'
        ' and ' = ' ו-'
        'Microsoft no longer sends security updates for {0}.' = 'מיקרוסופט כבר לא שולחת עדכוני אבטחה ל-{0}.'
        'Install {0}' = 'התקנת {0}'
        'Download only' = 'הורדה בלבד'
        'Save the installation files without installing' = 'שמירת קובצי ההתקנה בלי להתקין'
        'Installing needs administrator rights.' = 'להתקנה נדרשות הרשאות מנהל.'
        'Restart as administrator' = 'הפעלה מחדש כמנהל'

        # Activation
        'Office needs a license after it is installed.' = 'אחרי ההתקנה צריך להפעיל את Office עם רישיון.'
        'Activate with my license' = 'הפעלה עם הרישיון שלי'
        "Opens Microsoft's activation guide in your browser" = 'פותח בדפדפן את מדריך ההפעלה של מיקרוסופט'
        'Run: irm get.activated.win | iex' = 'הפעלת קיצור PowerShell: irm get.activated.win | iex'
        'Runs irm https://get.activated.win | iex in PowerShell' = 'מריץ ב-PowerShell את הפקודה irm https://get.activated.win | iex'
        'No thanks, I gave to ransomware at home' = 'תודה, אין צורך. תרמתי לכופרה בבית'

        # Problems and results
        'Choose at least one app.' = 'יש לבחור לפחות אפליקציה אחת.'
        'Choose at least one language.' = 'יש לבחור לפחות שפה אחת.'
        'The product key needs five groups of five characters.' = 'מפתח המוצר צריך להכיל חמש קבוצות של חמישה תווים.'
        'Choose your own Office disc, ISO or setup.exe.' = 'יש לבחור דיסק, ISO או setup.exe של Office שברשותך.'
        'There is no file at that path.' = 'אין קובץ בנתיב הזה.'
        'Windows did not grant administrator rights. Nothing has changed.' = 'לא התקבלו הרשאות מנהל. שום דבר לא השתנה.'
        'Configuration file copied.' = 'קובץ ההגדרות הועתק.'
        'Another program is using the clipboard. Try again.' = 'תוכנה אחרת משתמשת בלוח ההעתקה. כדאי לנסות שוב.'
        'Saved to {0}' = 'נשמר אל {0}'
        'Downloading, {0} so far. Keep this window open.' = 'מוריד כבר {0}. יש להשאיר את החלון פתוח.'
        'Installing, {0} so far. Keep this window open.' = 'מתקין כבר {0}. יש להשאיר את החלון פתוח.'
        'Downloading {0}' = 'מוריד את {0}'
        'Installing {0}' = 'מתקין את {0}'
        'Finished.' = 'הסתיים.'
        'Finished. Windows needs a restart.' = 'הסתיים. צריך להפעיל מחדש את Windows.'
        'Failed: {0}' = 'נכשל: {0}'
        'Downloaded to {0}' = 'ההורדה נשמרה אל {0}'
        '{0} is installed.' = '{0} הותקן.'
        '{0} is installed. Restart Windows to finish.' = '{0} הותקן. כדי לסיים צריך להפעיל מחדש את Windows.'
        'Setup stopped with code {0}.' = 'ההתקנה נעצרה עם קוד {0}.'
        'Setup stopped with code {0}. The log lists the steps that ran.' = 'ההתקנה נעצרה עם קוד {0}. השלבים שרצו מופיעים ביומן.'
        'This window is not running as administrator, so Windows will ask for permission during setup. Continue?' = 'החלון לא פועל כמנהל, ולכן Windows יבקש הרשאה במהלך ההתקנה. להמשיך?'
        "Microsoft's setup keeps running in the background if you close this window, but you won't see the result. Close anyway?" = 'אם החלון ייסגר, ההתקנה של מיקרוסופט תמשיך ברקע אבל התוצאה לא תוצג. לסגור בכל זאת?'

        # Messages from DeploymentEngine.ps1
        '{0} is not signed by Microsoft. Delete it and try again.' = 'הקובץ {0} לא חתום על ידי מיקרוסופט. יש למחוק אותו ולנסות שוב.'
        'Downloading the Office 2013 deployment tool from Microsoft...' = 'מוריד ממיקרוסופט את כלי ההתקנה של Office 2013...'
        'The deployment tool could not be unpacked (code {0}).' = 'לא ניתן לחלץ את כלי ההתקנה (קוד {0}).'
        "Downloading Microsoft's Office setup..." = 'מוריד את תוכנית ההתקנה של מיקרוסופט...'
        "Could not download Microsoft's setup. Check the internet connection. {0}" = 'לא ניתן להוריד את תוכנית ההתקנה של מיקרוסופט. כדאי לבדוק את החיבור לאינטרנט. {0}'
        'Could not reach Microsoft. Using the setup downloaded earlier.' = 'אין חיבור למיקרוסופט. נעשה שימוש בתוכנית ההתקנה שהורדה קודם.'
        'setup.exe was not found in {0}.' = 'הקובץ setup.exe לא נמצא ב-{0}.'
        'Setup is ready, signed by Microsoft (version {0}).' = 'תוכנית ההתקנה מוכנה וחתומה על ידי מיקרוסופט (גרסה {0}).'
        'Downloading Office 2010 Service Pack 2 from Microsoft (about 650 MB)...' = 'מוריד ממיקרוסופט את Service Pack 2 ל-Office 2010 (כ-650 מגה)...'
        'Installing Service Pack 2...' = 'מתקין את Service Pack 2...'
        'Service Pack 2 is installed.' = 'Service Pack 2 הותקן.'
        'Service Pack 2 is installed. Windows needs a restart.' = 'Service Pack 2 הותקן. צריך להפעיל מחדש את Windows.'
        'Office 2010 is installed, but Service Pack 2 stopped with code {0}.' = 'Office 2010 הותקן, אבל Service Pack 2 נעצר עם קוד {0}.'
        'Opening {0}' = 'פותח את {0}'
        'Windows could not open {0}.' = 'Windows לא הצליח לפתוח את {0}.'
        'There is no setup.exe in {0}.' = 'אין setup.exe ב-{0}.'
        'Running: {0}' = 'מריץ: {0}'
        'Office setup exited with code: {0}' = 'ההתקנה הסתיימה עם קוד {0}'
        'Saved configuration.xml to {0}' = 'קובץ ההגדרות נשמר אל {0}'
        "Microsoft's setup is downloading Office. This can take a while." = 'ההורדה של Office ממיקרוסופט התחילה. זה יכול לקחת זמן.'
        "Microsoft's setup is downloading and installing Office. This can take a while." = 'ההורדה וההתקנה של Office התחילו. זה יכול לקחת זמן.'

        # Update channels
        'Current (newest features)' = 'שוטף (התכונות החדשות ביותר)'
        'Monthly Enterprise' = 'חודשי לארגונים'
        'Semi-Annual Enterprise' = 'חצי שנתי לארגונים'
        'LTSC 2024 volume' = 'LTSC 2024 ברישוי נפח'
        'LTSC 2021 volume' = 'LTSC 2021 ברישוי נפח'
        'Office 2019 volume' = 'Office 2019 ברישוי נפח'
        'Semi-Annual (Broad)' = 'חצי שנתי (Broad)'

        # Language names
        'Match Windows OS Language' = 'לפי השפה של Windows'
        'Hebrew (Israel)' = 'עברית'
        'English (United States)' = 'אנגלית (ארצות הברית)'
        'English (United Kingdom)' = 'אנגלית (בריטניה)'
        'Arabic (Saudi Arabia)' = 'ערבית (ערב הסעודית)'
        'Russian' = 'רוסית'
        'French' = 'צרפתית'
        'German' = 'גרמנית'
        'Spanish' = 'ספרדית'
        'Italian' = 'איטלקית'
        'Portuguese (Brazil)' = 'פורטוגזית (ברזיל)'
        'Portuguese (Portugal)' = 'פורטוגזית (פורטוגל)'
        'Dutch' = 'הולנדית'
        'Polish' = 'פולנית'
        'Turkish' = 'טורקית'
        'Ukrainian' = 'אוקראינית'
        'Japanese' = 'יפנית'
        'Chinese (Simplified)' = 'סינית (מפושטת)'
        'Chinese (Traditional)' = 'סינית (מסורתית)'
        'Korean' = 'קוריאנית'
        'Hindi' = 'הינדי'
        'Swedish' = 'שוודית'
        'Danish' = 'דנית'
        'Norwegian (Bokmål)' = 'נורווגית (בוקמול)'
        'Finnish' = 'פינית'
        'Greek' = 'יוונית'
        'Czech' = 'צ׳כית'
        'Romanian' = 'רומנית'
        'Hungarian' = 'הונגרית'
        'Thai' = 'תאית'
        'Vietnamese' = 'וייטנאמית'
    }
}

function Get-OfficeInstallerDefaultLanguage {
    if ((Get-UICulture).TwoLetterISOLanguageName -eq 'he') { return 'he' }
    return 'en'
}

function ConvertTo-OfficeInstallerText {
    # Finds the template behind a finished message and rebuilds it in Hebrew. Unknown messages stay as they are.
    param([string]$Message, [hashtable]$Strings)

    if ($Strings.ContainsKey($Message)) { return $Strings[$Message] }
    $best = $null
    foreach ($key in $Strings.Keys) {
        if ($key -notmatch '^(?=.{8})[^{]*\{0\}[^{]*$') { continue }
        $pattern = '^' + ([regex]::Escape($key) -replace '\\\{0}', '(?<v>.+)') + '$'
        $match = [regex]::Match($Message, $pattern)
        # The longest template is the most specific one
        if ($match.Success -and (-not $best -or $key.Length -gt $best.Key.Length)) { $best = @{ Key = $key; Value = $match.Groups['v'].Value } }
    }
    if ($best) { return $Strings[$best.Key] -f (Format-LeftToRight $best.Value) }
    return $Message
}

function Format-LeftToRight {
    # Keeps paths and English product names in order inside a Hebrew line
    param([string]$Text)
    if (-not $Text) { return '' }
    $mark = [string][char]0x200E
    if ($Text -match '^(Office|Microsoft) \d+$') { $Text = $Text.Replace(' ', [string][char]0x00A0) } # keep "Office 2010" on one line
    return "$mark$Text$mark"
}
