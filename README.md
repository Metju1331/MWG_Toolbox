# MWG Toolbox (Excel Add-in `.xlam`)

**MWG Toolbox** is a custom Microsoft Excel add-in featuring a dedicated ribbon tab (**MWG Toolbox**) that streamlines accounting, financial reporting, and workbook organization workflows.

---

## 📋 Features (`MWG Toolbox` Ribbon Tab)

The add-in adds a **MWG Toolbox** tab to the Excel Ribbon, organized into three groups:

### 1. NAV_BC_functions
* **VAT register_BC** (`Rejestr_BC_KSeF`) – tools supporting VAT register handling and data preparation for Microsoft Dynamics NAV / Business Central and KSeF.

### 2. MWG_Toolbox_Functions
* **Kursy walut NBP** (`Import_kursów_NBP`) – imports exchange rates directly from the National Bank of Poland (NBP).
* **Sheets list** (`GenerujSpisTresciRibbon`) – generates an organized list of worksheets in the active workbook.
* **Formatting Check Numbers** (`Red_Green`) – opens an interactive dialog box (**UserForm**) to apply conditional formatting to the active cell based on a custom numeric range (`Min` and `Max` values) with an optional **Bold** font toggle:
  * **Within range `[Min, Max]`**: applies light green font (`RGB(0, 176, 80)`), *italic*, and optional **bold**.
  * **Outside range**: applies light red font (`RGB(255, 0, 0)`), *italic*, and optional **bold**.

### 3. Toolbox Assistance
* **Functions_summary** (`Show_MWG_Toolbox`) – displays a help summary of available add-in tools.

---

## 🚀 Installation

1. Download the add-in file (`MWG_Toolbox_*.xlam`) and save it to your local Add-ins folder (e.g., `%AppData%\Microsoft\AddIns\`).
2. Open **Microsoft Excel**.
3. Go to **File** → **Options** → **Add-ins**.
4. At the bottom, next to **Manage**, select **Excel Add-ins** and click **Go...**.
5. Click **Browse...**, select the downloaded `.xlam` file, and click **OK**.
6. The **MWG Toolbox** tab will appear on the top ribbon.

---

## ⚙️ Requirements

* Microsoft Excel for Windows (Excel 2010 or newer / Microsoft 365) with VBA macros enabled.

Detailed instruction -> [MWG_Toolbox_User_Guide_EN](https://1drv.ms/b/c/fe001e48d575c458/IQBAyx3cYxU6SJ8oDr59JGkfAcsCqfD2LNtDfiBPKh3V_XM?e=yYumHw)
---
---

# MWG Toolbox (Dodatek Excel `.xlam`) — Wersja Polska

**MWG Toolbox** to dedykowany dodatek do programu Microsoft Excel z własną zakładką na wstążce (**MWG Toolbox**), automatyzujący pracę księgowo-finansową oraz porządkowanie skoroszytów.

---

## 📋 Funkcjonalności (Zakładka `MWG Toolbox`)

Dodatek dodaje na wstążce zakładkę **MWG Toolbox** podzieloną na trzy sekcje:

### 1. NAV_BC_functions
* **VAT register_BC** (`Rejestr_BC_KSeF`) – obsługa rejestru VAT oraz przygotowanie danych pod Microsoft Dynamics NAV / Business Central i KSeF.

### 2. MWG_Toolbox_Functions
* **Kursy walut NBP** (`Import_kursów_NBP`) – pobieranie kursów walut z NBP bezpośrednio do arkusza.
* **Sheets list** (`GenerujSpisTresciRibbon`) – generowanie listy arkuszy w bieżącym skoroszycie.
* **Formatting Check Numbers** (`Red_Green`) – okno dialogowe (**UserForm**) do ustawiania formatowania warunkowego aktywnej komórki na podstawie podanego przedziału (`Min`–`Max`) oraz opcji pogrubienia (**Bold**): zielona kursywa wewnątrz przedziału, czerwona kursywa poza nim.

### 3. Toolbox Assistance
* **Functions_summary** (`Show_MWG_Toolbox`) – wyświetla podsumowanie i opis dostępnych funkcji dodatku.

---

## 🚀 Instalacja

1. Pobierz plik dodatku (`MWG_Toolbox_*.xlam`) i zapisz go na dysku (np. w folderze `%AppData%\Microsoft\AddIns\`).
2. Otwórz **Microsoft Excel** i przejdź do **Plik** → **Opcje** → **Dodatki**.
3. Na dole okna przy polu **Zarządzaj** wybierz **Dodatki programu Excel** i kliknij **Przejdź...**.
4. Kliknij **Przeglądaj...**, wskaż pobrany plik `.xlam` i zatwierdź przyciskiem **OK**.

---

## ⚙️ Wymagania

* Microsoft Excel dla Windows (Excel 2010 lub nowszy / Microsoft 365) z włączoną obsługą makr VBA.

**Szczegółowa instrukcja po angielsku** -> [MWG_Toolbox_User_Guide_EN](https://1drv.ms/b/c/fe001e48d575c458/IQBAyx3cYxU6SJ8oDr59JGkfAcsCqfD2LNtDfiBPKh3V_XM?e=yYumHw)

######

License

This project is proprietary software.

Copyright (c) 2026 Mateusz Wiercigroch.
All Rights Reserved.

No permission is granted to copy, modify, distribute, or commercially use the source code without prior written consent.
