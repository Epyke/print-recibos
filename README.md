# Print Recibos

A small Windows app that prints payslips (*recibos de vencimento*) the right way: one receipt per A4 sheet, one-sided, in black & white, with the number of copies you choose for each person.

Payroll software often exports each payslip as a landscape page with two identical receipts side by side, **ORIGINAL** and **DUPLICADO**. This app crops one of them, centres it on a portrait A4 page, and sends it to the printer.

*[Português abaixo](#português)*

## Features

- **Crop to one receipt:** keep the left (ORIGINAL) or right (DUPLICADO) half of each page. The receipt is detected and centred on the A4 sheet with even margins.
- **Print A4, one-sided, black & white,** whatever the printer's default settings are.
- **Any installed printer,** each with its own remembered default number of copies.
- **Exceptions by name:** for example, if "Geraldo" appears on a receipt, print just 1 copy of that one. Pick names from a list of the employees found in the PDF, or type any name. Matching ignores upper/lower case and accents.
- **Preview** of every receipt with the number of copies and the total sheets before printing.
- **Save cropped PDF** to check the result on screen without using paper.
- **English and Português (Portugal)** interface.
- **Correct fonts:** many payroll PDFs don't include their fonts (e.g. Tahoma). The app uses the copies installed in Windows, so letters and the € sign print as they should.
- Settings are saved automatically in `print_recibos_config.json`, next to the program.

## Download

Get **`print_recibos.exe`** from the [Releases](../../releases) page and double-click it. You don't need to install Python or anything else.

> Windows may show **"Windows protected your PC"** the first time, because the program is not signed. Click **More info → Run anyway**.

Requires Windows 10 or 11.

## How to use

1. Click **Browse…** and open the payslips PDF.
2. Choose **Left (ORIGINAL)** or **Right (DUPLICADO)**.
3. Pick a **printer** and set its **default copies**.
4. (Optional) Add **exceptions**: choose a name, set its copies, then click **Add / update**.
5. Check the table at the bottom, then click **Print**.

Tip: on printers whose driver ignores the standard black & white setting (some Konica Minolta Universal drivers), click **Preferences…** once and set the colour mode to Black/Grayscale. The app always sends grayscale pages anyway.

## Run from source

Requires Python 3.10 or newer (3.13 recommended).

```bat
pip install -r requirements.txt
pythonw print_recibos.pyw
```

## Build the .exe

```bat
build.bat
```

The result is `release\print_recibos.exe`. Upload it as an asset of a new GitHub Release.

## Privacy

Everything runs locally; nothing is sent anywhere. `.gitignore` excludes `*.pdf` and the settings file, so payslips and employee names never end up in the repository.

---

## Português

Uma pequena aplicação para Windows que imprime recibos de vencimento: um recibo por folha A4, só frente, a preto e branco, com o número de cópias que escolher para cada pessoa.

Muitos programas de salários exportam cada recibo numa página horizontal com o **ORIGINAL** e o **DUPLICADO** lado a lado. A aplicação recorta um deles, centra-o numa folha A4 vertical e envia-o para a impressora.

**Como usar**

1. Descarregue o `print_recibos.exe` na página [Releases](../../releases) e abra-o (não é preciso instalar o Python). Se o Windows mostrar "O Windows protegeu o seu PC", clique em **Mais informações → Executar mesmo assim**.
2. Escolha o idioma no canto superior direito.
3. Clique em **Procurar…** e abra o PDF dos recibos.
4. Escolha **Esquerda (ORIGINAL)** ou **Direita (DUPLICADO)**.
5. Escolha a **impressora** e as **cópias por defeito**.
6. (Opcional) Adicione **exceções**: escolha um nome da lista (por exemplo, "Geraldo" → 1 cópia) e clique em **Adicionar / atualizar**.
7. Confirme a tabela e clique em **Imprimir**.

Use **Guardar PDF recortado…** para ver o resultado no ecrã sem gastar papel. As definições ficam guardadas automaticamente.

Tudo é processado no seu computador; nenhum dado é enviado para lado nenhum.
