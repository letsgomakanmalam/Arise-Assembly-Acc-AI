# 教会账目 · Arise Assembly Accounts

An accounting program for a church treasurer who has never studied accounting. The whole screen is in Chinese with big text, in an old Chinese style: rice paper, ink mountains, red seals and brush writing. It is one Python file and runs on her own laptop.

![Screenshot with made-up numbers](screenshot.png)

*The numbers in the picture are made up.*

## What it does

- **用手机拍照**: scan a QR code once, then press one button on the phone. The receipt photo goes straight to the laptop over the same Wi-Fi.
- **Reads receipts, bank transfers and e-wallet screenshots** in Chinese, English and Malay. She checks every one before it counts.
- **跟我说话**: she asks by voice in Chinese and the helper answers out loud. It can also show her on the screen which button to press (做给我看).
- **Tap instead of type**: pick what the money was for from big groups, pick the day on a calendar, and tap names and words she used before.
- **写奉献** and **每月固定开销**: offerings, salaries, rent and bills on one page. Same as last month? One tap.
- **每月报告**: makes an Excel file in the church's own layout, with one page in very big text for the pastor.
- **给牧师看**: shows one month on a big scroll that fills the screen, easy to read from far away. It can also read the month out loud.
- **复制到 U 盘**: plug in a USB drive and press one button. Everything is copied and checked.
- **图表**: she picks graphs by looking at pictures.
- **付款单**: payment vouchers ready to print.
- Half-finished work saves itself. Deleted or changed entries can be brought back from 记录.

## Free, with no API key

Reading photos, listening, speaking and the chat AI all run inside the laptop. After the first download nothing needs the internet.

| Part | Made by | Download |
|---|---|---|
| Reading photos | [RapidOCR](https://github.com/RapidAI/RapidOCR) | about 120 MB |
| Voice and listening | [sherpa-onnx](https://github.com/k2-fsa/sherpa-onnx) with Matcha and SenseVoice | about 300 MB |
| Chat AI (optional) | [llama.cpp](https://github.com/ggml-org/llama.cpp) with [Qwen3.5](https://huggingface.co/unsloth/Qwen3.5-2B-GGUF) | about 1.3 GB, or 0.6 GB on laptops with less memory |

## How to start

1. Install Python 3.10 to 3.14 (64-bit) from [python.org](https://www.python.org/downloads/).
2. Download `教会账目.py` and double-click it.
3. To get an icon on the desktop, press **设置**, then **放到桌面**.
4. The first time you read a photo, press **现在安装**. The first time you press **跟我说话**, choose what to download.

Records are kept in `Documents/教会账目`. To back up, press **设置**, then **复制到 U 盘**.

## Privacy

This public copy has **no church records in it**. Please do not upload the `教会账目` folder, the Excel files, or any copy of the program that already has records inside.

## Credits

- Brush writing: [Ma Shan Zheng](https://github.com/googlefonts/mashanzheng), Copyright 2018 The Ma Shan Zheng Project Authors. Letters and numbers in the titles: [LXGW WenKai TC](https://github.com/lxgw/LxgwWenkaiTC), Copyright 2024 The LXGW WenKai Project Authors. Both are under the [SIL Open Font License 1.1](https://openfontlicense.org). The program contains a small, thicker copy named "Arise Brush" with only the characters it needs, under the same license.
- The church logo belongs to 兴起教会 Arise Assembly.
