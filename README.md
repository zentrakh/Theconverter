# ZenTra DocConvert

កម្មវិធីបម្លែងឯកសារដែលប្រើ Flask។ អាចដំណើរការក្នុងកុំព្យូទ័រផ្ទាល់ ឬដាក់លើ Render ដោយប្រើ Docker និង LibreOffice។

## Setup on Windows

1. Install Python 3.10 or newer and Microsoft Office (Word, Excel, PowerPoint) for Office document conversion.
2. In this folder, run `python -m pip install -r requirements.txt`.
3. Run `python app.py`, then open [http://127.0.0.1:5000](http://127.0.0.1:5000).

PDF rendering uses PyMuPDF. លើ Windows ឯកសារ Office ប្រើ Microsoft Office តាមរយៈ pywin32។ លើ Render ឯកសារ Office ប្រើ LibreOffice។ Image to PDF ប្រើ Pillow។ ប្រវត្តិរក្សាទុកក្នុង SQLite។

## Telegram sharing (optional)

Create a Telegram bot with BotFather, obtain its token, and set `TELEGRAM_BOT_TOKEN` and `TELEGRAM_CHAT_ID` in the environment before starting the app. The bot must be able to message the destination chat. The app asks for confirmation before sending selected files. Telegram credentials are never stored in this project.

## Supported conversions

- PDF to PNG/JPG at 150, 300, or 600 DPI
- Word, Excel, or PowerPoint to PDF and to images (Microsoft Office required)
- Images to PDF
- Image preview, multi-select, individual downloads, ZIP downloads, history, dark mode, and a Khmer/English interface toggle

កម្មវិធីកំណត់ទំហំ upload អតិបរមា 100 MB។ កុំបើក Flask development server ផ្ទាល់ទៅអ៊ីនធឺណិត។

## ដាក់លើ Render តាមដំណាក់កាល

### ដំណាក់កាលទី 1៖ បង្ហោះកូដទៅ GitHub

ដាក់ `Dockerfile`, `render.yaml`, `.dockerignore` និងកូដកម្មវិធីទៅក្នុង root នៃ repository រួច commit និង push ទៅ branch `main`។ កុំដាក់ token ឬ password ក្នុង GitHub។

### ដំណាក់កាលទី 2៖ បង្កើត Web Service

1. ចូល Render ហើយជ្រើស **New → Blueprint**។
2. ភ្ជាប់ repository `zentrakh/Theconverter` និង branch `main`។
3. Render អាន `render.yaml` ហើយ build តាម `Dockerfile`។ Docker image ដំឡើង LibreOffice និង Gunicorn ដើម្បីដំណើរការ Flask app។
4. ពេល Render សួរ `ACCESS_PASSWORD` សូមបង្កើត password ខ្លាំងមួយ។ កម្មវិធីប្រើ HTTP Basic Authentication ដើម្បីមិនឱ្យអ្នកមិនមាន password ប្រើ service។

### ដំណាក់កាលទី 3៖ ដាក់ដំណើរការលើ Free plan

Blueprint បច្ចុប្បន្នកំណត់ `plan: free` និងមិនភ្ជាប់ disk។ SQLite, uploads និង outputs រក្សាទុកក្នុង filesystem បណ្ដោះអាសន្នរបស់ service។ វាឥតគិតថ្លៃ ប៉ុន្តែឯកសារ និងប្រវត្តិអាចបាត់ពេល service restart, deploy ឬ spin down។ Free service អាច sleep ក្រោយ 15 នាទីគ្មាន traffic ហើយត្រូវការពេល wake មុនបង្ហាញ app ម្ដងទៀត។

### ដំណាក់កាលទី 4៖ ប្រើ app

ក្រោយ deploy ជោគជ័យ បើក URL `onrender.com` ដែល Render ផ្ដល់ឱ្យ។ Browser នឹងសួរ username និង password; បញ្ចូល username ណាមួយ និង `ACCESS_PASSWORD` ដែលបានកំណត់។

### ចំណាំអំពីឯកជនភាព

ពេលដំណើរការលើ Render ឯកសារត្រូវបានផ្ញើទៅ server ដើម្បីបម្លែង។ លើ Free plan ឯកសារអាចបាត់មុន 24 ម៉ោង ព្រោះ filesystem មិនរក្សាទុកឆ្លងកាត់ restart ឬ spin down។ កុំ upload ឯកសារសម្ងាត់ខ្លាំង។

## កំណត់ចំណាំ

- Flask app មានការការពារ password សម្រាប់ hosted mode (`APP_MODE=hosted`)។ Render Blueprint ស្នើឱ្យកំណត់ `ACCESS_PASSWORD` ពេលបង្កើត service។
- HTTP health check ប្រើ `/health`។
- Free service មាន RAM 512 MB និង allowance 750 instance-hours ក្នុងមួយ workspace ក្នុងមួយខែ។ LibreOffice អាចអស់ RAM ពេលបម្លែងឯកសារធំៗ; សាកល្បងតែឯកសារតូចៗ។
- Free service សម្រាប់សាកល្បង/hobby; វាអាច restart ហើយទិន្នន័យអាចបាត់។ Persistent disk ត្រូវការ paid compute plan។
- Telegram អាចបើកដោយកំណត់ `TELEGRAM_BOT_TOKEN` និង `TELEGRAM_CHAT_ID` ជា environment variables លើ Render។
