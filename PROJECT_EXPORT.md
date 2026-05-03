# BloomEdu Төслийн Кодын Багц (Summary)

Энэхүү файл нь BloomEdu системийн хамгийн чухал кодууд болон тохиргоог багтаасан болно. Та эдгээр кодыг локал компьютер дээрээ хуулж аваад үргэлжлүүлэн хөгжүүлэх боломжтой.

## 1. Төслийн бүтэц (Project Structure)
- `src/App.tsx`: Үндсэн UI болон логик.
- `src/lib/gemini.ts`: Gemini AI-тай ажиллах логик (Асуулт бэлтгэх, төлөвлөгөө гаргах).
- `src/lib/firebase.ts`: Firebase (Firestore, Auth) холболт.
- `server.ts`: Express сервер (Google Drive OAuth болон статик файлууд).
- `package.json`: Төслийн хамаарлууд (Dependencies).

## 2. Локал орчинд ажиллуулах заавар
1. **Node.js** суулгасан байх шаардлагатай.
2. Төслийн фолдерт ороод дараах тушаалыг ажиллуулж сангуудыг суулгана:
   ```bash
   npm install
   ```
3. `.env` файл үүсгэж дараах түлхүүрүүдийг тохируулна:
   - `GEMINI_API_KEY`: Google AI-ийн түлхүүр.
   - `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET`: Google Cloud Console-оос авсан Drive API-ийн мэдээлэл.
4. Хөгжүүлэлтийн горимд ажиллуулах:
   ```bash
   npm run dev
   ```

## 3. Үндсэн тохиргооны файлууд

### package.json
```json
{
  "name": "bloom-edu",
  "type": "module",
  "scripts": {
    "dev": "tsx server.ts",
    "build": "vite build",
    "start": "node server.ts"
  },
  "dependencies": {
    "@google/genai": "^1.49.0",
    "express": "^4.21.2",
    "firebase": "^12.12.1",
    "vite": "^6.2.0",
    "motion": "^12.38.0",
    "recharts": "^3.8.1",
    "lucide-react": "^0.546.0"
  }
}
```

### firebase.json
```json
{
  "hosting": {
    "public": "dist",
    "rewrites": [
      {
        "source": "**",
        "destination": "/index.html"
      }
    ]
  },
  "firestore": {
    "rules": "firestore.rules"
  }
}
```

## 4. Эх кодууд (Source Code)

Та `src/App.tsx` болон бусад файлуудыг өөрийн компьютер дээрээ үүсгэж, энд байгаа кодыг хуулж тавиарай. (Жич: App.tsx маш том файл тул та шууд Download ZIP хийхийг зөвлөж байна.)
