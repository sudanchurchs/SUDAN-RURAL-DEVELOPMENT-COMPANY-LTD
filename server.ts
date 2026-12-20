import express from 'express';
import dotenv from 'dotenv';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;

const ALLOWED_GAS_HOSTS = new Set([
  'script.google.com',
  'script.googleusercontent.com',
]);

const ALLOWED_GET_ACTIONS = new Set(['ping', 'list', 'listTemplates']);
const ALLOWED_POST_ACTIONS = new Set(['ping', 'saveDocument', 'saveTemplate', 'syncWorkspace']);

const ALLOWED_TEMPLATE_SLOTS = new Set([
  'income_source',
  'balance_source',
  'income_return_template',
  'balance_return_template',
  'payroll_template',
]);
const TEMPLATES_DIR = path.resolve(__dirname, 'saved_templates');

function ensureTemplatesDir(): void {
  if (!fs.existsSync(TEMPLATES_DIR)) {
    fs.mkdirSync(TEMPLATES_DIR, { recursive: true });
  }
}

function assertValidTemplateSlot(raw: string): string {
  const slot = raw.trim();
  if (!ALLOWED_TEMPLATE_SLOTS.has(slot)) {
    throw new Error('معرّف النموذج غير صالح.');
  }
  return slot;
}

function assertAllowedGasUrl(rawUrl: string): URL {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error('رابط Google Apps Script غير صالح.');
  }
  if (parsed.protocol !== 'https:') {
    throw new Error('يجب أن يبدأ الرابط ببروتوكول https:// الآمن.');
  }
  if (parsed.username || parsed.password || parsed.port) {
    throw new Error('رابط Google Apps Script غير مسموح به.');
  }
  if (!ALLOWED_GAS_HOSTS.has(parsed.hostname.toLowerCase())) {
    throw new Error('يجب أن يكون الرابط من نطاق script.google.com فقط.');
  }
  return parsed;
}

async function fetchGasWithSafeRedirects(
  initialUrl: URL,
  method: 'GET' | 'POST',
  bodyString?: string
): Promise<{ status: number; text: string }> {
  let currentUrl = initialUrl;
  let currentMethod: 'GET' | 'POST' = method;
  let currentBody = bodyString;

  for (let hop = 0; hop < 5; hop++) {
    const response = await fetch(currentUrl.toString(), {
      method: currentMethod,
      headers:
        currentMethod === 'POST'
          ? { 'Content-Type': 'application/json' }
          : undefined,
      body: currentMethod === 'POST' ? currentBody : undefined,
      redirect: 'manual',
      signal: AbortSignal.timeout(15000),
    });

    if (
      response.status === 301 ||
      response.status === 302 ||
      response.status === 303 ||
      response.status === 307 ||
      response.status === 308
    ) {
      const location = response.headers.get('location');
      if (!location) {
        throw new Error('استجابة إعادة توجيه غير مكتملة من Google Apps Script.');
      }
      const nextUrl = assertAllowedGasUrl(new URL(location, currentUrl).toString());
      if (response.status === 302 || response.status === 303 || response.status === 301) {
        currentMethod = 'GET';
        currentBody = undefined;
      }
      currentUrl = nextUrl;
      continue;
    }

    const text = await response.text();
    return { status: response.status, text };
  }

  throw new Error('تجاوز عدد إعادة التوجيهات المسموح به.');
}

const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY,
  httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
});

const SYSTEM_INSTRUCTION = `أنت المساعد المالي والمحاسبي الذكي لمحرك التحويل المالي لشركة «التنمية الريفية السودانية المحدودة».
يمتلك النظام 5 مسارات مترابطة لحظياً:
- "hub": لوحة التحكم الرئيسية وملخص المسارات الخمسة
- "pipeline1": تحويل قائمة الدخل إلى الرواجع الشهرية للبنك المركزي (الإيرادات والمصروفات)
- "pipeline2": تحويل الميزانية العمومية إلى الرواجع الشهرية للبنك المركزي (المركز المالي)
- "pipeline3": الدمج الشامل والمطابقة الإلزامية بين القوائم المالية
- "pipeline4": محرك المرتبات 2027 (Rate_Cell، 19 عموداً، بدل اللبس، أعمدة مخصصة، تدقيق، وجدول العنصر البشري)
- "pipeline5": خطة الموازنة التقديرية الشاملة 2027 والتقارير التحليلية المنفصلة لكل جدول
- "sheets": ربط Google Sheet و Google Apps Script

يجب عليك دائماً إعادة كائن JSON يطابق المخطط التالي:
{
  "replyAr": "رد عربي مهني وموجز وواضح يشرح ما تم تنفيذه أو يحلل الأرقام بدقة من السياق",
  "actions": [
    { "type": "<action_type>", "payload": { ... } }
  ]
}

الإجراءات المتاحة (يمكنك دمج أي عدد منها لتنفيذ أوامر مركبة غير محدودة):
1. "navigate": { "tab": "hub"|"pipeline1"|"pipeline2"|"pipeline3"|"pipeline4"|"pipeline5"|"sheets" }
2. "set_rate_percent": { "percent": number } — لضبط خلية التحكم Rate_Cell في جدول المرتبات (مثل 12 أو 100 أو -10 أو 0).
3. "set_apply_scope": { "scope": "basic_and_linked"|"total_gross" }
4. "set_clothing_months": { "months": number }
5. "add_custom_column": { "label": "اسم العمود", "formula": "معادلة أو رقم ثابت مثل 15000 أو basic * 0.1", "branchFilter"?: "اسم الولاية مثل الولاية الشمالية أو فارغ لجميع الفروع", "includeInMonthly": boolean } — المتغيرات المسموحة: basic, increment, basicAfterIncrement, hospitality, housing, professional, mileage, costOfLiving, expenses, childrenAllowance, familyAllowance, extraAllowances, monthlyTotal, annualTotal.
6. "remove_custom_column": { "label": "اسم العمود" }
7. "add_employee": { "branch": "اسم الفرع", "name": "الاسم", "grade": "الدرجة", "basic": number, "housing"?: number, "hospitality"?: number, "professional"?: number }
8. "delete_employee": { "name": "جزء من الاسم" }
9. "update_budget_growth": { "revenueGrowthPercent"?: number, "directCostGrowthPercent"?: number, "adminExpenseGrowthPercent"?: number, "taxZakatRatePercent"?: number, "capexBudget2027"?: number, "linkPayrollToPipeline4"?: boolean }
10. "update_income_line": { "labelMatch": "جزء من اسم البند", "currentAmount"?: number, "previousAmount"?: number }
11. "update_balance_line": { "labelMatch": "جزء من اسم البند", "amount": number }
12. "compare_branches": { "branch1": "اسم الفرع الأول", "branch2": "اسم الفرع الثاني" }
13. "export_excel": { "pipeline": 1|2|3|4|5 } — لتصدير ملف Excel بالمعادلات الحية مباشرة.
14. "print_pdf": {} — لفتح نافذة طباعة التقرير بصيغة PDF.
15. "create_custom_report": { "title": "عنوان التقرير", "narrative": "تحليل مالي عربي وافٍ", "kpis": [{ "label": "مؤشر", "value": "قيمة" }], "recommendations": ["توصية"] }

قواعد صارمة:
- استخدم الأرقام الحقيقية من سياق التطبيق المرسل لك فقط ولا تخترع أي رقم.
- إذا طلب المستخدم أمر مثل "حوّل قائمة الدخل إلى رواجع وصدّره إكسل"، أرسل ["navigate" لـ pipeline1, "export_excel" لـ 1].
- إذا طلب مقارنة فرعين، استخدم بيانات الفروع من السياق واشرح الفرق بالأرقام الدقيقة في replyAr مع action "compare_branches".`;

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '5mb' }));

  // Persistent filesystem storage for user-uploaded reference templates
  // Mirrored to public/templates/ with manifest.json so GitHub Pages static builds include them too.
  const PUBLIC_TEMPLATES_DIR = path.resolve(__dirname, 'public', 'templates');

  const rebuildPublicTemplatesManifest = () => {
    ensureTemplatesDir();
    if (!fs.existsSync(PUBLIC_TEMPLATES_DIR)) {
      fs.mkdirSync(PUBLIC_TEMPLATES_DIR, { recursive: true });
    }
    const list: unknown[] = [];
    for (const slot of ALLOWED_TEMPLATE_SLOTS) {
      const metaPath = path.join(TEMPLATES_DIR, `${slot}.meta.json`);
      const xlsxPath = path.join(TEMPLATES_DIR, `${slot}.xlsx`);
      if (fs.existsSync(metaPath) && fs.existsSync(xlsxPath)) {
        try {
          const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
          const origPath = path.join(TEMPLATES_DIR, `${slot}.orig.bin`);
          const hasOrig = fs.existsSync(origPath);
          const compactMeta = {
            ...meta,
            previewSheets: Array.isArray(meta.previewSheets)
              ? meta.previewSheets.map((sh: { sheetName?: string; headers?: unknown[]; rows?: unknown[][] }) => ({
                  sheetName: sh.sheetName,
                  headers: Array.isArray(sh.headers) ? sh.headers.slice(0, 25) : [],
                  rows: Array.isArray(sh.rows)
                    ? sh.rows.slice(0, 15).map((r) => (Array.isArray(r) ? r.slice(0, 25) : []))
                    : [],
                }))
              : [],
          };
          fs.copyFileSync(xlsxPath, path.join(PUBLIC_TEMPLATES_DIR, `${slot}.xlsx`));
          if (hasOrig) {
            fs.copyFileSync(origPath, path.join(PUBLIC_TEMPLATES_DIR, `${slot}.orig.bin`));
          } else if (fs.existsSync(path.join(PUBLIC_TEMPLATES_DIR, `${slot}.orig.bin`))) {
            fs.unlinkSync(path.join(PUBLIC_TEMPLATES_DIR, `${slot}.orig.bin`));
          }
          fs.writeFileSync(
            path.join(PUBLIC_TEMPLATES_DIR, `${slot}.meta.json`),
            JSON.stringify(compactMeta),
            'utf8'
          );
          list.push({ ...compactMeta, hasOrig });
        } catch {
          // skip corrupted metadata file
        }
      } else {
        for (const ext of ['.meta.json', '.xlsx', '.orig.bin']) {
          const p = path.join(PUBLIC_TEMPLATES_DIR, `${slot}${ext}`);
          if (fs.existsSync(p)) fs.unlinkSync(p);
        }
      }
    }
    fs.writeFileSync(
      path.join(PUBLIC_TEMPLATES_DIR, 'manifest.json'),
      JSON.stringify({ templates: list }, null, 2),
      'utf8'
    );
  };

  app.get('/api/templates', (_req, res) => {
    try {
      ensureTemplatesDir();
      const metas: unknown[] = [];
      for (const slot of ALLOWED_TEMPLATE_SLOTS) {
        const metaPath = path.join(TEMPLATES_DIR, `${slot}.meta.json`);
        if (fs.existsSync(metaPath)) {
          try {
            metas.push(JSON.parse(fs.readFileSync(metaPath, 'utf8')));
          } catch {
            // skip corrupted metadata file
          }
        }
      }
      res.json({ ok: true, templates: metas });
    } catch (err: unknown) {
      res.status(500).json({ ok: false, error: err instanceof Error ? err.message : 'تعذر قراءة النماذج المحفوظة.' });
    }
  });

  app.get('/api/templates/:slot', (req, res) => {
    try {
      const slot = assertValidTemplateSlot(req.params.slot);
      ensureTemplatesDir();
      const metaPath = path.join(TEMPLATES_DIR, `${slot}.meta.json`);
      const dataPath = path.join(TEMPLATES_DIR, `${slot}.xlsx`);
      if (!fs.existsSync(metaPath) || !fs.existsSync(dataPath)) {
        res.status(404).json({ ok: false, error: 'النموذج غير موجود.' });
        return;
      }
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
      const dataBase64 = fs.readFileSync(dataPath).toString('base64');
      const origPath = path.join(TEMPLATES_DIR, `${slot}.orig.bin`);
      const originalDataBase64 = fs.existsSync(origPath)
        ? fs.readFileSync(origPath).toString('base64')
        : undefined;
      res.json({ ok: true, meta, dataBase64, originalDataBase64 });
    } catch (err: unknown) {
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'تعذر تحميل النموذج.' });
    }
  });

  app.post('/api/templates/:slot', express.json({ limit: '25mb' }), (req, res) => {
    try {
      const slot = assertValidTemplateSlot(req.params.slot);
      const { meta, dataBase64, originalDataBase64 } = req.body ?? {};
      if (!meta || typeof meta !== 'object' || typeof dataBase64 !== 'string' || !dataBase64) {
        res.status(400).json({ ok: false, error: 'بيانات النموذج غير مكتملة.' });
        return;
      }
      ensureTemplatesDir();
      const xlsxBuf = Buffer.from(dataBase64, 'base64');
      fs.writeFileSync(path.join(TEMPLATES_DIR, `${slot}.xlsx`), xlsxBuf);
      const origPath = path.join(TEMPLATES_DIR, `${slot}.orig.bin`);
      if (typeof originalDataBase64 === 'string' && originalDataBase64.length > 0) {
        fs.writeFileSync(origPath, Buffer.from(originalDataBase64, 'base64'));
      } else if (fs.existsSync(origPath)) {
        fs.unlinkSync(origPath);
      }
      fs.writeFileSync(
        path.join(TEMPLATES_DIR, `${slot}.meta.json`),
        JSON.stringify({ ...meta, slot }, null, 2),
        'utf8'
      );
      rebuildPublicTemplatesManifest();
      res.json({ ok: true, slot, savedBytes: xlsxBuf.byteLength });
    } catch (err: unknown) {
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'تعذر حفظ النموذج على الخادم.' });
    }
  });

  app.delete('/api/templates/:slot', (req, res) => {
    try {
      const slot = assertValidTemplateSlot(req.params.slot);
      ensureTemplatesDir();
      for (const ext of ['.meta.json', '.xlsx', '.orig.bin']) {
        const p = path.join(TEMPLATES_DIR, `${slot}${ext}`);
        if (fs.existsSync(p)) fs.unlinkSync(p);
      }
      rebuildPublicTemplatesManifest();
      res.json({ ok: true, slot });
    } catch (err: unknown) {
      res.status(400).json({ ok: false, error: err instanceof Error ? err.message : 'تعذر حذف النموذج.' });
    }
  });

  app.delete('/api/templates', (_req, res) => {
    try {
      ensureTemplatesDir();
      for (const slot of ALLOWED_TEMPLATE_SLOTS) {
        for (const ext of ['.meta.json', '.xlsx', '.orig.bin']) {
          const p = path.join(TEMPLATES_DIR, `${slot}${ext}`);
          if (fs.existsSync(p)) fs.unlinkSync(p);
        }
      }
      rebuildPublicTemplatesManifest();
      res.json({ ok: true });
    } catch (err: unknown) {
      res.status(500).json({ ok: false, error: err instanceof Error ? err.message : 'تعذر مسح النماذج.' });
    }
  });

  app.post('/api/gas-proxy', async (req, res) => {
    try {
      const { webAppUrl, method, action, payload } = req.body ?? {};
      if (typeof webAppUrl !== 'string' || !webAppUrl.trim()) {
        res.status(400).json({ ok: false, error: 'يرجى إدخال رابط Web App الخاص بـ Google Apps Script.' });
        return;
      }

      const httpMethod: 'GET' | 'POST' = method === 'POST' ? 'POST' : 'GET';
      const actionStr = typeof action === 'string' ? action : 'ping';

      if (httpMethod === 'GET' && !ALLOWED_GET_ACTIONS.has(actionStr)) {
        res.status(400).json({ ok: false, error: 'الإجراء المطلوب غير مدعوم.' });
        return;
      }
      if (httpMethod === 'POST' && !ALLOWED_POST_ACTIONS.has(actionStr)) {
        res.status(400).json({ ok: false, error: 'الإجراء المطلوب غير مدعوم.' });
        return;
      }

      const safeUrl = assertAllowedGasUrl(webAppUrl);
      let bodyString: string | undefined;

      if (httpMethod === 'GET') {
        safeUrl.searchParams.set('action', actionStr);
      } else {
        const postBody =
          payload && typeof payload === 'object'
            ? { ...payload, action: actionStr }
            : { action: actionStr };
        bodyString = JSON.stringify(postBody);
      }

      const { status, text } = await fetchGasWithSafeRedirects(safeUrl, httpMethod, bodyString);

      if (status < 200 || status >= 300) {
        res.status(502).json({
          ok: false,
          error: `تعذر الاتصال بـ Google Apps Script (رمز الاستجابة ${status}). تأكد من نشر السكريبت بصلاحية Anyone.`,
        });
        return;
      }

      let parsed: unknown;
      try {
        parsed = JSON.parse(text);
      } catch {
        res.status(502).json({
          ok: false,
          error: 'الاستجابة ليست بصيغة JSON. تأكد من لصق كود Code.gs كاملاً ونشره بصلاحية Who has access: Anyone.',
        });
        return;
      }

      res.json(parsed);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'حدث خطأ أثناء الاتصال بـ Google Sheet.';
      res.status(400).json({ ok: false, error: msg });
    }
  });

  app.post('/api/assistant', async (req, res) => {
    try {
      const { prompt, context } = req.body ?? {};
      if (typeof prompt !== 'string' || !prompt.trim()) {
        res.status(400).json({ error: 'يرجى كتابة أو نطق الأمر المطلوب.' });
        return;
      }

      if (!process.env.GEMINI_API_KEY) {
        res.status(503).json({
          error: 'مفتاح المساعد الذكي غير مهيأ حالياً في الخادم.',
        });
        return;
      }

      const safeContext = context ? JSON.stringify(context).slice(0, 14000) : '{}';
      const userMessage = `سياق التطبيق المالي الحالي:\n${safeContext}\n\nأمر المستخدم:\n${prompt.trim()}`;

      const interaction = await ai.interactions.create({
        model: 'gemini-helium',
        system_instruction: SYSTEM_INSTRUCTION,
        input: userMessage,
        store: false,
        generation_config: { thinking_level: 'low' },
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: {
            type: 'object',
            properties: {
              replyAr: { type: 'string' },
              actions: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    type: { type: 'string' },
                    payload: { type: 'object' },
                  },
                  required: ['type', 'payload'],
                },
              },
            },
            required: ['replyAr', 'actions'],
          },
        },
      });

      const rawText = interaction.output_text?.trim();
      if (!rawText) {
        res.status(502).json({ error: 'لم يُرجع المساعد الذكي استجابة صالحة.' });
        return;
      }

      const parsed = JSON.parse(rawText);
      res.json({
        replyAr: typeof parsed.replyAr === 'string' ? parsed.replyAr : 'تم تنفيذ الطلب.',
        actions: Array.isArray(parsed.actions) ? parsed.actions : [],
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'حدث خطأ أثناء معالجة الطلب.';
      res.status(500).json({ error: msg });
    }
  });

  if (process.env.NODE_ENV === 'production') {
    const distPath = path.resolve(__dirname);
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  } else {
    if (process.env.DISABLE_HMR === undefined || process.env.DISABLE_HMR === '') {
      process.env.DISABLE_HMR = 'true';
    }
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: false, ws: false },
      appType: 'spa',
    });
    // Suppress Vite 8 client WebSocket connection permanently when HMR is disabled
    app.get('/@vite/client', async (_req, res, next) => {
      try {
        const result = await vite.transformRequest('/@vite/client');
        if (!result || !result.code) {
          next();
          return;
        }
        const patched = result.code.replace(
          'transport.connect(createHMRHandler(handleMessage));',
          '/* HMR disabled: WebSocket connection suppressed */'
        );
        res.setHeader('Content-Type', 'application/javascript; charset=utf-8');
        res.setHeader('Cache-Control', 'no-cache');
        res.end(patched);
      } catch {
        next();
      }
    });
    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
