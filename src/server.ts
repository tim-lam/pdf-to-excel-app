import path from 'node:path';
import express, { Request, Response } from 'express';
import multer from 'multer';
import { buildWorkbookFromPdfs } from './workbook';

const app = express();
const port = Number(process.env.PORT || 3000);
const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    files: 25,
    fileSize: 25 * 1024 * 1024,
  },
});

app.use(express.static(path.join(__dirname, '..', 'public')));

app.get('/health', (_req: Request, res: Response) => {
  res.json({ ok: true });
});

app.post('/convert', upload.array('pdfs', 25), async (req: Request, res: Response) => {
  const files = (req.files as Express.Multer.File[] | undefined) ?? [];

  if (!files.length) {
    res.status(400).send('Upload at least one PDF file.');
    return;
  }

  const output = await buildWorkbookFromPdfs(
    files.map((file) => ({
      originalname: file.originalname,
      buffer: file.buffer,
    })),
  );
  const fileName = `pdf-conversion-${Date.now()}.xlsx`;

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
  res.send(output);
});

if (require.main === module) {
  app.listen(port, () => {
    console.log(`PDF to Excel app running at http://localhost:${port}`);
  });
}
