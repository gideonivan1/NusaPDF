import type { Metadata } from 'next';
import { OcrTool } from '@/components/tools/OcrTool';
import { getTool } from '@/lib/tools';

const tool = getTool('ocr-pdf');

export const metadata: Metadata = {
  title: tool.name,
  description: tool.description,
};

export default function OcrPage() {
  return <OcrTool />;
}
