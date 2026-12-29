import type { Metadata } from 'next';
import { EditTool } from '@/components/tools/EditTool';
import { getTool } from '@/lib/tools';

const tool = getTool('edit');

export const metadata: Metadata = {
  title: tool.name,
  description: tool.description,
};

export default function EditPage() {
  return <EditTool />;
}
