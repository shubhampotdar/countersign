/** The icon of each kind of event in the activity log, in its coloured circle. */
import type { ReactElement } from 'react';
import {
  BadgeX,
  CheckCircle2,
  CircleDot,
  CircleSlash,
  FileInput,
  FilePlus2,
  Gauge,
  GitBranch,
  GitMerge,
  KeyRound,
  Lock,
  MessageSquare,
  PencilLine,
  RotateCcw,
  Scale,
  ShieldAlert,
  ShieldCheck,
  Tag,
  Upload,
  UserPlus,
  XCircle,
} from 'lucide-react';

interface EventIcon {
  node: ReactElement;
  /** colour of the icon's circle */
  tone?: 'brand' | 'ok' | 'bad' | 'merged';
}

export const ICON_SIZE = 15;

const EVENT_ICONS: Record<string, EventIcon> = {
  'file.added': { node: <FilePlus2 size={ICON_SIZE} />, tone: 'brand' },
  'draft.started': { node: <GitBranch size={ICON_SIZE} /> },
  'draft.closed': { node: <CircleSlash size={ICON_SIZE} /> },
  'cr.opened': { node: <CircleDot size={ICON_SIZE} />, tone: 'ok' },
  'cr.version_added': { node: <Upload size={ICON_SIZE} /> },
  'cr.comment': { node: <MessageSquare size={ICON_SIZE} /> },
  'cr.reply': { node: <MessageSquare size={ICON_SIZE} /> },
  'cr.approved': { node: <CheckCircle2 size={ICON_SIZE} />, tone: 'ok' },
  'cr.changes_requested': { node: <XCircle size={ICON_SIZE} />, tone: 'bad' },
  'cr.approvals_dismissed': { node: <BadgeX size={ICON_SIZE} /> },
  'cr.checks': { node: <ShieldCheck size={ICON_SIZE} /> },
  'cr.check_reported': { node: <ShieldCheck size={ICON_SIZE} /> },
  'cr.merged': { node: <GitMerge size={ICON_SIZE} />, tone: 'merged' },
  'cr.closed': { node: <CircleSlash size={ICON_SIZE} />, tone: 'bad' },
  'cr.reopened': { node: <RotateCcw size={ICON_SIZE} /> },
  'cr.thread_resolved': { node: <CheckCircle2 size={ICON_SIZE} /> },
  'cr.reviewers': { node: <UserPlus size={ICON_SIZE} /> },
  'version.tagged': { node: <Tag size={ICON_SIZE} /> },
  'version.locked': { node: <Lock size={ICON_SIZE} />, tone: 'merged' },
  'cr.merge_verified': { node: <ShieldCheck size={ICON_SIZE} />, tone: 'ok' },
  'cr.merge_check_failed': { node: <ShieldAlert size={ICON_SIZE} />, tone: 'bad' },
  'file.key_output_added': { node: <Gauge size={ICON_SIZE} /> },
  'file.key_output_removed': { node: <Gauge size={ICON_SIZE} /> },
  'file.row_key': { node: <KeyRound size={ICON_SIZE} /> },
  'workspace.rules_changed': { node: <Scale size={ICON_SIZE} /> },
  'draft.from_copy': { node: <FileInput size={ICON_SIZE} />, tone: 'brand' },
};
const DEFAULT_ICON: EventIcon = { node: <PencilLine size={ICON_SIZE} /> };

export function iconFor(type: string): EventIcon {
  return EVENT_ICONS[type] ?? DEFAULT_ICON;
}
