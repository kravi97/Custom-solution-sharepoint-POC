import * as React from 'react';
import {
  DefaultButton,
  DetailsList,
  DetailsListLayoutMode,
  IButtonStyles,
  IColumn,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  SelectionMode,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './InviteClient.module.scss';
import type { IInviteClientProps } from './IInviteClientProps';
import type { IInviteRow } from '../services/InviteClientService';

const EMAIL_PATTERN = /^[^\s@<>()[\]\\,;:"]+@[^\s@<>()[\]\\,;:"]+\.[^\s@<>()[\]\\,;:"]+$/;
const REFRESH_MS = 30000;

const primaryButtonStyles: IButtonStyles = {
  root: { backgroundColor: '#0f766e', borderColor: '#0f766e', color: '#ffffff', borderRadius: 10, height: 40 },
  rootHovered: { backgroundColor: '#0d9488', borderColor: '#0d9488', color: '#ffffff' },
  rootPressed: { backgroundColor: '#115e59', borderColor: '#115e59', color: '#ffffff' },
  rootDisabled: { backgroundColor: '#99f6e4', borderColor: '#99f6e4', color: '#ffffff' }
};

const secondaryButtonStyles: IButtonStyles = {
  root: { borderRadius: 10, height: 40 }
};

const resendButtonStyles: IButtonStyles = {
  root: {
    borderRadius: 8,
    height: 28,
    minWidth: 72,
    padding: '0 10px',
    fontSize: 12,
    borderColor: '#0f766e',
    color: '#0f766e'
  },
  rootHovered: { backgroundColor: '#ccfbf1', borderColor: '#0d9488', color: '#0f766e' },
  rootPressed: { backgroundColor: '#99f6e4', borderColor: '#115e59', color: '#115e59' },
  rootDisabled: { borderColor: '#99f6e4', color: '#5eead4' }
};

interface IFeedback {
  type: MessageBarType;
  text: string;
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** e.g. Dec/11/2026 */
function formatDate(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '';
  const dd = String(d.getDate()).padStart(2, '0');
  return `${MONTHS[d.getMonth()]}/${dd}/${d.getFullYear()}`;
}

const InviteClient: React.FC<IInviteClientProps> = ({ service, naming, pageUrl, isEditMode }) => {
  const [canInvite, setCanInvite] = React.useState<boolean | undefined>(undefined);
  const [name, setName] = React.useState('');
  const [email, setEmail] = React.useState('');
  const [touched, setTouched] = React.useState(false);
  const [submitting, setSubmitting] = React.useState(false);
  const [resendingId, setResendingId] = React.useState<string | undefined>(undefined);
  const [feedback, setFeedback] = React.useState<IFeedback | undefined>(undefined);
  const [rows, setRows] = React.useState<IInviteRow[]>([]);
  const [loadingRows, setLoadingRows] = React.useState(false);
  const busy = submitting || !!resendingId;

  const mounted = React.useRef(true);
  React.useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);

  // Permission check: site admins and Owners group only.
  React.useEffect(() => {
    service
      .canInvite()
      .then((ok) => mounted.current && setCanInvite(ok))
      .catch(() => mounted.current && setCanInvite(false));
  }, [service]);

  const loadRows = React.useCallback(
    async (showSpinner: boolean): Promise<void> => {
      if (!naming || !service.isConfigured) return;
      if (showSpinner) setLoadingRows(true);
      try {
        const data = await service.list(naming.siteUrl);
        if (mounted.current) setRows(data);
      } catch (e) {
        if (mounted.current && showSpinner) {
          setFeedback({ type: MessageBarType.error, text: (e as Error).message });
        }
      } finally {
        if (mounted.current && showSpinner) setLoadingRows(false);
      }
    },
    [service, naming]
  );

  React.useEffect(() => {
    if (canInvite) loadRows(true).catch(() => undefined);
  }, [canInvite, loadRows]);

  // Keep statuses fresh while something is still waiting for acceptance.
  const hasPending = rows.some((r) => r.status === 'Pending');
  React.useEffect(() => {
    if (!canInvite || !hasPending) return undefined;
    const timer = window.setInterval(() => {
      loadRows(false).catch(() => undefined);
    }, REFRESH_MS);
    return () => window.clearInterval(timer);
  }, [canInvite, hasPending, loadRows]);

  const nameError = touched && !name.trim() ? 'Name is required.' : undefined;
  const emailError = touched && !EMAIL_PATTERN.test(email.trim()) ? 'Enter a valid email address.' : undefined;

  const onSubmit = async (): Promise<void> => {
    setTouched(true);
    setFeedback(undefined);
    if (!naming) return;
    if (!name.trim() || !EMAIL_PATTERN.test(email.trim())) return;

    setSubmitting(true);
    try {
      const result = await service.invite({
        name: name.trim(),
        email: email.trim(),
        siteUrl: naming.siteUrl,
        pageUrl
      });
      if (!mounted.current) return;
      setFeedback({ type: MessageBarType.success, text: `${result.message} (${result.email})` });
      setName('');
      setEmail('');
      setTouched(false);
      await loadRows(false);
    } catch (e) {
      if (mounted.current) setFeedback({ type: MessageBarType.error, text: (e as Error).message });
    } finally {
      if (mounted.current) setSubmitting(false);
    }
  };

  const onClear = (): void => {
    setName('');
    setEmail('');
    setTouched(false);
    setFeedback(undefined);
  };

  const onResend = async (row: IInviteRow): Promise<void> => {
    if (!naming || row.status === 'Completed' || busy) return;
    setFeedback(undefined);
    setResendingId(row.id);
    try {
      const result = await service.invite({
        name: row.name,
        email: row.email,
        siteUrl: naming.siteUrl,
        pageUrl
      });
      if (!mounted.current) return;
      setFeedback({ type: MessageBarType.success, text: `${result.message} (${result.email})` });
      await loadRows(false);
    } catch (e) {
      if (mounted.current) setFeedback({ type: MessageBarType.error, text: (e as Error).message });
    } finally {
      if (mounted.current) setResendingId(undefined);
    }
  };

  const columns: IColumn[] = [
    { key: 'name', name: 'Name', fieldName: 'name', minWidth: 120, maxWidth: 200, isResizable: true },
    { key: 'email', name: 'Email', fieldName: 'email', minWidth: 160, maxWidth: 260, isResizable: true },
    {
      key: 'status',
      name: 'Status',
      minWidth: 160,
      maxWidth: 180,
      isResizable: true,
      onRender: (r: IInviteRow) => {
        const cls =
          r.status === 'Completed' ? styles.badgeCompleted
          : r.status === 'Failed' ? styles.badgeFailed
          : r.status === 'Expired' ? styles.badgeExpired
          : styles.badgePending;
        const label = r.status === 'Pending' ? 'Awaiting acceptance' : r.status;
        return <span className={`${styles.badge} ${cls}`} title={r.error || undefined}>{label}</span>;
      }
    },
    { key: 'requestedBy', name: 'Invited by', fieldName: 'requestedBy', minWidth: 110, maxWidth: 170, isResizable: true },
    {
      key: 'createdAt',
      name: 'Invited on',
      minWidth: 100,
      maxWidth: 120,
      onRender: (r: IInviteRow) => <span>{formatDate(r.createdAt)}</span>
    },
    {
      key: 'completedAt',
      name: 'Access granted',
      minWidth: 100,
      maxWidth: 120,
      onRender: (r: IInviteRow) => <span>{formatDate(r.completedAt)}</span>
    },
    {
      key: 'actions',
      name: 'Actions',
      minWidth: 100,
      maxWidth: 120,
      onRender: (r: IInviteRow) => {
        if (r.status === 'Completed') return null;
        const isThis = resendingId === r.id;
        return (
          <DefaultButton
            className={styles.resendButton}
            text={isThis ? 'Sending...' : 'Resend'}
            iconProps={{ iconName: 'Mail' }}
            styles={resendButtonStyles}
            disabled={busy}
            onClick={() => { onResend(r).catch(() => undefined); }}
          />
        );
      }
    }
  ];

  // Not an owner: show nothing to regular visitors; show a hint to page authors while editing.
  if (canInvite === false) {
    return isEditMode ? (
      <div className={styles.inviteClient}>
        <div className={styles.notice}>
          Invite Client is only shown to site owners and site collection admins.
        </div>
      </div>
    ) : null;
  }

  if (canInvite === undefined) {
    return (
      <div className={styles.inviteClient}>
        <Spinner size={SpinnerSize.small} label="Checking permissions..." labelPosition="right" />
      </div>
    );
  }

  if (!naming) {
    return (
      <div className={styles.inviteClient}>
        <MessageBar messageBarType={MessageBarType.warning}>
          This web part needs to be on a site collection such as /sites/ClientMgmtPortal1. The root site is not supported.
        </MessageBar>
      </div>
    );
  }

  if (!service.isConfigured) {
    return (
      <div className={styles.inviteClient}>
        <MessageBar messageBarType={MessageBarType.warning}>
          Invite Client is not connected yet. Edit the page, open the properties of this web part and enter the API base
          URL and the API application ID URI.
        </MessageBar>
      </div>
    );
  }

  return (
    <div className={styles.inviteClient}>
      <div className={styles.header}>
        <h2>Invite a client</h2>
        <p>
          The client receives an invitation email. After they accept it they are added to the customer group of this site
          and receive a welcome email with the link to this site.
        </p>
      </div>

      <div className={styles.card}>
        <h3 className={styles.cardTitle}>New invitation</h3>
        {feedback && (
          <MessageBar
            messageBarType={feedback.type}
            isMultiline
            onDismiss={() => setFeedback(undefined)}
            styles={{ root: { marginBottom: 12 } }}
          >
            {feedback.text}
          </MessageBar>
        )}
        <div className={styles.formGrid}>
          <TextField
            label="Client name"
            required
            value={name}
            maxLength={100}
            onChange={(_, v) => setName(v ?? '')}
            errorMessage={nameError}
            disabled={busy}
          />
          <TextField
            label="Client email"
            required
            type="email"
            value={email}
            maxLength={254}
            onChange={(_, v) => setEmail(v ?? '')}
            errorMessage={emailError}
            disabled={busy}
          />
          <div className={styles.groupInfo}>
            <span>Site: <strong>{naming.siteName}</strong></span>
            <span>Customer group: <strong>{naming.groupName}</strong> (created on first acceptance)</span>
          </div>
          <div className={styles.actions}>
            <PrimaryButton
              text={submitting ? 'Sending...' : 'Send invitation'}
              iconProps={{ iconName: 'Mail' }}
              styles={primaryButtonStyles}
              disabled={busy}
              onClick={() => { onSubmit().catch(() => undefined); }}
            />
            <DefaultButton text="Clear" styles={secondaryButtonStyles} disabled={busy} onClick={onClear} />
            {busy && <Spinner size={SpinnerSize.small} />}
          </div>
        </div>
      </div>

      <div className={styles.card}>
        <h3 className={styles.cardTitle}>
          <span>Invitations for this site</span>
          <DefaultButton
            text="Refresh"
            iconProps={{ iconName: 'Refresh' }}
            styles={{ root: { borderRadius: 10, height: 32 } }}
            disabled={loadingRows}
            onClick={() => { loadRows(true).catch(() => undefined); }}
          />
        </h3>
        {loadingRows && rows.length === 0 ? (
          <Spinner size={SpinnerSize.small} label="Loading..." labelPosition="right" />
        ) : rows.length === 0 ? (
          <div className={styles.empty}>No invitations yet.</div>
        ) : (
          <DetailsList
            items={rows}
            columns={columns}
            selectionMode={SelectionMode.none}
            layoutMode={DetailsListLayoutMode.justified}
            getKey={(r: IInviteRow) => r.id}
          />
        )}
      </div>
    </div>
  );
};

export default InviteClient;
