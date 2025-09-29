import * as React from 'react';
import styles from './DocumentExpiryReminder.module.scss';
import type { IDocumentExpiryReminderProps } from './IDocumentExpiryReminderProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp } from '@pnp/sp/presets/all';

interface IDocItem {
  Id: number;
  Title?: string;
  FileLeafRef?: string;
  FileRef?: string;
  ExpiryDate?: string;
}

interface IDocumentExpiryReminderState {
  items: IDocItem[];
  loading: boolean;
  libraryName: string;
}

export default class DocumentExpiryReminder extends React.Component<IDocumentExpiryReminderProps, IDocumentExpiryReminderState> {
  constructor(props: IDocumentExpiryReminderProps) {
    super(props);
    this.state = {
      items: [],
      loading: true,
      libraryName: 'Doc_capgemini'
    };
  }

  public componentDidMount(): void {
    sp.setup({ spfxContext: this.props.context as any }); // workaround if library expects ISPFXContext; // ✅ FIXED: Correct PnP v3 setup
    this.loadItems();
  }

  private async loadItems(): Promise<void> {
    try {
      const items: IDocItem[] = await sp.web.lists
        .getByTitle(this.state.libraryName)
        .items
        .select('Id', 'Title', 'FileLeafRef', 'FileRef', 'ExpiryDate')
        .get();

      this.setState({ items, loading: false });
    } catch (error) {
      console.error('Error loading items', error);
      this.setState({ items: [], loading: false });
    }
  }

  private renderStatus(expiry?: string): { label: string; className: string } {
    if (!expiry) return { label: 'No date', className: '' };

    const expiryDate = new Date(expiry);
    const today = new Date();
    expiryDate.setHours(0, 0, 0, 0);
    today.setHours(0, 0, 0, 0);

    const diffDays = Math.ceil((expiryDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));

    if (diffDays < 0) return { label: 'Expired', className: styles.expired };
    if (diffDays <= 7) return { label: `Expiring in ${diffDays} day(s)`, className: styles.soon };
    return { label: `Valid (${diffDays} day(s))`, className: styles.ok };
  }

  public render(): React.ReactElement<IDocumentExpiryReminderProps> {
    const { items, loading, libraryName } = this.state;

    return (
      <div className={styles.documentExpiryReminder}>
        <div className={styles.container}>
          <div className={styles.row}>
            <div className={styles.column}>
              <h3>Document Expiry Reminder</h3>
              <p>Library: <strong>{escape(libraryName)}</strong></p>
              {loading ? (
                <p>Loading...</p>
              ) : (
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>File</th>
                      <th>Expiry</th>
                      <th>Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {items.map(item => {
                      const status = this.renderStatus(item.ExpiryDate);
                      return (
                        <tr key={item.Id} className={status.className}>
                          <td>
                            <a href={item.FileRef} target="_blank" rel="noreferrer">
                              {item.FileLeafRef || item.Title}
                            </a>
                          </td>
                          <td>{item.ExpiryDate ? new Date(item.ExpiryDate).toLocaleDateString() : '—'}</td>
                          <td>{status.label}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
              <div className={styles.legend}>
                <span className={styles.legendItem}><i className={styles.box} /> Expired</span>
                <span className={styles.legendItem}><i className={styles.boxSoon} /> Expiring soon (≤7 days)</span>
                <span className={styles.legendItem}><i className={styles.boxOk} /> Valid</span>
              </div>
            </div>
          </div>
        </div>
      </div>
    );
  }
}