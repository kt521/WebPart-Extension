import * as React from 'react';
import type { ILeadInteractionsListProps } from './ILeadInteractionsListProps';
import { LeadInteractionList } from './LeadInteractionList';
export default class LeadInteractionsList extends React.Component<ILeadInteractionsListProps> {
  public render(): React.ReactElement<ILeadInteractionsListProps> {
    const {
     sp
    } = this.props;

    return (
          <section>
            <div>
              <h3><strong>Lead Interactions List</strong></h3>
              <LeadInteractionList sp={sp} />
            </div>
          </section>
        );
  }
}
