import * as React from "react";
import { SalesLeadList } from "./SalesLeadList";
import type { ISalesLeadTrackerProps } from "./ISalesLeadTrackerProps";
import { PrimaryButton, Panel, PanelType, Stack } from "@fluentui/react";
import NewSalesLead from "../../newSalesLead/components/NewSalesLead";
interface ISalesLeadTrackerState {
  showPanel: boolean;
  refreshKey: number; // 👈 Add this property to track refresh
}
export default class SalesLeadTracker extends React.Component<ISalesLeadTrackerProps,ISalesLeadTrackerState> {
  constructor(props: ISalesLeadTrackerProps) {
    super(props);
    this.state = {
      showPanel: false,
      refreshKey: 0 // initialize refresh key
    };
  }

    private openPanel = () => {
    this.setState({ showPanel: true });
  };

  private closePanel = () => {
    this.setState({ showPanel: false });
  };

  private handleLeadAdded = () => {
    this.setState((prevState) => ({
      showPanel: false, // close panel
      refreshKey: prevState.refreshKey + 1 // triggers re-render of SalesLeadList
    }));
  };
  public render(): React.ReactElement<ISalesLeadTrackerProps> {
    const { sp } = this.props;
    const { showPanel ,refreshKey} = this.state;

    return (
       <section style={{ padding: "10px" }}>
        <Stack horizontal horizontalAlign="end" verticalAlign="center">
          {/* <h3><strong>Sales Leads List</strong></h3> */}
          <PrimaryButton text="Add New Lead" onClick={this.openPanel}  />
        </Stack>

        <SalesLeadList key={refreshKey} sp={sp} context={this.props.context} />

        <Panel
          isOpen={showPanel}
          onDismiss={this.closePanel}
          headerText="Add New Sales Lead"
          type={PanelType.medium}
          closeButtonAriaLabel="Close"
        >
  <NewSalesLead
            sp={this.props.sp}
            context={this.props.context}
            onClose={this.closePanel}
            onLeadAdded={this.handleLeadAdded}
          />        </Panel>
      </section>
    );
  }
}
