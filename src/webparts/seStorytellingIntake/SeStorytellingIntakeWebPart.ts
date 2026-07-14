import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'SeStorytellingIntakeWebPartStrings';
import { IntakeForm } from './components/IntakeForm';
import { IIntakeFormProps } from './components/IIntakeFormProps';
import { getSP } from './pnpjsConfig';
import { SubmissionService } from './services/SubmissionService';
import styles from './SeStorytellingIntakeWebPart.module.scss';

export interface ISeStorytellingIntakeWebPartProps {
  listName: string;
  libraryName: string;
  submissionDeadlineIso: string;
  maxFileSizeMB: string;
}

export default class SeStorytellingIntakeWebPart extends BaseClientSideWebPart<ISeStorytellingIntakeWebPartProps> {
  private currentUser: { name: string; email: string } = { name: '', email: '' };

  // Awaited by the SPFx framework before the first render(), so currentUser
  // is populated by the time the form mounts.
  protected async onInit(): Promise<void> {
    await super.onInit();
    getSP(this.context);

    try {
      this.currentUser = await this.buildSubmissionService().getCurrentUser();
    } catch {
      // Non-fatal — the SE can still type their name/email manually.
      this.currentUser = { name: '', email: '' };
    }
  }

  // Rebuilt from current properties on every render so property-pane edits
  // (e.g. changing the target list/library) take effect without a page reload.
  private buildSubmissionService(): SubmissionService {
    return new SubmissionService(
      getSP(),
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl,
      this.properties.listName,
      this.properties.libraryName
    );
  }

  public render(): void {
    const formProps: IIntakeFormProps = {
      submissionService: this.buildSubmissionService(),
      maxFileSizeMB: Number(this.properties.maxFileSizeMB) || 4096,
      submissionDeadlineIso: this.properties.submissionDeadlineIso || '',
      currentUser: this.currentUser
    };

    const element = React.createElement(
      'div',
      { className: styles.seStorytellingIntake },
      React.createElement(IntakeForm, formProps)
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('listName', { label: strings.ListNameFieldLabel }),
                PropertyPaneTextField('libraryName', { label: strings.LibraryNameFieldLabel }),
                PropertyPaneTextField('submissionDeadlineIso', {
                  label: strings.DeadlineFieldLabel,
                  description: strings.DeadlineFieldDescription
                }),
                PropertyPaneTextField('maxFileSizeMB', { label: strings.MaxFileSizeFieldLabel })
              ]
            }
          ]
        }
      ]
    };
  }
}
