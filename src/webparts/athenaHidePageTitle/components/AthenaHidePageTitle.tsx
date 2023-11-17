import * as React from 'react';
import styles from './AthenaHidePageTitle.module.scss';
import { IAthenaHidePageTitleProps } from './IAthenaHidePageTitleProps';
import { Breadcrumb, IBreadcrumbItem } from 'office-ui-fabric-react/lib/Breadcrumb';
import { SPHttpClient,SPHttpClientResponse } from "@microsoft/sp-http";
import { Icon } from 'office-ui-fabric-react/lib/Icon';
export interface IPage {
  ID: number;
  Title: string;
  EncodedAbsUrl: string;
  ParentId?: number;
}
export interface IAthenaHidePageTitleState {
  breadcrumbItems: IBreadcrumbItem[];
}
export default class AthenaHidePageTitle extends React.Component<IAthenaHidePageTitleProps, IAthenaHidePageTitleState> {
  private _linkItems: IBreadcrumbItem[];

  constructor(props: IAthenaHidePageTitleProps) {
    super(props);
    this._linkItems = [];
    this.state = {
      breadcrumbItems: []
    };
  }

  public async componentDidMount() {
    let pagesAncestors: IPage[] = [];
    let pages = await this._getListData();
    if (pages) {
      for (let page of pages.value) {
        pagesAncestors.push(page);
      }
    }
    let ancestorPages: IPage[];
    const allAncestorPages: IPage[] = this.buildPageAncestors(pagesAncestors, this.props.currentPageId, ancestorPages).reverse();
    // Start generating the links for the breadcrumb
    this._generateLinks(allAncestorPages);
  }

  private async _getListData(): Promise<any> {
    return this.props.context.spHttpClient.get(this.props.context.pageContext.web.absoluteUrl + `/_api/web/lists/GetByTitle('Site Pages')/Items/?$select=Title,ParentId,ID,EncodedAbsUrl,FileRef&$top=5000`, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      });
  }

  private _generateLinks(ancestorPages: IPage[]) {
    ancestorPages.forEach(element => {
      this._linkItems.push({
        text: element.Title,
        key: element.Title,
        href: element.EncodedAbsUrl,
        isCurrentItem: false
      });
    });
    this._setBreadcrumbData();
  }
  public buildPageAncestors(allPages: IPage[], pageId: number, ancestorPages: IPage[] = []): IPage[] {
    // get all ancestor pages
    if (pageId) {
      const currentPage = allPages.find(f => f.ID === pageId);
      if (currentPage) {
        ancestorPages.push(currentPage);
        this.buildPageAncestors(allPages, currentPage.ParentId, ancestorPages);
      }
    }
    return ancestorPages;
  }
  private _setBreadcrumbData() {
    this.setState({
      breadcrumbItems: this._linkItems
    });
  }

  public render(): React.ReactElement<IAthenaHidePageTitleProps> {
    if (this.props.pageNavigation) {
      return (
        <div className={styles.athenaHidePageTitle}>
          <Breadcrumb
            items={this.state.breadcrumbItems}
            ariaLabel={'Page breadcrumb'}
            className={styles.breadcrumbLinks}
            dividerAs={()=><Icon iconName={'ChevronLeft'} />}
          />
        </div>
      );
    } else {
      return (
        <div className={styles.athenaHidePageTitle}>
          <div className={styles.container}>
            <div className={styles.row}>
              <div className={styles.column}>
                <span className={styles.label}>Web part for the page title hiding. Open Configuration panel.</span>
              </div>
            </div>
          </div>
        </div>
      );
    }
  }
}
