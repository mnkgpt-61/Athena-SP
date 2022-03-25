import { ActionButton, IButtonProps } from "office-ui-fabric-react/lib/Button";
import { Icon } from "office-ui-fabric-react/lib/Icon";
import { css } from "office-ui-fabric-react/lib/Utilities";
import * as React from "react";
import { IPaginationProps } from ".";
import styles from "./Pagination.module.scss";
import * as strings from "AthenaEventsWebPartStrings";
import { useCallback } from 'react';

/**
 * A custom pagination control designed to look & feel like Office UI Fabric
 */
export const Pagination = (props: IPaginationProps) => {
  const { currentPage, totalItems, itemsCountPerPage } = props;
  const numberOfPages: number = Math.ceil(totalItems / itemsCountPerPage);
  const prevDisabled: boolean = currentPage <= 1;
  const nextDisabled: boolean = currentPage >= numberOfPages;

  const _nextPage = useCallback((): void => {
    if (props.currentPage < numberOfPages) {
      props.onPageUpdate(props.currentPage + 1);
    }
  }, [props, numberOfPages]);

  const _prevPage = useCallback((): void => {
    if (props.currentPage > 1) {
      props.onPageUpdate(props.currentPage - 1);
    }
  }, [props]);

  return (
    <div className={css(styles.Pagination, props.showPageNum ? null : styles.noPageNum)}>
      <ActionButton className={css(styles.prev, prevDisabled && styles.nogo)}
        onRenderIcon={(_props: IButtonProps) => {
          return (
            <Icon iconName="ChevronLeft" />
          );
        }}
        disabled={prevDisabled}
        onClick={_prevPage}
        ariaLabel={strings.PrevButtonAriaLabel}
      >
        {strings.PrevButtonLabel}
      </ActionButton>
      <ActionButton className={css(styles.next, nextDisabled && styles.nogo)}
        data-automation-id="nextPage"
        disabled={nextDisabled}
        onRenderMenuIcon={(_props: IButtonProps) => {
          return (
            <Icon iconName="ChevronRight" />
          );
        }}
        onClick={_nextPage}
        ariaLabel={strings.NextButtonAriaLabel}
      >
        {strings.NextButtonLabel}
      </ActionButton>
    </div>
  );
};
