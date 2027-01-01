import { Component, type ErrorInfo, type ReactNode } from 'react'

import { t } from './i18n/locale'

interface Props {
  readonly resetKey: string
  readonly children: ReactNode
}

interface State {
  readonly error: Error | null
}

/**
 * Isolates Ribbon render failures so a throw in a tab or toolbar probe cannot
 * unmount the spreadsheet editor and discard unsaved changes.
 */
export class RibbonErrorBoundary extends Component<Props, State> {
  override state: State = { error: null }

  static getDerivedStateFromError(error: Error): State {
    return { error }
  }

  override componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('Ribbon render error:', error, info.componentStack)
  }

  override componentDidUpdate(prev: Props): void {
    if (this.state.error && prev.resetKey !== this.props.resetKey) {
      this.setState({ error: null })
    }
  }

  override render(): ReactNode {
    if (!this.state.error) return this.props.children
    return (
      <div className="ribbon" role="alert">
        <span style={{ padding: '0 10px', fontSize: 12 }}>
          Toolbar could not be shown. Your sheet and unsaved edits are intact.
        </span>
        <button
          type="button"
          className="ribbon-btn"
          onClick={() => this.setState({ error: null })}
        >
          {t('aiRetry')}
        </button>
      </div>
    )
  }
}
