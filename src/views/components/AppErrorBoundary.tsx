import React from 'react'
import { logCaughtError } from '../../utils/error-log'

export class AppErrorBoundary extends React.Component<
  { children: React.ReactNode },
  { hasError: boolean }
> {
  state = { hasError: false }

  static getDerivedStateFromError() {
    return { hasError: true }
  }

  componentDidCatch(error: Error, info: React.ErrorInfo) {
    console.error('[ContainerView Error]', error)
    logCaughtError('ContainerView render', `${error.name}: ${error.message}\n${error.stack ?? ''}\ncomponentStack:${info.componentStack}`)
  }

  render() {
    if (this.state.hasError) {
      return (
        <div style={{
          position: 'absolute',
          top: '50%',
          left: '50%',
        }}>
          Something went wrong
        </div>
      )
    }
    return this.props.children
  }
}
