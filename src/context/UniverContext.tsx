import type { FUniver } from '@univerjs/core/facade'
import React, { createContext, useContext, useEffect, useState } from 'react'
import { log } from '../utils/log'
import { registerUniverApi, unregisterUniverApi } from '../features/cross-ref/univer-registry'

interface UniverContextProps {
  univerApi: FUniver | null
  setUniverApi: (api: FUniver) => void
}

const UniverContext = createContext<UniverContextProps | null>(null)

export function UniverProvider({ children }: React.PropsWithChildren<object>) {
  const [univerApi, setUniverApi] = useState<FUniver | null>(null)

  // 命令面板里的跨表引用命令位于 React 树之外，需要拿到当前 Univer 实例
  useEffect(() => {
    if (!univerApi) {
      return
    }

    registerUniverApi(univerApi)
    return () => unregisterUniverApi(univerApi)
  }, [univerApi])

  // 清理逻辑：组件卸载或 univerApi 更新时 dispose 旧实例
  useEffect(() => {
    return () => {
      if (univerApi) {
        try {
          log('[UniverProvider]', 'dispose univerApi')

          const fWorkbook = univerApi.getActiveWorkbook()
          const unitId = fWorkbook?.getId()
          if (unitId) {
            univerApi.disposeUnit(unitId)
            log('[UniverProvider]', 'dispose unit', unitId)
          }

          univerApi.dispose()
          setUniverApi(null)
        }
        catch (err) {
          console.error('Error disposing Univer instance:', err)
        }
      }
    }
  }, [univerApi])

  return (
    <UniverContext.Provider value={{ univerApi, setUniverApi }}>
      {children}
    </UniverContext.Provider>
  )
}

export function useUniver(): UniverContextProps {
  const ctx = useContext(UniverContext)
  if (!ctx)
    throw new Error('useUniver must be used inside UniverProvider')
  return ctx
}
