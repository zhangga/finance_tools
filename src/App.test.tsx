import '@testing-library/jest-dom/vitest'
import { render, screen } from '@testing-library/react'
import { describe, expect, it } from 'vitest'
import App from './App'

describe('Finance validator app', () => {
  it('renders the local Excel validation wizard', () => {
    render(<App />)

    expect(screen.getByRole('heading', { name: '财务表校验工具' })).toBeInTheDocument()
    expect(screen.getAllByText('上传Excel').length).toBeGreaterThan(0)
    expect(screen.getAllByText('Sheet映射').length).toBeGreaterThan(0)
    expect(screen.getAllByText('OCR复核').length).toBeGreaterThan(0)
    expect(screen.getAllByText('运行校验').length).toBeGreaterThan(0)
    expect(screen.getByRole('heading', { name: '使用手册' })).toBeInTheDocument()
  })
})
