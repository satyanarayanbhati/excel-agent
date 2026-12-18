// Browser preview only (ui/demo.html): a stand-in for the Python bridge with sample data.
// The real app never loads this file.
window.ExcelAgentDemo = () => {
  const settings = {
    ai: { provider: 'openai', base_url: 'https://api.openai.com/v1', model: 'gpt-4.1', auth: 'bearer', key_source: 'keychain', key_env_var: 'OPENAI_API_KEY', extra_headers: '', temperature: 0.2, send_temperature: true, max_output_tokens: 16000, token_param: 'auto', request_timeout: 240, retries_on_rate_limit: 3 },
    workspace: { root: '/Users/you/excelAgent', inbox: 'inbox', outbox: 'outbox', archive: 'archive', failed: 'failed', logs: 'logs' },
    automation: { auto_run: true, interval_minutes: 5, active_hours: true, start_hour: 8, end_hour: 22, ready_seconds: 120, max_attempts: 4, script_timeout: 300, open_outbox_when_done: false, start_at_login: false, notify_when_done: true },
    preferences: { currency_symbol: '₹', number_grouping: 'indian', decimals: 2, date_format: 'DD-MM-YYYY', ambiguous_dates: 'day-first', font_name: 'Arial', font_size: 10, fy_start_month: 4, big_numbers: 'lakh-crore', report_language: 'English', default_job: 'clean + summary + insights', extra_rules: '' },
    recurring: [{ pattern: 'sales*', instructions: 'Total by region and month, chart of monthly sales, top 10 customers.' }],
    privacy: { send_sample_rows: true, sample_rows: 5, keep_scripts: true },
    safety: { block_network: true, block_subprocess: true, restrict_writes: true },
    checks: { libreoffice_path: '', recalc_engine: 'auto' },
    modes: { default: 'auto', max_tool_steps: 40, recalc_while_editing: true },
    ui: { theme: 'system' },
  };
  const providers = {
    openai: { label: 'OpenAI', base_url: 'https://api.openai.com/v1', model: 'gpt-4.1', auth: 'bearer', key_help: 'Create a key at platform.openai.com → API keys.' },
    gemini: { label: 'Google Gemini', base_url: 'https://generativelanguage.googleapis.com/v1beta/openai', model: 'gemini-2.5-pro', auth: 'bearer', key_help: 'Create a key in Google AI Studio → Get API key.' },
    custom: { label: 'OpenAI-compatible (custom)', base_url: '', model: '', auth: 'bearer', key_help: 'Any service that speaks the OpenAI Chat Completions API.' },
  };
  const now = Date.now() / 1000;
  const job = { id: 'outbox/2026-12-17_sales-h1', name: 'sales-h1', date: '2026-12-17', time: '23:55', status: 'done', folder: '/Users/you/excelAgent/outbox/2026-12-17_sales-h1', files: ['REPORT.md', 'sales-h1 - report.xlsx'], summary: 'Region/month totals + monthly chart + top 5 customers; North top (₹2.19 lakh of ₹5.33 lakh)' };
  const ok = (x = {}) => Promise.resolve({ ok: true, ...x });
  return {
    bootstrap: () => ok({ version: '1.0.0', platform: 'darwin', os: 'macOS preview', settings, providers, presets: [{ label: 'OpenRouter', base_url: 'https://openrouter.ai/api/v1', auth: 'bearer' }, { label: 'Ollama (local)', base_url: 'http://localhost:11434/v1', auth: 'none' }], keys: { openai: { set: true, masked: '••••••••x9Qa' }, gemini: { set: false, masked: '' }, custom: { set: false, masked: '' } }, config_dir: '~/Library/Application Support/ExcelAgent', autostart_supported: true, libreoffice: '', excel: true }),
    status: () => ok({ running: true, current: { job: 'march-merge', step: 'running the script', attempt: 1 }, last_run: now - 600, last_error: '', next_run: now + 240, in_hours: true, event_seq: 0, logs: [], events: [], queue: [{ name: 'march-merge', kind: 'folder', state: 'ready' }, { name: 'bank-nov', kind: 'file-only', state: 'copying' }], now }),
    jobs: () => ok({ jobs: [job], log: [{ date: '2026-12-17', time: '23:55', job: 'sales-h1', status: 'done', summary: job.summary }] }),
    job_detail: () => ok({ id: job.id, folder: job.folder, doc: '# sales-h1 — 17-12-2026\n**Request:** Total sales by region and by month.\n\n## Answers\n- **North sold the most:** ₹2.19 lakh, 41.1%.\n- Top customer: Cust 1, ₹78,800.', files: [{ name: 'REPORT.md', path: '', size: 4200 }, { name: 'sales-h1 - report.xlsx', path: '', size: 18200 }], scripts: [], steps: [{ tool: 'read_range', args: '{"range": "Budget!A1:C4"}', result: 'Budget!A1:C4: …' }, { tool: 'write_cells', args: '{"cells": [{"cell": "Budget!D2", "value": "=C2-B2"}]}', result: 'Wrote 1 cell(s).' }, { tool: 'write_cells', args: '{"cells": [{"cell": "Nope!A1"}]}', result: "ERROR: No sheet named 'Nope'" }] }),
    dashboard: () => ok({ available: true, job: 'sales-h1', folder: '', workbook: 'sales-h1 - report.xlsx', first_date: '2026-01-02', last_date: '2026-06-21', total: 532509, orders: 60, units: 666, regions: [{ name: 'North', sales: 218987, orders: 24, share: 0.411 }, { name: 'West', sales: 143860, orders: 14, share: 0.27 }, { name: 'South', sales: 100489, orders: 14, share: 0.189 }, { name: 'East', sales: 69173, orders: 8, share: 0.13 }], months: [['2026-01', 111402], ['2026-02', 74799], ['2026-03', 125071], ['2026-04', 69074], ['2026-05', 128882], ['2026-06', 23281]].map(([month, sales]) => ({ month, sales, orders: 10 })), customers: [['Cust 1', 78800, 8], ['Cust 8', 69276, 7], ['Cust 3', 65043, 8], ['Cust 4', 51744, 4], ['Cust 9', 50912, 7]].map(([name, sales, orders]) => ({ name, sales, orders, share: sales / 532509 })) }),
    save_settings: (s) => ok({ settings: s }), reset_settings: () => ok({ settings }), set_api_key: () => ok({ set: true, masked: '••••••••demo', where: 'keychain' }),
    test_connection: () => ok({ model: 'gpt-4.1', reply: 'ready', seconds: 1.2 }), list_models: () => ok({ models: ['gpt-4.1', 'gpt-4.1-mini'] }),
    add_job: () => ok({ name: 'demo', files: [] }), run_now: () => ok(), stop: () => ok(), open_folder: () => ok(), open_path: () => ok(), reveal: () => ok(),
    test_recalc: () => ok({ engine: 'excel', message: 'Recalculated in Microsoft Excel in 3.1 s. Test formula =SUM(1,2) gave 3.' }), recalc_status: () => ok({ excel: true, libreoffice: '' }),
    pick_spreadsheets: () => ok({ files: [] }), choose_folder: () => ok({ path: '' }), choose_file: () => ok({ path: '' }),
  };
};
