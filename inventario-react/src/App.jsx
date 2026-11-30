import { useState, useEffect, useRef } from 'react'
import * as XLSX from 'xlsx'
import Chart from 'chart.js/auto'

const USUARIO = 'admin'
const SENHA = 'admin123'

const hoje = () => {
  const d = new Date()
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
}
const fmt = (d) => d.split('-').reverse().join('/')
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8)
const chave = (p) => [p.nome, p.modelo, p.cor, p.tamanho].map((s) => s.trim().toLowerCase()).join('|')
const baixo = (p) => p.quantidade <= p.minimo

function useLS(k, inicial) {
  const [v, setV] = useState(() => {
    try {
      const salvo = JSON.parse(localStorage.getItem(k))
      if (Array.isArray(salvo)) return salvo
    } catch { /* dados inválidos: usa o inicial */ }
    return typeof inicial === 'function' ? inicial() : inicial
  })
  useEffect(() => {
    try { localStorage.setItem(k, JSON.stringify(v)) } catch { /* armazenamento cheio */ }
  }, [k, v])
  return [v, setV]
}

function exportar(products) {
  const ws = XLSX.utils.json_to_sheet(products.map((p) => ({
    Código: p.codigo || '', Nome: p.nome, Modelo: p.modelo, Cor: p.cor, Tamanho: p.tamanho,
    Quantidade: p.quantidade, 'Estoque mínimo': p.minimo, 'Data de registro': fmt(p.data),
  })))
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, 'Inventário')
  XLSX.writeFile(wb, `inventario_${hoje()}.xlsx`)
}

const DEMO = [
  ['7891000100101', 'Camiseta', 'Básica', 'Azul', 'M', 40, 10], ['7891000100102', 'Camiseta', 'Básica', 'Preta', 'G', 25, 10],
  ['7891000100103', 'Camiseta', 'Polo', 'Branca', 'P', 4, 8], ['7891000100104', 'Calça', 'Jeans', 'Azul', '42', 30, 8],
  ['7891000100105', 'Calça', 'Jogger', 'Cinza', '40', 3, 6], ['7891000100106', 'Moletom', 'Canguru', 'Preto', 'G', 22, 6],
  ['7891000100107', 'Jaqueta', 'Corta-vento', 'Verde', 'M', 8, 5], ['7891000100108', 'Boné', 'Aba reta', 'Vermelho', 'Único', 35, 10],
  ['7891000100109', 'Meia', 'Esportiva', 'Branca', 'Único', 60, 20], ['7891000100110', 'Tênis', 'Corrida', 'Preto', '41', 2, 5],
]

let _seed
const seed = () => (_seed ||= gerarSeed())
function gerarSeed() {
  let r = 12345
  const rnd = () => (r = (r * 16807) % 2147483647) / 2147483647
  const int = (a, b) => a + Math.floor(rnd() * (b - a + 1))
  const dia = (n) => {
    const d = new Date()
    d.setDate(d.getDate() - n)
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  }
  const products = []
  const hist = []
  DEMO.forEach(([codigo, nome, modelo, cor, tamanho, final, minimo]) => {
    const base = { nome, modelo, cor, tamanho }
    const saidas = Array.from({ length: int(3, 6) }, () => ({ q: int(2, 8), d: int(0, 38) }))
    let extras = Array.from({ length: int(1, 2) }, () => ({ q: int(8, 25), d: int(3, 36) }))
    const totS = saidas.reduce((t, x) => t + x.q, 0)
    let inicial = final + totS - extras.reduce((t, x) => t + x.q, 0)
    if (inicial < 1) { extras = []; inicial = final + totS }
    const ev = [
      { tipo: 'entrada', q: inicial, d: 45, origem: 'Carga inicial' },
      ...extras.map((x) => ({ tipo: 'entrada', q: x.q, d: x.d, origem: 'Manual' })),
      ...saidas.map((x) => ({ tipo: 'saida', q: x.q, d: x.d, origem: 'Retirada' })),
    ]
    ev.forEach((e) => hist.push({
      id: uid(), tipo: e.tipo, ...base, quantidade: e.q, origem: e.origem, data: dia(e.d),
      hora: `${String(int(8, 17)).padStart(2, '0')}:${String(int(0, 59)).padStart(2, '0')}:00`,
    }))
    const ultima = Math.min(...ev.filter((e) => e.tipo === 'entrada').map((e) => e.d))
    products.push({ id: uid(), codigo, ...base, quantidade: final, minimo, data: dia(ultima) })
  })
  hist.sort((a, b) => (b.data + b.hora).localeCompare(a.data + a.hora))
  return { products, hist }
}

/* ---------- Leitor de código de barras / QR (câmera) ---------- */
function Scanner({ onCode, onClose }) {
  const vid = useRef()
  const cb = useRef(onCode)
  cb.current = onCode
  const [err, setErr] = useState('')
  const [manual, setManual] = useState('')

  useEffect(() => {
    let stream
    let parar = false
    let ultimo = 0
    ;(async () => {
      try {
        if (!('BarcodeDetector' in window)) throw new Error('Este navegador não lê códigos pela câmera. Use o Chrome ou digite o código abaixo.')
        if (!navigator.mediaDevices) throw new Error('A câmera exige https ou localhost.')
        const det = new window.BarcodeDetector({ formats: ['qr_code', 'ean_13', 'ean_8', 'code_128', 'code_39', 'upc_a'] })
        stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' } })
        vid.current.srcObject = stream
        await vid.current.play()
        const ler = async () => {
          if (parar) return
          try {
            const r = await det.detect(vid.current)
            if (r[0] && Date.now() - ultimo > 1500) { ultimo = Date.now(); cb.current(r[0].rawValue) }
          } catch { /* quadro sem código */ }
          setTimeout(ler, 250)
        }
        ler()
      } catch (e) {
        setErr(e.message)
      }
    })()
    return () => { parar = true; if (stream) stream.getTracks().forEach((t) => t.stop()) }
  }, [])

  return (
    <div className="modal active" onClick={(e) => e.target === e.currentTarget && onClose()}>
      <div className="modal-content">
        <div className="modal-header">
          <h2>Ler código</h2>
          <button className="modal-close" onClick={onClose}>&times;</button>
        </div>
        {err ? <p className="neg" style={{ marginBottom: 16 }}>{err}</p> : <video ref={vid} className="video" muted playsInline />}
        <div className="form-group" style={{ marginTop: 16 }}>
          <label className="form-label">Ou digite o código</label>
          <div style={{ display: 'flex', gap: 10 }}>
            <input className="form-input" value={manual} onChange={(e) => setManual(e.target.value)} placeholder="Ex: 7891000100101" />
            <button className="btn btn-primary" onClick={() => { if (manual.trim()) { onCode(manual.trim()); setManual('') } }}>Usar</button>
          </div>
        </div>
        <div className="modal-footer"><button className="btn btn-secondary" onClick={onClose}>Fechar</button></div>
      </div>
    </div>
  )
}

/* ---------- Login ---------- */
function Login({ onOk, notify }) {
  const [u, setU] = useState('')
  const [s, setS] = useState('')
  const enviar = (e) => {
    e.preventDefault()
    if (u === USUARIO && s === SENHA) onOk()
    else notify('Usuário ou senha incorretos!', true)
  }
  return (
    <div className="login-container">
      <div className="login-box">
        <div className="login-header"><h1>Sistema de Inventário</h1></div>
        <form className="login-form" onSubmit={enviar}>
          <div className="form-group">
            <label htmlFor="u">Usuário</label>
            <input id="u" value={u} onChange={(e) => setU(e.target.value)} placeholder="Digite seu usuário" required />
          </div>
          <div className="form-group">
            <label htmlFor="s">Senha</label>
            <input id="s" type="password" value={s} onChange={(e) => setS(e.target.value)} placeholder="Digite sua senha" required />
          </div>
          <button type="submit" className="login-btn">Entrar</button>
        </form>
      </div>
    </div>
  )
}

/* ---------- Gráficos personalizados ---------- */
const CORES = ['#3b82f6', '#22c55e', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#f97316', '#ec4899', '#10b981', '#6366f1']
const fundoBranco = {
  id: 'fundoBranco',
  beforeDraw(c) {
    const x = c.ctx
    x.save()
    x.globalCompositeOperation = 'destination-over'
    x.fillStyle = '#fff'
    x.fillRect(0, 0, c.width, c.height)
    x.restore()
  },
}
const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
const nomeP = (p) => `${p.nome} ${p.modelo} (${p.cor} ${p.tamanho})`

function listarDias(inicio, fim) {
  const dias = []
  const [y, m, d] = inicio.split('-').map(Number)
  const cur = new Date(y, m - 1, d)
  while (iso(cur) <= fim && dias.length < 400) { dias.push(iso(cur)); cur.setDate(cur.getDate() + 1) }
  return dias
}

// variação de estoque causada por um registro do histórico (ajuste já vem com sinal)
const delta = (m) => (m.tipo === 'saida' ? -m.quantidade : m.quantidade)
// saldo do produto ao fim de um dia, reconstruído a partir do estoque ATUAL do inventário
const saldoEm = (p, dia, hist) =>
  p.quantidade - hist.filter((m) => m.data > dia && chave(m) === chave(p)).reduce((s, m) => s + delta(m), 0)

const TIPOS = {
  entrada: ['entrada'], saida: ['saida'], total: ['total'],
  ambos: ['entrada', 'saida'], todos: ['entrada', 'saida', 'total'],
}
// pizza mostra uma métrica por vez
const metricaEfetiva = (cfg) => (cfg.tipo === 'pie' && (cfg.metrica === 'ambos' || cfg.metrica === 'todos') ? 'entrada' : cfg.metrica)

function montarDados(cfg, products, hist) {
  const sel = products.filter((p) => cfg.produtos.includes(p.id))
  const movs = hist.filter((m) => m.data >= cfg.inicio && m.data <= cfg.fim)
  const soma = (p, t, dia) => movs
    .filter((m) => m.tipo === t && chave(m) === chave(p) && (!dia || m.data === dia))
    .reduce((acc, m) => acc + m.quantidade, 0)
  // 'total' = estoque atual cadastrado no inventário (ou o saldo daquele dia, no gráfico de linha)
  const valor = (p, t, dia) => (t === 'total' ? (dia ? saldoEm(p, dia, hist) : p.quantidade) : soma(p, t, dia))
  const met = metricaEfetiva(cfg)
  const tipos = TIPOS[met] || TIPOS.ambos
  const rot = { entrada: 'Entradas', saida: 'Saídas', total: 'Estoque atual' }
  const cor = { entrada: '#22c55e', saida: '#ef4444', total: '#3b82f6' }

  if (cfg.tipo === 'line') {
    const dias = listarDias(cfg.inicio, cfg.fim)
    const rotLinha = { ...rot, total: 'Estoque (saldo do dia)' }
    const datasets = []
    sel.forEach((p, i) => tipos.forEach((t) => datasets.push({
      label: tipos.length > 1 ? `${nomeP(p)} – ${rotLinha[t]}` : nomeP(p),
      data: dias.map((d) => valor(p, t, d)),
      borderColor: CORES[i % CORES.length], backgroundColor: CORES[i % CORES.length],
      borderDash: tipos.length > 1 ? (t === 'saida' ? [6, 4] : t === 'total' ? [2, 3] : []) : [], tension: 0.3,
    })))
    return { labels: dias.map(fmt), datasets }
  }
  const labels = sel.map(nomeP)
  const cores = sel.map((_, i) => CORES[i % CORES.length])
  if (cfg.tipo === 'pie') {
    return { labels, datasets: [{ data: sel.map((p) => valor(p, met)), backgroundColor: cores, borderColor: '#fff', borderWidth: 2 }] }
  }
  return { labels, datasets: tipos.map((t) => ({ label: rot[t], data: sel.map((p) => valor(p, t)), backgroundColor: tipos.length > 1 ? cor[t] : cores })) }
}

// tabela-resumo ao vivo: entradas/saídas do período + estoque atual de cada produto
function resumo(cfg, products, hist) {
  return products.filter((p) => cfg.produtos.includes(p.id)).map((p) => {
    const mv = hist.filter((m) => m.data >= cfg.inicio && m.data <= cfg.fim && chave(m) === chave(p))
    const tot = (t) => mv.filter((m) => m.tipo === t).reduce((a, m) => a + m.quantidade, 0)
    return { id: p.id, nome: nomeP(p), entradas: tot('entrada'), saidas: tot('saida'), total: p.quantidade, baixo: baixo(p) }
  })
}

function GraficoCard({ cfg, products, hist, onRemove }) {
  const ref = useRef()
  const dados = montarDados(cfg, products, hist)
  const linhas = resumo(cfg, products, hist)
  const vazio = dados.datasets.every((d) => d.data.every((v) => v === 0))

  useEffect(() => {
    const chart = new Chart(ref.current, {
      type: cfg.tipo,
      data: dados,
      plugins: [fundoBranco],
      options: {
        responsive: true, maintainAspectRatio: false, devicePixelRatio: 2,
        plugins: {
          title: { display: true, text: `${cfg.nome} · ${fmt(cfg.inicio)} a ${fmt(cfg.fim)}`, font: { size: 16 } },
          legend: { display: cfg.tipo !== 'bar' || (TIPOS[cfg.metrica] || []).length > 1, position: cfg.tipo === 'pie' ? 'right' : 'top' },
        },
        ...(cfg.tipo === 'pie' ? {} : { scales: { y: { beginAtZero: true, ticks: { precision: 0 } } } }),
      },
    })
    return () => chart.destroy()
  }, [cfg, products, hist])

  const baixar = () => {
    const a = document.createElement('a')
    a.download = `${cfg.nome.replace(/[^\w-]+/g, '_')}_${hoje()}.png`
    a.href = ref.current.toDataURL('image/png')
    a.click()
  }
  const rotMet = { entrada: 'Entradas', saida: 'Saídas', total: 'Estoque atual', ambos: 'Entradas e saídas', todos: 'Entradas, saídas e estoque atual' }[metricaEfetiva(cfg)]
  return (
    <div className="chart-container">
      <div className="flex-between mb-20">
        <h3 style={{ marginBottom: 0 }}>{cfg.nome} <span style={{ fontSize: 13, color: 'var(--cinza-texto)', fontWeight: 400 }}>({rotMet})</span></h3>
        <div style={{ display: 'flex', gap: 10 }}>
          <button className="btn btn-primary" onClick={baixar}>Baixar PNG</button>
          <button className="btn btn-danger" onClick={onRemove}>Remover</button>
        </div>
      </div>
      {vazio && <p style={{ color: 'var(--cinza-texto)', marginBottom: 10 }}>Nenhuma movimentação desses produtos no período escolhido.</p>}
      <div className="chart-wrapper"><canvas ref={ref} /></div>
      <div style={{ overflowX: 'auto', marginTop: 16 }}>
        <table>
          <thead><tr><th>Produto</th><th>Entradas no período</th><th>Saídas no período</th><th>Estoque atual</th></tr></thead>
          <tbody>
            {linhas.map((l) => (
              <tr key={l.id} className={l.baixo ? 'low' : ''}>
                <td>{l.nome}</td><td>+{l.entradas}</td><td>-{l.saidas}</td><td>{l.total}{l.baixo && ' ⚠'}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <p style={{ fontSize: 12, color: 'var(--cinza-texto)', marginTop: 6 }}>Atualiza automaticamente quando o estoque do inventário muda.</p>
      </div>
    </div>
  )
}

function ConstrutorGraficos({ products, hist, notify }) {
  const [cfgs, setCfgs] = useLS('dashboards_v3', [])
  const d30 = new Date()
  d30.setDate(d30.getDate() - 30)
  const [f, setF] = useState({ nome: '', tipo: 'bar', metrica: 'todos', inicio: iso(d30), fim: hoje(), produtos: [] })
  const [busca, setBusca] = useState('')
  const visiveis = products.filter((p) => nomeP(p).toLowerCase().includes(busca.toLowerCase().trim()))
  const alternar = (id) => setF((x) => ({ ...x, produtos: x.produtos.includes(id) ? x.produtos.filter((i) => i !== id) : [...x.produtos, id] }))
  const opcoes = (nome, lista, valor) => (
    <div className="chart-type-selector">
      {lista.map(([v, r]) => (
        <label className="chart-type-option" key={v}>
          <input type="radio" name={nome} checked={valor === v} onChange={() => setF({ ...f, [nome]: v })} />
          <span>{r}</span>
        </label>
      ))}
    </div>
  )

  const adicionar = () => {
    if (!f.produtos.length) return notify('Selecione pelo menos um produto', true)
    if (!f.inicio || !f.fim || f.inicio > f.fim) return notify('Período inválido: a data inicial deve ser anterior à final', true)
    if (f.tipo === 'line' && listarDias(f.inicio, f.fim).length > 92) return notify('Para gráfico de linha, use no máximo 92 dias', true)
    setCfgs([...cfgs, { ...f, nome: f.nome.trim() || 'Gráfico de produtos', id: uid() }])
    setF({ ...f, nome: '' })
    notify('Gráfico adicionado!')
  }

  return (
    <>
      <div className="card card-bordered mb-30">
        <h3>Criar Novo Gráfico</h3>
        <div className="grid-2">
          <div className="form-group">
            <label className="form-label">Nome do gráfico (opcional)</label>
            <input className="form-input" value={f.nome} onChange={(e) => setF({ ...f, nome: e.target.value })} placeholder="Ex: Saídas do mês" />
          </div>
          <div className="form-group">
            <label className="form-label">Tipo de gráfico</label>
            {opcoes('tipo', [['bar', 'Barras'], ['pie', 'Pizza'], ['line', 'Linha']], f.tipo)}
          </div>
          <div className="form-group">
            <label className="form-label">Movimentação</label>
            {opcoes('metrica', [['entrada', 'Entradas'], ['saida', 'Saídas'], ['total', 'Estoque atual'], ['ambos', 'Entradas e saídas'], ['todos', 'Entradas, saídas e estoque atual']], f.metrica)}
            {f.tipo === 'pie' && (f.metrica === 'ambos' || f.metrica === 'todos') && <p style={{ fontSize: 13, color: 'var(--cinza-texto)', marginTop: 6 }}>Pizza mostra um tipo por vez: será usado "Entradas". Escolha "Estoque atual" para ver a quantidade em estoque.</p>}
          </div>
          <div className="form-group">
            <label className="form-label">Período (data das movimentações)</label>
            <div style={{ display: 'flex', gap: 10 }}>
              <input className="form-input" type="date" value={f.inicio} onChange={(e) => setF({ ...f, inicio: e.target.value })} />
              <input className="form-input" type="date" value={f.fim} onChange={(e) => setF({ ...f, fim: e.target.value })} />
            </div>
          </div>
        </div>

        <div className="form-group">
          <label className="form-label">Produtos ({f.produtos.length} selecionado(s))</label>
          <div className="toolbar" style={{ marginBottom: 10 }}>
            <input className="form-input" style={{ flex: 1, minWidth: 200 }} value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Filtrar produtos..." />
            <button className="btn btn-outline" onClick={() => setF({ ...f, produtos: [...new Set([...f.produtos, ...visiveis.map((p) => p.id)])] })}>Selecionar todos</button>
            <button className="btn btn-outline" onClick={() => setF({ ...f, produtos: [] })}>Limpar</button>
          </div>
          <div className="product-selector">
            {visiveis.length === 0 && <p style={{ textAlign: 'center', color: 'var(--cinza-texto)' }}>Nenhum produto encontrado</p>}
            {visiveis.map((p) => (
              <label key={p.id} className="product-checkbox-item" style={{ cursor: 'pointer' }}>
                <input type="checkbox" checked={f.produtos.includes(p.id)} onChange={() => alternar(p.id)} />
                <span style={{ flex: 1 }}>{nomeP(p)} ({p.quantidade} un.)</span>
              </label>
            ))}
          </div>
        </div>
        <button className="btn btn-primary" onClick={adicionar}>Adicionar Gráfico</button>
      </div>

      {cfgs.map((c) => (
        <GraficoCard key={c.id} cfg={c} products={products} hist={hist} onRemove={() => setCfgs(cfgs.filter((x) => x.id !== c.id))} />
      ))}
    </>
  )
}

/* ---------- Dashboard ---------- */
function Dashboard({ products, hist, notify }) {
  const [tipo, setTipo] = useState('')
  const d = new Date()
  d.setDate(d.getDate() - 6)
  const corte = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  const soma = (t) => hist.filter((m) => m.tipo === t && m.data >= corte).reduce((s, m) => s + m.quantidade, 0)
  const criticos = products.filter(baixo)
  const unidades = products.reduce((s, p) => s + p.quantidade, 0)
  const topo = [...products].sort((a, b) => b.quantidade - a.quantidade).slice(0, 8)
  const max = Math.max(1, ...topo.map((p) => p.quantidade))
  const lista = hist.filter((m) => !tipo || m.tipo === tipo)

  return (
    <section className="section active">
      <h1>Dashboard</h1>
      {criticos.length > 0 && (
        <div className="alerta">
          ⚠ {criticos.length} {criticos.length === 1 ? 'item com estoque baixo' : 'itens com estoque baixo'}:{' '}
          {criticos.slice(0, 4).map((p) => `${p.nome} ${p.modelo} (${p.cor} ${p.tamanho})`).join(', ')}
          {criticos.length > 4 && ` e mais ${criticos.length - 4}`}
        </div>
      )}
      <div className="kpis">
        <div className="kpi"><b>{unidades}</b><span>Unidades em estoque</span></div>
        <div className="kpi"><b>{products.length}</b><span>Produtos cadastrados</span></div>
        <div className="kpi"><b>+{soma('entrada')}</b><span>Entradas (7 dias)</span></div>
        <div className="kpi"><b>-{soma('saida')}</b><span>Saídas (7 dias)</span></div>
        <div className={'kpi' + (criticos.length ? ' red' : '')}><b>{criticos.length}</b><span>Estoque baixo</span></div>
      </div>

      <ConstrutorGraficos products={products} hist={hist} notify={notify} />

      <div className="card card-bordered mt-20">
        <div className="flex-between mb-20">
          <h3 style={{ marginBottom: 0 }}>Histórico de Movimentações</h3>
          <select className="form-input" style={{ width: 'auto' }} value={tipo} onChange={(e) => setTipo(e.target.value)}>
            <option value="">Todos os tipos</option>
            <option value="entrada">Entradas</option>
            <option value="saida">Saídas</option>
            <option value="ajuste">Ajustes</option>
          </select>
        </div>
        <div style={{ maxHeight: 360, overflowY: 'auto' }}>
          {lista.length === 0 && <p style={{ textAlign: 'center', color: 'var(--cinza-texto)', padding: 30 }}>Nenhuma movimentação.</p>}
          {lista.map((m) => {
            const cor = m.tipo === 'entrada' ? '#16a34a' : m.tipo === 'saida' ? '#dc2626' : '#b45309'
            const rotulo = { entrada: 'Entrada', saida: 'Saída', ajuste: 'Ajuste' }[m.tipo]
            return (
              <div key={m.id} className={'historico-item ' + (m.tipo === 'entrada' ? 'historico-entrada' : m.tipo === 'saida' ? 'historico-saida' : '')}
                style={m.tipo === 'ajuste' ? { background: '#fef3c7', borderLeft: '4px solid #f59e0b' } : undefined}>
                <div>
                  <strong>{m.nome} - {m.modelo}</strong>
                  <span style={{ color: 'var(--cinza-texto)', fontSize: 13, marginLeft: 8 }}>{m.cor} | {m.tamanho}</span>
                  <br />
                  <span style={{ color: 'var(--cinza-texto)', fontSize: 12 }}>{fmt(m.data)} às {m.hora} · {m.origem}</span>
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                  <span style={{ fontWeight: 700, fontSize: 16, color: cor }}>{m.tipo === 'saida' ? '-' : m.quantidade > 0 ? '+' : ''}{m.quantidade} un.</span>
                  <span className="historico-badge" style={{ background: cor, color: '#fff' }}>{rotulo}</span>
                </div>
              </div>
            )
          })}
        </div>
      </div>
    </section>
  )
}

/* ---------- Inventário (conferência, cadastro, relatório) ---------- */
function Conferencia({ products, ajustar, notify }) {
  const [cont, setCont] = useState({})
  const [scan, setScan] = useState(false)
  const preenchido = (p) => cont[p.id] !== undefined && cont[p.id] !== ''
  const diff = (p) => Number(cont[p.id]) - p.quantidade
  const divergentes = products.filter((p) => preenchido(p) && diff(p) !== 0)

  const contar = (p) => {
    setCont((c) => ({ ...c, [p.id]: String((Number(c[p.id]) || 0) + 1) }))
    notify(`Contado: ${p.nome} ${p.modelo} (${p.cor} ${p.tamanho})`)
  }
  const porCodigo = (codigo) => {
    const p = products.find((x) => x.codigo && x.codigo.toLowerCase() === codigo.toLowerCase())
    if (p) contar(p)
    else notify(`Código ${codigo} não cadastrado`, true)
  }
  const simular = () => products.length ? contar(products[Math.floor(Math.random() * products.length)]) : notify('Cadastre produtos primeiro', true)
  const aplicar = () => {
    ajustar(divergentes.map((p) => ({ p, contado: Number(cont[p.id]) })))
    setCont({})
  }

  return (
    <>
      <h2>Conferência de Inventário</h2>
      <p style={{ color: 'var(--cinza-texto)', marginBottom: 16 }}>
        Digite a quantidade contada ou leia o código de cada item (cada leitura soma 1). Depois aplique os ajustes para corrigir o estoque.
      </p>
      <div className="toolbar">
        <button className="btn btn-primary" onClick={() => setScan(true)}>Ler código (câmera)</button>
        <button className="btn btn-outline" onClick={simular}>Simular leitura</button>
        <button className="btn btn-secondary" onClick={() => exportar(products)}>Baixar planilha (.xlsx)</button>
      </div>
      <div style={{ overflowX: 'auto' }}>
        <table>
          <thead><tr><th>Produto</th><th>Código</th><th>Sistema</th><th>Contado</th><th>Divergência</th></tr></thead>
          <tbody>
            {products.length === 0 && <tr><td colSpan="5" style={{ textAlign: 'center', padding: 30 }}>Nenhum produto cadastrado</td></tr>}
            {products.map((p) => (
              <tr key={p.id} className={baixo(p) ? 'low' : ''}>
                <td>{p.nome} {p.modelo} ({p.cor} {p.tamanho})</td>
                <td>{p.codigo || '—'}</td>
                <td>{p.quantidade}</td>
                <td><input className="form-input cnt" type="number" min="0" value={cont[p.id] ?? ''} onChange={(e) => setCont({ ...cont, [p.id]: e.target.value })} /></td>
                <td>{preenchido(p) ? <span className={diff(p) === 0 ? 'ok' : 'neg'}>{diff(p) === 0 ? 'OK' : (diff(p) > 0 ? '+' : '') + diff(p)}</span> : '—'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="modal-footer">
        <button className="btn btn-outline" onClick={() => setCont({})}>Limpar contagem</button>
        <button className="btn btn-primary" disabled={!divergentes.length} onClick={aplicar}>
          Aplicar {divergentes.length} ajuste(s)
        </button>
      </div>
      {scan && <Scanner onCode={porCodigo} onClose={() => setScan(false)} />}
    </>
  )
}

function Cadastro({ entrada, notify }) {
  const vazio = { nome: '', modelo: '', cor: '', tamanho: '', quantidade: '', minimo: '5', codigo: '' }
  const [f, setF] = useState(vazio)
  const [scan, setScan] = useState(false)
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value })
  const salvar = () => {
    const q = parseInt(f.quantidade, 10)
    const m = parseInt(f.minimo, 10)
    if (!f.nome.trim() || !f.modelo.trim() || !f.cor.trim() || !f.tamanho.trim() || !(q > 0) || !(m >= 0)) {
      notify('Preencha todos os campos corretamente', true)
      return
    }
    entrada({ ...f, nome: f.nome.trim(), modelo: f.modelo.trim(), cor: f.cor.trim(), tamanho: f.tamanho.trim(), codigo: f.codigo.trim(), quantidade: q, minimo: m }, 'Manual')
    setF(vazio)
    notify('Produto cadastrado com sucesso!')
  }
  const campo = (k, rot, ph, tipo = 'text') => (
    <div className="form-group">
      <label className="form-label">{rot}</label>
      <input className="form-input" type={tipo} min={tipo === 'number' ? 0 : undefined} value={f[k]} onChange={set(k)} placeholder={ph} />
    </div>
  )
  return (
    <>
      <h2>Cadastrar Produto</h2>
      <div className="grid-2">
        {campo('nome', 'Nome', 'Ex: Camiseta')}
        {campo('modelo', 'Modelo', 'Ex: Básica')}
        {campo('cor', 'Cor', 'Ex: Azul')}
        {campo('tamanho', 'Tamanho', 'Ex: M')}
        {campo('quantidade', 'Quantidade', 'Ex: 10', 'number')}
        {campo('minimo', 'Estoque mínimo', 'Ex: 5', 'number')}
      </div>
      <div className="form-group">
        <label className="form-label">Código de barras / QR (opcional)</label>
        <div style={{ display: 'flex', gap: 10 }}>
          <input className="form-input" value={f.codigo} onChange={set('codigo')} placeholder="Digite ou leia com a câmera" />
          <button className="btn btn-outline" onClick={() => setScan(true)}>Ler</button>
        </div>
      </div>
      <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
        <button className="btn btn-primary" onClick={salvar}>Cadastrar Produto</button>
      </div>
      {scan && <Scanner onCode={(c) => { setF((x) => ({ ...x, codigo: c })); setScan(false) }} onClose={() => setScan(false)} />}
    </>
  )
}

function Relatorio({ products, retirar }) {
  const [busca, setBusca] = useState('')
  const b = busca.toLowerCase().trim()
  const lista = products.filter((p) => !b || [p.nome, p.modelo, p.cor, p.tamanho, p.codigo || ''].some((x) => x.toLowerCase().includes(b)))
  const pedir = (p) => {
    const r = window.prompt(`Quantas unidades retirar de "${p.nome} ${p.modelo}"? (disponível: ${p.quantidade})`)
    if (r === null) return
    retirar(p, parseInt(r, 10))
  }
  return (
    <>
      <h2>Relatório de Produtos</h2>
      <div className="report-search-bar mb-20">
        <input value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Buscar por nome, modelo, cor, tamanho ou código..." />
      </div>
      <div style={{ overflowX: 'auto' }}>
        <table>
          <thead><tr><th>Produto</th><th>Cor</th><th>Tam.</th><th>Qtd.</th><th>Mínimo</th><th>Registro</th><th></th></tr></thead>
          <tbody>
            {lista.length === 0 && <tr><td colSpan="7" style={{ textAlign: 'center', padding: 30 }}>Nenhum produto encontrado</td></tr>}
            {lista.map((p) => (
              <tr key={p.id} className={baixo(p) ? 'low' : ''}>
                <td>{p.nome} - {p.modelo}</td><td>{p.cor}</td><td>{p.tamanho}</td>
                <td>{p.quantidade}{baixo(p) && ' ⚠'}</td><td>{p.minimo}</td><td>{fmt(p.data)}</td>
                <td><button className="btn btn-danger" onClick={() => pedir(p)}>Retirar</button></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  )
}

function Inventario(props) {
  const [aba, setAba] = useState('conferencia')
  const abas = [['conferencia', 'Realizar Inventário'], ['relatorio', 'Gerar Relatório'], ['cadastro', 'Cadastrar Produto']]
  return (
    <section className="section active">
      <h1>Inventário</h1>
      <div className="tabs">
        <div className="tab-buttons">
          {abas.map(([id, rot]) => (
            <button key={id} className={'tab-button' + (aba === id ? ' active' : '')} onClick={() => setAba(id)}>{rot}</button>
          ))}
        </div>
        {aba === 'conferencia' && <Conferencia {...props} />}
        {aba === 'relatorio' && <Relatorio {...props} />}
        {aba === 'cadastro' && <Cadastro {...props} />}
      </div>
    </section>
  )
}

/* ---------- Perfil ---------- */
const mascTel = (v) => {
  const d = v.replace(/\D/g, '').slice(0, 11)
  if (d.length <= 2) return d
  const corte = d.length > 10 ? 7 : 6
  return `(${d.slice(0, 2)}) ${d.slice(2, corte)}${d.length > corte ? '-' + d.slice(corte) : ''}`
}
const mascCPF = (v) =>
  v.replace(/\D/g, '').slice(0, 11)
    .replace(/(\d{3})(?=\d)/, '$1.')
    .replace(/(\d{3}\.\d{3})(?=\d)/, '$1.')
    .replace(/(\d{3}\.\d{3}\.\d{3})(?=\d)/, '$1-')

function Avatar({ foto, onClick, style }) {
  return (
    <div className="profile-photo" onClick={onClick} style={style}>
      {foto ? <img src={foto} alt="Perfil" /> : (
        <svg viewBox="0 0 24 24"><path d="M12 12c2.21 0 4-1.79 4-4s-1.79-4-4-4-4 1.79-4 4 1.79 4 4 4zm0 2c-2.67 0-8 1.34-8 4v2h16v-2c0-2.66-5.33-4-8-4z" /></svg>
      )}
    </div>
  )
}

function Perfil({ perfil, salvar, notify }) {
  const [f, setF] = useState({ foto: '', nome: '', email: '', celular: '', cpf: '', ...perfil })
  const arquivo = useRef()
  const set = (k, mask = (v) => v) => (e) => setF({ ...f, [k]: mask(e.target.value) })

  const escolherFoto = (e) => {
    const file = e.target.files[0]
    if (!file) return
    const img = new Image()
    img.onload = () => {
      const esc = Math.min(1, 256 / Math.max(img.width, img.height))
      const c = document.createElement('canvas')
      c.width = Math.round(img.width * esc)
      c.height = Math.round(img.height * esc)
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height)
      setF((x) => ({ ...x, foto: c.toDataURL('image/jpeg', 0.8) }))
      URL.revokeObjectURL(img.src)
    }
    img.onerror = () => notify('Arquivo de imagem inválido', true)
    img.src = URL.createObjectURL(file)
  }
  const enviar = () => {
    if (f.cpf && f.cpf.replace(/\D/g, '').length !== 11) return notify('CPF incompleto', true)
    salvar(f)
  }
  const campo = (k, rot, ph, mask, tipo = 'text') => (
    <div className="form-group">
      <label className="form-label">{rot}</label>
      <input className="form-input" type={tipo} value={f[k]} onChange={set(k, mask)} placeholder={ph} />
    </div>
  )

  return (
    <section className="section active">
      <h1>Perfil</h1>
      <div style={{ maxWidth: 600 }}>
        <div className="flex-between mb-20">
          <Avatar foto={f.foto} style={{ margin: 0, cursor: 'default' }} />
          <input ref={arquivo} type="file" accept="image/*" style={{ display: 'none' }} onChange={escolherFoto} />
          <button className="btn btn-primary" onClick={() => arquivo.current.click()}>Escolher Foto</button>
        </div>
        {campo('nome', 'Nome', 'Digite seu nome')}
        {campo('email', 'Email', 'Digite seu email', undefined, 'email')}
        {campo('celular', 'Celular', '(00) 00000-0000', mascTel, 'tel')}
        {campo('cpf', 'CPF', '000.000.000-00', mascCPF)}
        <button className="btn btn-secondary" onClick={enviar}>Salvar Informações</button>
      </div>
    </section>
  )
}

/* ---------- Agendamento ---------- */
const DIAS_SEMANA = ['Dom', 'Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb']

function Agendamento({ notify }) {
  const [itens, setItens] = useLS('agendamento_v3', [])
  const [mes, setMes] = useState(() => { const d = new Date(); d.setDate(1); return d })
  const [dia, setDia] = useState(null)
  const [f, setF] = useState({ titulo: '', hora: '' })
  const ano = mes.getFullYear()
  const m = mes.getMonth()
  const prefixo = `${ano}-${String(m + 1).padStart(2, '0')}`
  const dataDe = (n) => `${prefixo}-${String(n).padStart(2, '0')}`
  const total = new Date(ano, m + 1, 0).getDate()
  const vazios = new Date(ano, m, 1).getDay()
  const nomeMes = mes.toLocaleString('pt-BR', { month: 'long', year: 'numeric' })
  const doMes = itens.filter((a) => a.data.startsWith(prefixo)).sort((a, b) => (a.data + a.hora).localeCompare(b.data + b.hora))

  const fechar = () => { setDia(null); setF({ titulo: '', hora: '' }) }
  const salvar = () => {
    if (!f.titulo.trim() || !f.hora) return notify('Preencha todos os campos', true)
    setItens([...itens, { id: uid(), titulo: f.titulo.trim(), data: dia, hora: f.hora }])
    fechar()
    notify('Compromisso adicionado!')
  }
  const remover = (a) => {
    if (window.confirm('Deseja excluir este compromisso?')) setItens(itens.filter((x) => x.id !== a.id))
  }

  return (
    <section className="section active">
      <h1>Agendamento</h1>
      <div className="flex-container">
        <div>
          <div className="calendar-container">
            <div className="calendar-header">
              <button className="btn btn-primary" onClick={() => setMes(new Date(ano, m - 1, 1))}>‹</button>
              <h3 style={{ marginBottom: 0 }}>{nomeMes.charAt(0).toUpperCase() + nomeMes.slice(1)}</h3>
              <button className="btn btn-primary" onClick={() => setMes(new Date(ano, m + 1, 1))}>›</button>
            </div>
            <div className="calendar-grid">
              {DIAS_SEMANA.map((l) => <div key={l} className="calendar-day-label">{l}</div>)}
              {Array.from({ length: vazios }, (_, i) => <div key={'v' + i} />)}
              {Array.from({ length: total }, (_, i) => {
                const n = i + 1
                const d = dataDe(n)
                const cls = 'calendar-day' + (d === hoje() ? ' today' : '') + (itens.some((a) => a.data === d) ? ' has-event' : '')
                return <div key={n} className={cls} onClick={() => setDia(d)}>{n}</div>
              })}
            </div>
          </div>
        </div>

        <div style={{ flex: 1 }}>
          <div className="appointments-container">
            <h3>Compromissos do Mês</h3>
            {doMes.length === 0 && <p style={{ textAlign: 'center', color: 'var(--cinza-texto)', padding: 20 }}>Nenhum compromisso neste mês</p>}
            {doMes.map((a) => (
              <div className="appointment-item" key={a.id}>
                <div>
                  <h4>{a.titulo}</h4>
                  <p style={{ color: 'var(--cinza-texto)', marginTop: 5, fontSize: 14 }}>{fmt(a.data)} às {a.hora}</p>
                </div>
                <button className="btn btn-danger" onClick={() => remover(a)}>Excluir</button>
              </div>
            ))}
          </div>
        </div>
      </div>

      {dia && (
        <div className="modal active" onClick={(e) => e.target === e.currentTarget && fechar()}>
          <div className="modal-content">
            <div className="modal-header">
              <h2>Novo Compromisso - {fmt(dia)}</h2>
              <button className="modal-close" onClick={fechar}>&times;</button>
            </div>
            <div className="form-group">
              <label className="form-label">Título</label>
              <input className="form-input" autoFocus value={f.titulo} onChange={(e) => setF({ ...f, titulo: e.target.value })} placeholder="Digite o título" />
            </div>
            <div className="form-group">
              <label className="form-label">Horário</label>
              <input className="form-input" type="time" value={f.hora} onChange={(e) => setF({ ...f, hora: e.target.value })} />
            </div>
            <div className="modal-footer">
              <button className="btn btn-secondary" onClick={fechar}>Cancelar</button>
              <button className="btn btn-primary" onClick={salvar}>Adicionar</button>
            </div>
          </div>
        </div>
      )}
    </section>
  )
}

/* ---------- App ---------- */
export default function App() {
  const [logado, setLogado] = useState(() => !!localStorage.getItem('currentUser'))
  const [pagina, setPagina] = useState('inventario')
  const [products, setProducts] = useLS('products_v3', () => seed().products)
  const [hist, setHist] = useLS('historico_v3', () => seed().hist)
  const [toast, setToast] = useState(null)
  const [sair, setSair] = useState(false)
  const [perfil, setPerfil] = useState(() => {
    try { return JSON.parse(localStorage.getItem('perfil_v2')) || {} } catch { return {} }
  })

  const notify = (m, erro = false) => {
    setToast({ m, erro })
    clearTimeout(window.__toast)
    window.__toast = setTimeout(() => setToast(null), 3000)
  }
  const salvarPerfil = (dados) => {
    try {
      localStorage.setItem('perfil_v2', JSON.stringify(dados))
      setPerfil(dados)
      notify('Informações salvas com sucesso!')
    } catch {
      notify('Não foi possível salvar: imagem muito grande.', true)
    }
  }
  const mov = (p, tipo, q, origem) => ({
    id: uid(), tipo, nome: p.nome, modelo: p.modelo, cor: p.cor, tamanho: p.tamanho,
    quantidade: q, origem, data: hoje(), hora: new Date().toLocaleTimeString('pt-BR'),
  })
  const registrar = (lista) => setHist((h) => [...lista, ...h].slice(0, 300))

  const entrada = (f, origem) => {
    const i = products.findIndex((p) => (f.codigo && p.codigo === f.codigo) || chave(p) === chave(f))
    let p
    if (i >= 0) {
      p = { ...products[i], quantidade: products[i].quantidade + f.quantidade, minimo: f.minimo, data: hoje(), codigo: products[i].codigo || f.codigo }
      setProducts(products.map((x, j) => (j === i ? p : x)))
    } else {
      p = { ...f, id: uid(), data: hoje() }
      setProducts([...products, p])
    }
    registrar([mov(p, 'entrada', f.quantidade, origem)])
  }
  const retirar = (p, q) => {
    if (!(q > 0)) return notify('Digite uma quantidade válida', true)
    if (q > p.quantidade) return notify('Quantidade maior que a disponível', true)
    setProducts(products.map((x) => (x.id === p.id ? { ...x, quantidade: x.quantidade - q } : x)))
    registrar([mov(p, 'saida', q, 'Retirada')])
    notify(`${q} unidade(s) retirada(s)`)
  }
  const ajustar = (lista) => {
    const alvo = Object.fromEntries(lista.map(({ p, contado }) => [p.id, contado]))
    setProducts(products.map((x) => (x.id in alvo ? { ...x, quantidade: alvo[x.id] } : x)))
    registrar(lista.map(({ p, contado }) => mov(p, 'ajuste', contado - p.quantidade, 'Conferência de inventário')))
    notify(`${lista.length} ajuste(s) aplicado(s) e registrado(s) no histórico`)
  }

  const nav = [['agendamento', 'Agendamento', 'M19 4h-1V2h-2v2H8V2H6v2H5c-1.11 0-1.99.9-1.99 2L3 20c0 1.1.89 2 2 2h14c1.1 0 2-.9 2-2V6c0-1.1-.9-2-2-2zm0 16H5V10h14v10z'],
    ['dashboard', 'Dashboard', 'M3 13h8V3H3v10zm0 8h8v-6H3v6zm10 0h8V11h-8v10zm0-18v6h8V3h-8z'],
    ['inventario', 'Inventário', 'M20 2H4c-1 0-2 .9-2 2v3.01c0 .72.43 1.34 1 1.69V20c0 1.1 1.1 2 2 2h14c.9 0 2-.9 2-2V8.7c.57-.35 1-.97 1-1.69V4c0-1.1-1-2-2-2zm-5 12H9v-2h6v2z']]
  const icone = (d) => <svg viewBox="0 0 24 24"><path d={d} /></svg>

  return (
    <>
      {!logado ? (
        <Login onOk={() => { localStorage.setItem('currentUser', USUARIO); setLogado(true) }} notify={notify} />
      ) : (
        <div className="app-container active">
          <aside className="sidebar">
            <Avatar foto={perfil.foto} onClick={() => setPagina('perfil')} />
            <nav style={{ flex: 1 }}>
              {nav.map(([id, rot, d]) => (
                <button key={id} className={'nav-button' + (pagina === id ? ' active' : '')} onClick={() => setPagina(id)}>{icone(d)}<span>{rot}</span></button>
              ))}
            </nav>
            <button className={'nav-button privacy' + (pagina === 'politica' ? ' active' : '')} onClick={() => setPagina('politica')}>
              {icone('M14 2H6c-1.1 0-1.99.9-1.99 2L4 20c0 1.1.89 2 1.99 2H18c1.1 0 2-.9 2-2V8l-6-6z')}<span>Política de Privacidade</span>
            </button>
            <button className="nav-button logout-button" onClick={() => setSair(true)}>
              {icone('M17 7l-1.41 1.41L18.17 11H8v2h10.17l-2.58 2.58L17 17l5-5zM4 5h8V3H4c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h8v-2H4V5z')}<span>Sair</span>
            </button>
          </aside>
          <main className="main-content">
            {pagina === 'dashboard' && <Dashboard products={products} hist={hist} notify={notify} />}
            {pagina === 'inventario' && <Inventario products={products} entrada={entrada} retirar={retirar} ajustar={ajustar} notify={notify} />}
            {pagina === 'politica' && <section className="section active"><h1>Política de Privacidade</h1></section>}
            {pagina === 'perfil' && <Perfil perfil={perfil} salvar={salvarPerfil} notify={notify} />}
            {pagina === 'agendamento' && <Agendamento notify={notify} />}
          </main>
        </div>
      )}

      {sair && (
        <div id="confirmOverlay" className="confirm-show" onClick={(e) => e.target === e.currentTarget && setSair(false)}>
          <div className="confirm-box">
            <p>Deseja sair do sistema?</p>
            <div className="confirm-buttons">
              <button className="btn btn-secondary" onClick={() => setSair(false)}>Cancelar</button>
              <button className="btn btn-danger" onClick={() => { localStorage.removeItem('currentUser'); setSair(false); setLogado(false) }}>Confirmar</button>
            </div>
          </div>
        </div>
      )}
      {toast && <div className={'toast-notification toast-show ' + (toast.erro ? 'toast-error' : 'toast-success')}>{toast.m}</div>}
    </>
  )
}