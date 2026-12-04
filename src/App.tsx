import { useEffect, useState } from 'react'
import {
  LayoutDashboard, ShoppingCart, Users, Package, Boxes, Factory, WalletCards,
  BriefcaseBusiness, ChartNoAxesCombined, Settings, Search, Menu, Download,
  Upload, Bell, Plus, Pencil, Trash2, X, AlertTriangle, CheckCircle2,
  TrendingUp, ChevronDown, MoreHorizontal, CalendarDays,
  ArrowUpRight, ArrowDownRight, Clock3
} from 'lucide-react'
import {
  Area, AreaChart, CartesianGrid, Cell, Pie, PieChart,
  ResponsiveContainer, Tooltip, XAxis, YAxis
} from 'recharts'
import * as XLSX from 'xlsx'
import jsPDF from 'jspdf'
import autoTable from 'jspdf-autotable'
import './App.css'

type ModuleName = 'Dashboard' | 'Ventas' | 'Clientes' | 'Productos' | 'Inventario' | 'Producción' | 'Costos y gastos' | 'Nómina' | 'Reportes' | 'Configuración'
type Sale = { id:string; folio:string; date:string; customer:string; phone:string; product:string; quantity:number; price:number; discount:number; advance:number; payment:string; status:string; delivery:string }
type Client = { id:string; name:string; phone:string; email:string; address:string; date:string; total:number; balance:number }
type Product = { id:string; name:string; type:string; price:number; cost:number; active:boolean }
type Material = { id:string; name:string; category:string; unit:string; quantity:number; price:number; minimum:number; supplier:string }
type Order = { id:string; folio:string; date:string; product:string; quantity:number; customer:string; labor:number; materialCost:number; status:string }
type Expense = { id:string; concept:string; category:string; date:string; amount:number; kind:string }
type Employee = { id:string; name:string; role:string; weekly:number; active:boolean }

const navItems: { name:ModuleName; icon:any }[] = [
  { name:'Dashboard', icon:LayoutDashboard }, { name:'Ventas', icon:ShoppingCart },
  { name:'Clientes', icon:Users }, { name:'Productos', icon:Package },
  { name:'Inventario', icon:Boxes }, { name:'Producción', icon:Factory },
  { name:'Costos y gastos', icon:WalletCards }, { name:'Nómina', icon:BriefcaseBusiness },
  { name:'Reportes', icon:ChartNoAxesCombined }, { name:'Configuración', icon:Settings },
]

const initialSales: Sale[] = [
  { id:'1', folio:'VEN-1001', date:'2026-11-28', customer:'María González', phone:'81 5555 1010', product:'Base matrimonial', quantity:1, price:1500, discount:0, advance:1000, payment:'Transferencia', status:'Parcial', delivery:'2026-12-05' },
  { id:'2', folio:'VEN-1002', date:'2026-11-30', customer:'Carlos Ruiz', phone:'81 5555 2020', product:'Base individual', quantity:2, price:1000, discount:100, advance:1900, payment:'Efectivo', status:'Pagado', delivery:'2026-12-03' },
  { id:'3', folio:'VEN-1003', date:'2026-12-01', customer:'Ana Martínez', phone:'81 5555 3030', product:'Base matrimonial', quantity:1, price:1500, discount:0, advance:0, payment:'Transferencia', status:'Pendiente', delivery:'2026-12-08' },
  { id:'4', folio:'VEN-1004', date:'2026-12-02', customer:'José Hernández', phone:'81 5555 4040', product:'Base individual', quantity:3, price:1000, discount:150, advance:2850, payment:'Tarjeta', status:'Pagado', delivery:'2026-12-10' },
]
const initialClients: Client[] = [
  { id:'1', name:'María González', phone:'81 5555 1010', email:'maria@example.com', address:'Monterrey, NL', date:'2026-10-12', total:1500, balance:500 },
  { id:'2', name:'Carlos Ruiz', phone:'81 5555 2020', email:'carlos@example.com', address:'Guadalupe, NL', date:'2026-09-22', total:1900, balance:0 },
  { id:'3', name:'Ana Martínez', phone:'81 5555 3030', email:'ana@example.com', address:'San Nicolás, NL', date:'2026-11-18', total:1500, balance:1500 },
]
const initialProducts: Product[] = [
  { id:'1', name:'Base individual', type:'Individual', price:1000, cost:690, active:true },
  { id:'2', name:'Base matrimonial', type:'Matrimonial', price:1500, cost:1075, active:true },
]
const initialMaterials: Material[] = [
  { id:'1', name:'Tablero MDF 15mm', category:'Tableros', unit:'Pieza', quantity:18, price:420, minimum:5, supplier:'Maderería Norte' },
  { id:'2', name:'Tablero MDF 18mm', category:'Tableros', unit:'Pieza', quantity:4, price:480, minimum:6, supplier:'Maderería Norte' },
  { id:'3', name:'Pino cepillado', category:'Madera maciza', unit:'Pieza', quantity:32, price:135, minimum:10, supplier:'Forestales del Norte' },
  { id:'4', name:'Pegamento blanco', category:'Adhesivos', unit:'Litro', quantity:8, price:85, minimum:10, supplier:'Insumos Industrial' },
  { id:'5', name:'Tornillo 1½"', category:'Fijaciones', unit:'Caja', quantity:12, price:140, minimum:4, supplier:'Fijaciones León' },
]
const initialOrders: Order[] = [
  { id:'1', folio:'OT-1001', date:'2026-12-01', product:'Base matrimonial', quantity:2, customer:'María González', labor:400, materialCost:2150, status:'En producción' },
  { id:'2', folio:'OT-1002', date:'2026-12-02', product:'Base individual', quantity:3, customer:'José Hernández', labor:500, materialCost:2070, status:'Pendiente' },
  { id:'3', folio:'OT-1003', date:'2026-11-29', product:'Base matrimonial', quantity:1, customer:'Ana Martínez', labor:200, materialCost:1075, status:'Terminada' },
]
const initialExpenses: Expense[] = [
  { id:'1', concept:'Pago de luz', category:'Electricidad', date:'2026-12-01', amount:1450, kind:'Fijo' },
  { id:'2', concept:'Gasolina entregas', category:'Transporte', date:'2026-12-02', amount:680, kind:'Variable' },
  { id:'3', concept:'Internet mensual', category:'Internet', date:'2026-11-30', amount:599, kind:'Fijo' },
]
const initialEmployees: Employee[] = [
  { id:'1', name:'Víctor', role:'Producción', weekly:5000, active:true },
  { id:'2', name:'Emmanuel', role:'Armado', weekly:4000, active:true },
  { id:'3', name:'Brayan', role:'Acabados', weekly:3500, active:true },
]

function useSessionState<T>(key:string, initial:T) {
  const [value,setValue] = useState<T>(() => {
    try { const saved = sessionStorage.getItem(key); return saved ? JSON.parse(saved) : initial } catch { return initial }
  })
  useEffect(() => { sessionStorage.setItem(key, JSON.stringify(value)) }, [key,value])
  return [value,setValue] as const
}

function money(value:number) {
  return new Intl.NumberFormat('es-MX',{style:'currency',currency:'MXN',maximumFractionDigits:0}).format(value)
}

function App() {
  const [module,setModule] = useState<ModuleName>('Dashboard')
  const [sidebarOpen,setSidebarOpen] = useState(false)
  const [sales,setSales] = useSessionState<Sale[]>('espino-sales',initialSales)
  const [clients,setClients] = useSessionState<Client[]>('espino-clients',initialClients)
  const [products,setProducts] = useSessionState<Product[]>('espino-products',initialProducts)
  const [materials,setMaterials] = useSessionState<Material[]>('espino-materials',initialMaterials)
  const [orders,setOrders] = useSessionState<Order[]>('espino-orders',initialOrders)
  const [expenses,setExpenses] = useSessionState<Expense[]>('espino-expenses',initialExpenses)
  const [employees,setEmployees] = useSessionState<Employee[]>('espino-employees',initialEmployees)
  const [company,setCompany] = useSessionState('espino-company','Fábrica de Muebles Espino')
  const [search,setSearch] = useState('')
  const [toast,setToast] = useState('')

  const notify=(message:string)=>{ setToast(message); setTimeout(()=>setToast(''),2600) }
  const totalSales=sales.reduce((s,x)=>s+x.quantity*x.price-x.discount,0)
  const monthSales=sales.filter(x=>x.date.startsWith('2026-12')).reduce((s,x)=>s+x.quantity*x.price-x.discount,0)
  const costs=products.reduce((s,p)=>s+p.cost,0)
  const expensesTotal=expenses.reduce((s,x)=>s+x.amount,0)
  const pending=sales.filter(x=>x.status==='Pendiente'||x.status==='Parcial').reduce((s,x)=>s+(x.quantity*x.price-x.discount-x.advance),0)
  const pendingOrders=orders.filter(x=>x.status!== 'Terminada'&&x.status!=='Entregada').length

  function exportData() {
    const data={
      sales,clients,products,materials,orders,expenses,employees,company,
      exportedAt:new Date().toISOString()
    }
    const wb=XLSX.utils.book_new()
    Object.entries(data).forEach(([name,value])=>{
      if(Array.isArray(value)) XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(value),name.slice(0,31))
    })
    XLSX.writeFile(wb,'Espino_respaldo.xlsx')
    notify('Respaldo Excel generado')
  }

  function importData(e:React.ChangeEvent<HTMLInputElement>) {
    const file=e.target.files?.[0]
    if(!file)return
    const reader=new FileReader()
    reader.onload=(event)=>{
      try{
        const wb=XLSX.read(event.target?.result,{type:'array'})
        const sheets:Record<string,any[]>={}
        wb.SheetNames.forEach(n=>{ sheets[n]=XLSX.utils.sheet_to_json(wb.Sheets[n]) })
        if(sheets.sales)setSales(sheets.sales as Sale[])
        if(sheets.clients)setClients(sheets.clients as Client[])
        if(sheets.products)setProducts(sheets.products as Product[])
        if(sheets.materials)setMaterials(sheets.materials as Material[])
        if(sheets.orders)setOrders(sheets.orders as Order[])
        if(sheets.expenses)setExpenses(sheets.expenses as Expense[])
        if(sheets.employees)setEmployees(sheets.employees as Employee[])
        notify('Información importada correctamente')
      }catch{ notify('No fue posible importar el archivo') }
    }
    reader.readAsArrayBuffer(file)
  }

  function clearData() {
    if(!window.confirm('¿Eliminar todos los datos temporales de esta sesión? Esta acción no se puede deshacer.'))return
    ;[ 'espino-sales','espino-clients','espino-products','espino-materials','espino-orders','espino-expenses','espino-employees','espino-company'].forEach(k=>sessionStorage.removeItem(k))
    setSales([]);setClients([]);setProducts([]);setMaterials([]);setOrders([]);setExpenses([]);setEmployees([]);setCompany('Fábrica de Muebles Espino')
    notify('Datos temporales eliminados')
  }

  function exportPdf() {
    const doc=new jsPDF()
    doc.setFontSize(18);doc.text(company,14,18)
    doc.setFontSize(11);doc.text('Reporte general',14,27)
    autoTable(doc,{startY:35,head:[['Indicador','Valor']],body:[
      ['Ventas totales',money(totalSales)],['Ventas del mes',money(monthSales)],
      ['Gastos registrados',money(expensesTotal)],['Saldo pendiente',money(pending)],
      ['Órdenes pendientes',String(pendingOrders)]
    ]})
    doc.save('Reporte_Espino.pdf');notify('Reporte PDF generado')
  }

  const metricCards=[
    { label:'Ventas totales', value:money(totalSales), note:'+18.2% vs. mes anterior', positive:true, icon:ShoppingCart, color:'brown' },
    { label:'Ventas del mes', value:money(monthSales), note:'4 ventas registradas', positive:true, icon:CalendarDays, color:'green' },
    { label:'Utilidad estimada', value:money(totalSales-costs-expensesTotal), note:'Después de costos', positive:true, icon:TrendingUp, color:'blue' },
    { label:'Gastos registrados', value:money(expensesTotal), note:'Mes actual', positive:false, icon:WalletCards, color:'red' },
  ]

  const monthly=[
    {name:'Jul',ventas:18200,gastos:12500,utilidad:5700},{name:'Ago',ventas:22400,gastos:13900,utilidad:8500},
    {name:'Sep',ventas:19800,gastos:13200,utilidad:6600},{name:'Oct',ventas:26800,gastos:15100,utilidad:11700},
    {name:'Nov',ventas:24600,gastos:14800,utilidad:9800},{name:'Dic',ventas:monthSales,gastos:expensesTotal,utilidad:monthSales-expensesTotal},
  ]

  const renderDashboard=()=>(
    <div className="page">
      <div className="page-heading">
        <div><p className="eyebrow">Resumen general</p><h1>Buen día, bienvenido</h1></div>
        <button className="primary" onClick={()=>setModule('Ventas')}><Plus size={17}/>Nueva venta</button>
      </div>
      <div className="metric-grid">
        {metricCards.map((m)=>{
          const Icon=m.icon
          return <article className="metric-card" key={m.label}>
            <div className={`metric-icon ${m.color}`}><Icon size={20}/></div>
            <div className="metric-main"><p>{m.label}</p><h2>{m.value}</h2></div>
            <div className={m.positive?'metric-note positive':'metric-note negative'}>
              {m.positive?<ArrowUpRight size={14}/>:<ArrowDownRight size={14}/>} {m.note}
            </div>
          </article>
        })}
      </div>
      <div className="dashboard-grid">
        <section className="panel chart-panel">
          <div className="panel-head"><div><p className="eyebrow">Comportamiento</p><h3>Ventas mensuales</h3></div><button className="period">Últimos 6 meses <ChevronDown size={14}/></button></div>
          <ResponsiveContainer width="100%" height={280}>
            <AreaChart data={monthly} margin={{top:15,right:5,left:-18,bottom:0}}>
              <defs><linearGradient id="colorSales" x1="0" y1="0" x2="0" y2="1"><stop offset="5%" stopColor="#9a6a45" stopOpacity={0.28}/><stop offset="95%" stopColor="#9a6a45" stopOpacity={0}/></linearGradient></defs>
              <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#eee9e4"/>
              <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill:'#8a8179',fontSize:12}}/>
              <YAxis axisLine={false} tickLine={false} tick={{fill:'#8a8179',fontSize:12}}/>
              <Tooltip formatter={(v)=>money(Number(v ?? 0))} contentStyle={{border:'1px solid #eee',borderRadius:10,boxShadow:'0 8px 24px rgba(0,0,0,.08)'}}/>
              <Area type="monotone" dataKey="ventas" stroke="#7d5030" strokeWidth={2.5} fill="url(#colorSales)" name="Ventas"/>
              <Area type="monotone" dataKey="gastos" stroke="#b5aaa0" strokeWidth={2} fill="transparent" name="Gastos"/>
            </AreaChart>
          </ResponsiveContainer>
        </section>
        <section className="panel product-panel">
          <div className="panel-head"><div><p className="eyebrow">Producto vendido</p><h3>Ventas por tipo</h3></div><MoreHorizontal size={20}/></div>
          <div className="pie-wrap">
            <ResponsiveContainer width="55%" height={210}>
              <PieChart><Pie data={[
                {name:'Individual',value:sales.filter(x=>x.product.toLowerCase().includes('individual')).reduce((s,x)=>s+x.quantity,0)},
                {name:'Matrimonial',value:sales.filter(x=>x.product.toLowerCase().includes('matrimonial')).reduce((s,x)=>s+x.quantity,0)}
              ]} innerRadius={58} outerRadius={82} paddingAngle={4} dataKey="value">
                <Cell fill="#6e4a31"/><Cell fill="#c69b73"/>
              </Pie></PieChart>
            </ResponsiveContainer>
            <div className="pie-legend"><div><span className="dot brown-dot"/>Individual <strong>{sales.filter(x=>x.product.toLowerCase().includes('individual')).reduce((s,x)=>s+x.quantity,0)}</strong></div><div><span className="dot tan-dot"/>Matrimonial <strong>{sales.filter(x=>x.product.toLowerCase().includes('matrimonial')).reduce((s,x)=>s+x.quantity,0)}</strong></div></div>
          </div>
        </section>
      </div>
      <div className="bottom-grid">
        <section className="panel recent-panel">
          <div className="panel-head"><div><p className="eyebrow">Actividad</p><h3>Ventas recientes</h3></div><button className="text-button" onClick={()=>setModule('Ventas')}>Ver todas</button></div>
          <DataTable compact columns={[
            ['Folio','folio'],['Cliente','customer'],['Producto','product'],['Total',(r:Sale)=>money(r.quantity*r.price-r.discount)],['Estado','status']
          ]} rows={sales.slice(0,4)} />
        </section>
        <section className="panel stock-panel">
          <div className="panel-head"><div><p className="eyebrow">Inventario</p><h3>Alertas de stock</h3></div><span className="badge amber">{materials.filter(m=>m.quantity<=m.minimum).length} alertas</span></div>
          {materials.filter(m=>m.quantity<=m.minimum).slice(0,3).map(m=><div className="stock-row" key={m.id}><div className="stock-name"><div className="stock-icon"><Boxes size={16}/></div><div><strong>{m.name}</strong><span>{m.category}</span></div></div><div className="stock-amount"><strong>{m.quantity} {m.unit}</strong><span>Mín. {m.minimum}</span></div></div>)}
        </section>
      </div>
    </div>
  )

  function DataTable({rows,columns,compact=false,onEdit,onDelete}:{rows:any[];columns:[string,string|((r:any)=>any)][];compact?:boolean;onEdit?:(r:any)=>void;onDelete?:(r:any)=>void}) {
    return <div className="table-wrap"><table className={compact?'compact-table':''}><thead><tr>{columns.map((c,i)=><th key={i}>{c[0]}</th>)}{onEdit&&<th>Acciones</th>}</tr></thead><tbody>
      {rows.length===0?<tr><td colSpan={columns.length+(onEdit?1:0)} className="empty">No hay registros para mostrar</td></tr>:rows.map((r,i)=><tr key={r.id||i}>
        {columns.map((c,j)=><td key={j}>{typeof c[1]==='function'?c[1](r):r[c[1]]}</td>)}
        {onEdit&&<td><div className="actions"><button onClick={()=>onEdit(r)} title="Editar"><Pencil size={15}/></button><button className="delete" onClick={()=>onDelete?.(r)} title="Eliminar"><Trash2 size={15}/></button></div></td>}
      </tr>)}
    </tbody></table></div>
  }

  function SalesPage(){
    const [editing,setEditing]=useState<Sale|null>(null)
    const [open,setOpen]=useState(false)
    const [status,setStatus]=useState('Todos')
    const filtered=sales.filter(s=>(status==='Todos'||s.status===status)&&(s.customer.toLowerCase().includes(search.toLowerCase())||s.folio.toLowerCase().includes(search.toLowerCase())))
    const save=(e:React.FormEvent<HTMLFormElement>)=>{
      e.preventDefault();const f=new FormData(e.currentTarget);const quantity=Number(f.get('quantity'));const price=Number(f.get('price'));const discount=Number(f.get('discount'));const advance=Number(f.get('advance'))
      const record:Sale={id:editing?.id||String(Date.now()),folio:editing?.folio||`VEN-${1000+sales.length+1}`,date:String(f.get('date')),customer:String(f.get('customer')),phone:String(f.get('phone')),product:String(f.get('product')),quantity,price,discount,advance,payment:String(f.get('payment')),status:String(f.get('status')),delivery:String(f.get('delivery'))}
      if(editing)setSales(sales.map(x=>x.id===editing.id?record:x));else setSales([record,...sales])
      setOpen(false);setEditing(null);notify(editing?'Venta actualizada':'Venta registrada')
    }
    const remove=(r:Sale)=>{if(window.confirm(`¿Eliminar la venta ${r.folio}?`)){setSales(sales.filter(x=>x.id!==r.id));notify('Venta eliminada')}}
    return <GenericPage title="Ventas" subtitle="Control de operaciones comerciales" action="Nueva venta" onAdd={()=>{setEditing(null);setOpen(true)}} extra={
      <div className="filterbar"><div className="segment">{['Todos','Pagado','Parcial','Pendiente'].map(x=><button className={status===x?'active':''} onClick={()=>setStatus(x)} key={x}>{x}</button>)}</div></div>
    }>
      <DataTable rows={filtered} onEdit={(r)=>{setEditing(r);setOpen(true)}} onDelete={remove} columns={[
        ['Folio','folio'],['Fecha','date'],['Cliente','customer'],['Producto','product'],['Cantidad','quantity'],['Total',(r:Sale)=>money(r.quantity*r.price-r.discount)],['Saldo',(r:Sale)=>money(Math.max(0,r.quantity*r.price-r.discount-r.advance))],['Estado',(r:Sale)=><span className={`badge ${r.status==='Pagado'?'green':r.status==='Parcial'?'amber':'red'}`}>{r.status}</span>]
      ]}/>
      {open&&<Modal title={editing?'Editar venta':'Registrar venta'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid">
        <Field label="Cliente" name="customer" defaultValue={editing?.customer} required/><Field label="Teléfono" name="phone" defaultValue={editing?.phone}/>
        <Field label="Fecha" name="date" type="date" defaultValue={editing?.date||new Date().toISOString().slice(0,10)} required/>
        <Field label="Fecha de entrega" name="delivery" type="date" defaultValue={editing?.delivery}/>
        <Select label="Producto" name="product" defaultValue={editing?.product||'Base individual'} options={['Base individual','Base matrimonial']}/>
        <Field label="Cantidad" name="quantity" type="number" defaultValue={editing?.quantity||1} required/>
        <Field label="Precio unitario" name="price" type="number" defaultValue={editing?.price||1000} required/>
        <Field label="Descuento" name="discount" type="number" defaultValue={editing?.discount||0}/>
        <Field label="Anticipo" name="advance" type="number" defaultValue={editing?.advance||0}/>
        <Select label="Método de pago" name="payment" defaultValue={editing?.payment||'Efectivo'} options={['Efectivo','Tarjeta','Transferencia','Crédito']}/>
        <Select label="Estado" name="status" defaultValue={editing?.status||'Pendiente'} options={['Pagado','Parcial','Pendiente']}/>
        <div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary" type="submit">Guardar venta</button></div>
      </form></Modal>}
    </GenericPage>
  }

  function ClientsPage(){
    const [editing,setEditing]=useState<Client|null>(null);const [open,setOpen]=useState(false)
    const filtered=clients.filter(c=>c.name.toLowerCase().includes(search.toLowerCase())||c.phone.includes(search))
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),name:String(f.get('name')),phone:String(f.get('phone')),email:String(f.get('email')),address:String(f.get('address')),date:editing?.date||new Date().toISOString().slice(0,10),total:Number(f.get('total')),balance:Number(f.get('balance'))};editing?setClients(clients.map(x=>x.id===r.id?r:x)):setClients([r,...clients]);setOpen(false);setEditing(null);notify(editing?'Cliente actualizado':'Cliente registrado')}
    return <GenericPage title="Clientes" subtitle="Directorio y cuentas por cobrar" action="Nuevo cliente" onAdd={()=>{setEditing(null);setOpen(true)}}><DataTable rows={filtered} onEdit={(r)=>{setEditing(r);setOpen(true)}} onDelete={(r)=>{if(window.confirm(`¿Eliminar a ${r.name}?`)){setClients(clients.filter(x=>x.id!==r.id));notify('Cliente eliminado')}}} columns={[['ID',(r:Client)=>`CLI-${r.id.padStart(4,'0')}`],['Nombre','name'],['Teléfono','phone'],['Correo','email'],['Total comprado',(r:Client)=>money(r.total)],['Adeudo',(r:Client)=><strong className={r.balance?'text-red':''}>{money(r.balance)}</strong>],['Registro','date']]}/>{open&&<Modal title={editing?'Editar cliente':'Nuevo cliente'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Nombre completo" name="name" defaultValue={editing?.name} required/><Field label="Teléfono" name="phone" defaultValue={editing?.phone} required/><Field label="Correo electrónico" name="email" type="email" defaultValue={editing?.email}/><Field label="Dirección" name="address" defaultValue={editing?.address}/><Field label="Total comprado" name="total" type="number" defaultValue={editing?.total||0}/><Field label="Adeudo pendiente" name="balance" type="number" defaultValue={editing?.balance||0}/><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar cliente</button></div></form></Modal>}</GenericPage>
  }

  const moduleContent=()=>{
    if(module==='Dashboard')return renderDashboard()
    if(module==='Ventas')return <SalesPage/>
    if(module==='Clientes')return <ClientsPage/>
    if(module==='Productos')return <ProductsPage/>
    if(module==='Inventario')return <InventoryPage/>
    if(module==='Producción')return <ProductionPage/>
    if(module==='Costos y gastos')return <ExpensesPage/>
    if(module==='Nómina')return <PayrollPage/>
    if(module==='Reportes')return <ReportsPage/>
    return <ConfigurationPage/>
  }

  function ProductsPage(){
    const [editing,setEditing]=useState<Product|null>(null);const [open,setOpen]=useState(false)
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),name:String(f.get('name')),type:String(f.get('type')),price:Number(f.get('price')),cost:Number(f.get('cost')),active:f.get('active')==='on'};editing?setProducts(products.map(x=>x.id===r.id?r:x)):setProducts([...products,r]);setOpen(false);notify(editing?'Producto actualizado':'Producto agregado')}
    return <GenericPage title="Productos" subtitle="Catálogo y parámetros de venta" action="Nuevo producto" onAdd={()=>{setEditing(null);setOpen(true)}}>
      <div className="product-cards">{products.map(p=><article className="product-card" key={p.id}><div className="product-art"><Package size={34}/></div><div className="product-info"><span className={`badge ${p.active?'green':'gray'}`}>{p.active?'Activo':'Inactivo'}</span><h3>{p.name}</h3><p>{p.type}</p><div className="product-values"><div><span>Precio</span><strong>{money(p.price)}</strong></div><div><span>Costo</span><strong>{money(p.cost)}</strong></div><div><span>Margen</span><strong>{p.price?Math.round((p.price-p.cost)/p.price*100):0}%</strong></div></div><div className="card-actions"><button onClick={()=>{setEditing(p);setOpen(true)}}><Pencil size={15}/>Editar</button><button className="delete" onClick={()=>{if(window.confirm(`¿Eliminar ${p.name}?`))setProducts(products.filter(x=>x.id!==p.id))}}><Trash2 size={15}/></button></div></div></article>)}</div>
      {open&&<Modal title={editing?'Editar producto':'Nuevo producto'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Nombre" name="name" defaultValue={editing?.name} required/><Select label="Tipo" name="type" defaultValue={editing?.type||'Individual'} options={['Individual','Matrimonial','Personalizado']}/><Field label="Precio de venta" name="price" type="number" defaultValue={editing?.price||1000} required/><Field label="Costo unitario" name="cost" type="number" defaultValue={editing?.cost||690} required/><label className="check-field"><input type="checkbox" name="active" defaultChecked={editing?.active!==false}/>Producto activo</label><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar</button></div></form></Modal>}
    </GenericPage>
  }

  function InventoryPage(){
    const [editing,setEditing]=useState<Material|null>(null);const [open,setOpen]=useState(false)
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),name:String(f.get('name')),category:String(f.get('category')),unit:String(f.get('unit')),quantity:Number(f.get('quantity')),price:Number(f.get('price')),minimum:Number(f.get('minimum')),supplier:String(f.get('supplier'))};editing?setMaterials(materials.map(x=>x.id===r.id?r:x)):setMaterials([...materials,r]);setOpen(false);notify(editing?'Material actualizado':'Material agregado')}
    return <GenericPage title="Inventario" subtitle="Existencias y movimientos de materiales" action="Nuevo material" onAdd={()=>{setEditing(null);setOpen(true)}}><DataTable rows={materials.filter(m=>m.name.toLowerCase().includes(search.toLowerCase()))} onEdit={(r)=>{setEditing(r);setOpen(true)}} onDelete={(r)=>{if(window.confirm(`¿Eliminar ${r.name}?`))setMaterials(materials.filter(x=>x.id!==r.id))}} columns={[['Material','name'],['Categoría','category'],['Unidad','unit'],['Disponible',(r:Material)=><span className={r.quantity<=r.minimum?'text-red':'text-green'}>{r.quantity}</span>],['Precio unitario',(r:Material)=>money(r.price)],['Valor total',(r:Material)=>money(r.quantity*r.price)],['Stock mínimo','minimum'],['Proveedor','supplier']]}/>{open&&<Modal title={editing?'Editar material':'Nuevo material'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Nombre" name="name" defaultValue={editing?.name} required/><Select label="Categoría" name="category" defaultValue={editing?.category||'Tableros'} options={['Tableros','Madera maciza','Adhesivos','Fijaciones','Herrajes','Acabados','Consumibles y otros']}/><Select label="Unidad" name="unit" defaultValue={editing?.unit||'Pieza'} options={['Pieza','Litro','Metro','Kilogramo','Caja','Paquete']}/><Field label="Cantidad disponible" name="quantity" type="number" defaultValue={editing?.quantity||0} required/><Field label="Precio unitario" name="price" type="number" defaultValue={editing?.price||0} required/><Field label="Stock mínimo" name="minimum" type="number" defaultValue={editing?.minimum||0}/><Field label="Proveedor" name="supplier" defaultValue={editing?.supplier}/><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar</button></div></form></Modal>}</GenericPage>
  }

  function ProductionPage(){
    const [editing,setEditing]=useState<Order|null>(null);const [open,setOpen]=useState(false)
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),folio:editing?.folio||`OT-${1000+orders.length+1}`,date:String(f.get('date')),product:String(f.get('product')),quantity:Number(f.get('quantity')),customer:String(f.get('customer')),labor:Number(f.get('labor')),materialCost:Number(f.get('materialCost')),status:String(f.get('status'))};editing?setOrders(orders.map(x=>x.id===r.id?r:x)):setOrders([r,...orders]);setOpen(false);notify(editing?'Orden actualizada':'Orden creada')}
    const statuses=['Pendiente','En producción','Terminada','Entregada','Cancelada']
    return <GenericPage title="Producción" subtitle="Órdenes de trabajo y seguimiento" action="Nueva orden" onAdd={()=>{setEditing(null);setOpen(true)}} extra={<div className="segment"><button className="active">Lista</button><button>Kanban</button></div>}>
      <div className="kanban">{statuses.map(status=><section className="kanban-column" key={status}><div className="kanban-head"><span>{status}</span><b>{orders.filter(o=>o.status===status).length}</b></div>{orders.filter(o=>o.status===status).map(o=><article className="kanban-card" key={o.id}><div><span>{o.folio}</span><button onClick={()=>{setEditing(o);setOpen(true)}}><Pencil size={14}/></button></div><h4>{o.product}</h4><p>{o.quantity} unidad{o.quantity!==1?'es':''} · {o.customer}</p><footer><span><Clock3 size={13}/>{o.date}</span><strong>{money(o.labor+o.materialCost)}</strong></footer></article>)}</section>)}</div>
      {open&&<Modal title={editing?'Editar orden':'Nueva orden'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Fecha" name="date" type="date" defaultValue={editing?.date||new Date().toISOString().slice(0,10)} required/><Select label="Producto" name="product" defaultValue={editing?.product||'Base individual'} options={['Base individual','Base matrimonial']}/><Field label="Cantidad" name="quantity" type="number" defaultValue={editing?.quantity||1} required/><Field label="Cliente" name="customer" defaultValue={editing?.customer}/><Field label="Mano de obra" name="labor" type="number" defaultValue={editing?.labor||0}/><Field label="Costo de materiales" name="materialCost" type="number" defaultValue={editing?.materialCost||0}/><Select label="Estado" name="status" defaultValue={editing?.status||'Pendiente'} options={statuses}/><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar</button></div></form></Modal>}
    </GenericPage>
  }

  function ExpensesPage(){
    const [editing,setEditing]=useState<Expense|null>(null);const [open,setOpen]=useState(false)
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),concept:String(f.get('concept')),category:String(f.get('category')),date:String(f.get('date')),amount:Number(f.get('amount')),kind:String(f.get('kind'))};editing?setExpenses(expenses.map(x=>x.id===r.id?r:x)):setExpenses([r,...expenses]);setOpen(false);notify(editing?'Gasto actualizado':'Gasto registrado')}
    return <GenericPage title="Costos y gastos" subtitle="Finanzas operativas y costeo" action="Registrar gasto" onAdd={()=>{setEditing(null);setOpen(true)}}><DataTable rows={expenses} onEdit={(r)=>{setEditing(r);setOpen(true)}} onDelete={(r)=>{if(window.confirm('¿Eliminar este gasto?'))setExpenses(expenses.filter(x=>x.id!==r.id))}} columns={[['Concepto','concept'],['Categoría','category'],['Fecha','date'],['Importe',(r:Expense)=>money(r.amount)],['Tipo','kind']]}/>{open&&<Modal title={editing?'Editar gasto':'Registrar gasto'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Concepto" name="concept" defaultValue={editing?.concept} required/><Select label="Categoría" name="category" defaultValue={editing?.category||'Otros'} options={['Materia prima','Materia prima indirecta','Mano de obra','Electricidad','Agua','Internet','Mantenimiento','Transporte','Otros gastos']}/><Field label="Fecha" name="date" type="date" defaultValue={editing?.date||new Date().toISOString().slice(0,10)} required/><Field label="Importe" name="amount" type="number" defaultValue={editing?.amount||0} required/><Select label="Tipo" name="kind" defaultValue={editing?.kind||'Variable'} options={['Fijo','Variable']}/><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar</button></div></form></Modal>}</GenericPage>
  }

  function PayrollPage(){
    const [editing,setEditing]=useState<Employee|null>(null);const [open,setOpen]=useState(false)
    const save=(e:React.FormEvent<HTMLFormElement>)=>{e.preventDefault();const f=new FormData(e.currentTarget);const r={id:editing?.id||String(Date.now()),name:String(f.get('name')),role:String(f.get('role')),weekly:Number(f.get('weekly')),active:f.get('active')==='on'};editing?setEmployees(employees.map(x=>x.id===r.id?r:x)):setEmployees([...employees,r]);setOpen(false);notify(editing?'Trabajador actualizado':'Trabajador agregado')}
    return <GenericPage title="Nómina" subtitle="Trabajadores y costo semanal de mano de obra" action="Nuevo trabajador" onAdd={()=>{setEditing(null);setOpen(true)}}><div className="summary-strip"><div><span>Nómina semanal</span><strong>{money(employees.reduce((s,e)=>s+(e.active?e.weekly:0),0))}</strong></div><div><span>Trabajadores activos</span><strong>{employees.filter(e=>e.active).length}</strong></div><div><span>Promedio semanal</span><strong>{money(employees.length?employees.reduce((s,e)=>s+e.weekly,0)/employees.length:0)}</strong></div></div><DataTable rows={employees} onEdit={(r)=>{setEditing(r);setOpen(true)}} onDelete={(r)=>{if(window.confirm(`¿Eliminar a ${r.name}?`))setEmployees(employees.filter(x=>x.id!==r.id))}} columns={[['Trabajador','name'],['Área','role'],['Pago semanal',(r:Employee)=>money(r.weekly)],['Pago mensual',(r:Employee)=>money(r.weekly*4.33)],['Estado',(r:Employee)=><span className={`badge ${r.active?'green':'gray'}`}>{r.active?'Activo':'Inactivo'}</span>]]}/>{open&&<Modal title={editing?'Editar trabajador':'Nuevo trabajador'} onClose={()=>setOpen(false)}><form onSubmit={save} className="form-grid"><Field label="Nombre" name="name" defaultValue={editing?.name} required/><Field label="Área o puesto" name="role" defaultValue={editing?.role} required/><Field label="Pago semanal" name="weekly" type="number" defaultValue={editing?.weekly||0} required/><label className="check-field"><input type="checkbox" name="active" defaultChecked={editing?.active!==false}/>Activo</label><div className="form-actions"><button type="button" className="secondary" onClick={()=>setOpen(false)}>Cancelar</button><button className="primary">Guardar</button></div></form></Modal>}</GenericPage>
  }

  function ReportsPage(){
    return <GenericPage title="Reportes" subtitle="Indicadores y documentos para análisis" action="Exportar PDF" onAdd={exportPdf} extra={<button className="secondary" onClick={exportData}><Download size={16}/>Exportar Excel</button>}>
      <div className="report-grid"><article className="report-card"><div className="report-icon"><ChartNoAxesCombined/></div><h3>Reporte financiero</h3><p>Ventas, gastos y utilidad mensual.</p><button onClick={exportPdf}>Generar PDF</button></article><article className="report-card"><div className="report-icon"><ShoppingCart/></div><h3>Ventas por período</h3><p>Ventas diarias, semanales y mensuales.</p><button onClick={exportData}>Exportar datos</button></article><article className="report-card"><div className="report-icon"><Boxes/></div><h3>Inventario y movimientos</h3><p>Existencias, mínimos y valor del stock.</p><button onClick={exportData}>Exportar datos</button></article><article className="report-card"><div className="report-icon"><WalletCards/></div><h3>Cuentas pendientes</h3><p>Saldos y anticipos de clientes.</p><button onClick={exportPdf}>Generar PDF</button></article></div>
    </GenericPage>
  }

  function ConfigurationPage(){
    return <GenericPage title="Configuración" subtitle="Parámetros generales del sistema">
      <div className="settings-grid"><section className="panel settings-panel"><h3>Empresa</h3><div className="form-grid"><Field label="Nombre de la empresa" name="company" defaultValue={company}/><Field label="Moneda" name="currency" defaultValue="MXN"/><div className="form-actions"><button className="primary" onClick={()=>{const el=document.querySelector<HTMLInputElement>('input[name="company"]');if(el){setCompany(el.value);notify('Configuración guardada')}}}>Guardar cambios</button></div></div></section><section className="panel settings-panel"><h3>Datos temporales</h3><p className="muted">Los registros se conservan únicamente mientras la pestaña o sesión del navegador permanezca abierta. Exporta un respaldo antes de cerrar.</p><div className="settings-actions"><label className="secondary upload-btn"><Upload size={16}/>Importar Excel<input type="file" accept=".xlsx,.xls,.csv" onChange={importData}/></label><button className="secondary" onClick={exportData}><Download size={16}/>Exportar respaldo</button><button className="danger" onClick={clearData}><Trash2 size={16}/>Limpiar datos</button></div></section></div>
    </GenericPage>
  }

  function GenericPage({title,subtitle,action,onAdd,extra,children}:{title:string;subtitle:string;action?:string;onAdd?:()=>void;extra?:any;children:any}) {
    return <div className="page"><div className="page-heading"><div><p className="eyebrow">{subtitle}</p><h1>{title}</h1></div><div className="heading-actions">{extra}{action&&<button className="primary" onClick={onAdd}><Plus size={17}/>{action}</button>}</div></div>{children}</div>
  }

  function Field({label,name,type='text',defaultValue='',required=false}:{label:string;name:string;type?:string;defaultValue?:any;required?:boolean}) {
    return <label className="field"><span>{label}</span><input name={name} type={type} defaultValue={defaultValue} required={required}/></label>
  }
  function Select({label,name,defaultValue,options}:{label:string;name:string;defaultValue?:string;options:string[]}) {
    return <label className="field"><span>{label}</span><select name={name} defaultValue={defaultValue}>{options.map(o=><option key={o}>{o}</option>)}</select></label>
  }
  function Modal({title,onClose,children}:{title:string;onClose:()=>void;children:any}) {
    return <div className="modal-backdrop"><div className="modal"><div className="modal-head"><h3>{title}</h3><button onClick={onClose}><X size={19}/></button></div><div className="modal-body">{children}</div></div></div>
  }

  return (
    <div className="app-shell">
      <aside className={`sidebar ${sidebarOpen?'open':''}`}>
        <div className="brand"><div className="brand-mark">E</div><div><strong>{company}</strong><span>Administración</span></div></div>
        <nav>{navItems.map(item=>{const Icon=item.icon;return <button key={item.name} className={module===item.name?'active':''} onClick={()=>{setModule(item.name);setSidebarOpen(false)}}><Icon size={18}/><span>{item.name}</span></button>})}</nav>
        <div className="storage-card"><div><AlertTriangle size={16}/><strong>Almacenamiento temporal</strong></div><p>Exporta tu información antes de cerrar la sesión.</p><button onClick={exportData}>Crear respaldo</button></div>
      </aside>
      {sidebarOpen&&<div className="sidebar-overlay" onClick={()=>setSidebarOpen(false)}/>}
      <main className="main">
        <header className="topbar">
          <button className="menu-button" onClick={()=>setSidebarOpen(true)}><Menu size={20}/></button>
          <div className="global-search"><Search size={17}/><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Buscar clientes, ventas, folios..."/></div>
          <div className="topbar-actions"><div className="today"><CalendarDays size={16}/><span>03 Dic 2026</span></div><button className="icon-button"><Bell size={18}/><i/></button><button className="avatar">FE</button></div>
        </header>
        {moduleContent()}
      </main>
      {toast&&<div className="toast"><CheckCircle2 size={18}/>{toast}</div>}
    </div>
  )
}

export default App
