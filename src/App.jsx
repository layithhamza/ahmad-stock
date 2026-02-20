import React, { useEffect, useState, useRef } from 'react'
import { supabase } from './lib/supabase'
import { LayoutDashboard, Plus, Package, Trash2, Edit3, Loader2, Search, X, Download, Upload, Sun, Moon, LogOut, Globe, ShoppingCart, History, ArrowRightLeft } from 'lucide-react'
import * as XLSX from 'xlsx'

const translations = {
  en: {
    appName: "Ahmad Stock",
    tagline: "Global Inventory Management",
    premiumTag: "Premium Stock Tracking System",
    login: "Login",
    logout: "Logout",
    email: "Email",
    password: "Password",
    searchPlaceholder: "Search by name, barcode or category...",
    depot: "Depot",
    all: "All",
    add: "Add",
    edit: "Edit",
    delete: "Delete",
    stock: "Stock",
    description: "Description",
    notes: "Notes",
    noResults: "No Results Found",
    noResultsQuery: "No products match criteria for",
    noInventory: "No inventory records yet.",
    addNewAs: "Add New As",
    editProduct: "Update Product",
    addProduct: "Add to Inventory",
    productDescription: "Product Definition",
    location: "Location",
    category: "Category",
    skuBarcode: "SKU / Barcode",
    quantity: "Quantity",
    cancel: "Cancel",
    save: "Save",
    updating: "Updating...",
    saving: "Saving...",
    successAdd: "Product added successfully!",
    successUpdate: "Product updated successfully!",
    successDelete: "Product deleted successfully.",
    errorDelete: "Delete error:",
    errorImport: "Import error:",
    importSuccess: "products imported successfully!",
    confirmDelete: "Are you sure you want to delete this product?",
    select: "Select...",
    createBy: "+ Create New...",
    loading: "Loading...",
    authError: "Login failed:",
    enterName: "Enter product name...",
    enterBarcode: "Enter code...",
    productInfo: "Brief info about product...",
    // Sales Feature
    sales: "Sales / Outbound",
    inventory: "Inventory Management",
    recordSale: "Record Sale",
    recipient: "Recipient / Customer",
    totalPrice: "Total Price",
    date: "Date",
    salesHistory: "Sales History",
    noSales: "No sales recorded yet.",
    recipientPlaceholder: "Who received the items?",
    pricePlaceholder: "Total price in TL",
    successSale: "Sale recorded and stock updated!",
    insufficientStock: "Insufficient stock!",
    product: "Product",
    amount: "Amount",
  },
  tr: {
    appName: "Ahmad Stock",
    tagline: "Global Envanter Yönetimi",
    premiumTag: "Premium Stok Takip Sistemi",
    login: "Giriş Yap",
    logout: "Çıkış Yap",
    email: "E-posta",
    password: "Şifre",
    searchPlaceholder: "Ürün adı, barkod veya kategori ile ara...",
    depot: "Depo",
    all: "Tümü",
    add: "Ekle",
    edit: "Düzenle",
    delete: "Sil",
    stock: "Stok",
    description: "Açıklama",
    notes: "Notlar",
    noResults: "Sonuç Bulunamadı",
    noResultsQuery: "kriterine uygun ürün mevcut değil.",
    noInventory: "Henüz envanter kaydı bulunmuyor.",
    addNewAs: "Olarak Yeni Ekle",
    editProduct: "Ürünü Güncelle",
    addProduct: "Envantere Ekle",
    productDescription: "Ürün Tanımı",
    location: "Konum",
    category: "Kategori",
    skuBarcode: "SKU / Barkod",
    quantity: "Adet",
    cancel: "İptal",
    save: "Kaydet",
    updating: "Güncelleniyor...",
    saving: "Kaydediliyor...",
    successAdd: "Ürün başarıyla eklendi!",
    successUpdate: "Ürün başarıyla güncellendi!",
    successDelete: "Ürün başarıyla silindi.",
    errorDelete: "Silme hatası:",
    errorImport: "Aktarım hatası:",
    importSuccess: "ürün başarıyla içe aktarıldı!",
    confirmDelete: "Bu ürünü silmek istediğinizden emin misiniz?",
    select: "Seçiniz...",
    createBy: "+ Yeni Oluştur...",
    loading: "Yükleniyor...",
    authError: "Giriş başarısız:",
    enterName: "Ürün adını giriniz...",
    enterBarcode: "Kod giriniz...",
    productInfo: "Ürün hakkında ek bilgiler...",
    // Sales Feature
    sales: "Satış / Çıkış Takip",
    inventory: "Envanter Yönetimi",
    recordSale: "Satış Kaydet",
    recipient: "Alıcı / Müşteri",
    totalPrice: "Toplam Tutar",
    date: "Tarih",
    salesHistory: "Satış Geçmişi",
    noSales: "Henüz bir satış kaydı bulunmuyor.",
    recipientPlaceholder: "Ürün kime gitti?",
    pricePlaceholder: "Toplam TL tutarı",
    successSale: "Satış kaydedildi ve stok güncellendi!",
    insufficientStock: "Yetersiz stok!",
    product: "Ürün",
    amount: "Tutar",
  },
  ar: {
    appName: "أحمد ستوك",
    tagline: "إدارة المخزون العالمية",
    premiumTag: "نظام تتبع المخزون المتميز",
    login: "تسجيل الدخول",
    logout: "تسجيل الخروج",
    email: "البريد الإلكتروني",
    password: "كلمة المرور",
    searchPlaceholder: "البحث بالاسم أو الباركود أو الفئة...",
    depot: "المستودع",
    all: "الكل",
    add: "إضافة",
    edit: "تعديل",
    delete: "حذف",
    stock: "المخزون",
    description: "الوصف",
    notes: "ملاحظات",
    noResults: "لم يتم العثور على نتائج",
    noResultsQuery: "لا توجد منتجات تطابق المعايير لـ",
    noInventory: "لا توجد سجلات مخزون حتى الآن.",
    addNewAs: "إضافة جديد باسم",
    editProduct: "تحديث المنتج",
    addProduct: "إضافة إلى المخزون",
    productDescription: "تعريف المنتج",
    location: "الموقع",
    category: "الفئة",
    skuBarcode: "SKU / باركود",
    quantity: "الكمية",
    cancel: "إلغاء",
    save: "حفظ",
    updating: "جاري التحديث...",
    saving: "جاري الحفظ...",
    successAdd: "تم إضافة المنتج بنجاح!",
    successUpdate: "تم تحديث المنتج بنجاح!",
    successDelete: "تم حذف المنتج بنجاح.",
    errorDelete: "خطأ في الحذف:",
    errorImport: "خطأ في الاستيراد:",
    importSuccess: "منتجات تم استيرادها بنجاح!",
    confirmDelete: "هل أنت متأكد أنك تريد حذف هذا المنتج؟",
    select: "اختر...",
    createBy: "+ إنشاء جديد...",
    loading: "جاري التحميل...",
    authError: "فشل تسجيل الدخول:",
    enterName: "أدخل اسم المنتج...",
    enterBarcode: "أدخل الكود...",
    productInfo: "معلومات موجزة عن المنتج...",
    // Sales Feature
    sales: "تتبع المبيعات / الخروج",
    inventory: "إدارة المخزون",
    recordSale: "تسجيل العملية",
    recipient: "المستلم / العميل",
    totalPrice: "المبلغ الإجمالي",
    date: "التاريخ",
    salesHistory: "سجل العمليات",
    noSales: "لا توجد عمليات مسجلة حتى الآن.",
    recipientPlaceholder: "من الذي استلم المواد؟",
    pricePlaceholder: "المبلغ الإجمالي بالليرة",
    successSale: "تم تسجيل العملية وتحديث المخزون!",
    insufficientStock: "المخزون غير كافٍ!",
    product: "المنتج",
    amount: "المبلغ",
  }
}

function App() {
  const [session, setSession] = useState(null)
  const [products, setProducts] = useState([])
  const [sales, setSales] = useState([])
  const [loading, setLoading] = useState(true)
  const [searchQuery, setSearchQuery] = useState('')
  const [currentView, setCurrentView] = useState('inventory') // 'inventory' or 'sales'
  const [activeSubCategory, setActiveSubCategory] = useState('Tümü')
  const [isProductModalOpen, setIsProductModalOpen] = useState(false)
  const [isSaleModalOpen, setIsSaleModalOpen] = useState(false)
  const [editingId, setEditingId] = useState(null)
  const [isCreatingNewCategory, setIsCreatingNewCategory] = useState(false)
  const [language, setLanguage] = useState(() => localStorage.getItem('lang-ahmad') || 'tr')

  // Forms
  const [productFormData, setProductFormData] = useState({
    name: '', barcode: '', description: '', stock_quantity: 0, main_category: 'DEPOT', sub_category: ''
  })
  const [saleFormData, setSaleFormData] = useState({
    product_id: '', recipient: '', quantity: 1, total_price: 0
  })

  const [submitting, setSubmitting] = useState(false)
  const [notification, setNotification] = useState(null)
  const [authLoading, setAuthLoading] = useState(true)
  const [loginData, setLoginData] = useState({ email: '', password: '' })
  const [authError, setAuthError] = useState(null)
  const [darkMode, setDarkMode] = useState(() => {
    return localStorage.getItem('theme-ahmad') === 'dark' ||
      (!localStorage.getItem('theme-ahmad') && window.matchMedia('(prefers-color-scheme: dark)').matches)
  })
  const nameInputRef = useRef(null)

  const t = (key) => translations[language][key] || key

  useEffect(() => {
    if (darkMode) {
      document.body.classList.add('dark-mode')
      localStorage.setItem('theme-ahmad', 'dark')
    } else {
      document.body.classList.remove('dark-mode')
      localStorage.setItem('theme-ahmad', 'light')
    }
  }, [darkMode])

  useEffect(() => {
    localStorage.setItem('lang-ahmad', language)
    document.documentElement.dir = language === 'ar' ? 'rtl' : 'ltr'
    document.documentElement.lang = language
  }, [language])

  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => {
      if (session) setSession(session)
      setAuthLoading(false)
    })
    const { data: { subscription } } = supabase.auth.onAuthStateChange((event, session) => {
      if (session) setSession(session)
      else if (event === 'SIGNED_OUT') setSession(null)
    })
    return () => subscription.unsubscribe()
  }, [])

  useEffect(() => {
    if (isProductModalOpen && nameInputRef.current) nameInputRef.current.focus()
  }, [isProductModalOpen])

  useEffect(() => {
    if (notification) {
      const timer = setTimeout(() => setNotification(null), 3000)
      return () => clearTimeout(timer)
    }
  }, [notification])

  useEffect(() => {
    if (session) {
      fetchProducts()
      fetchSales()
    }
  }, [session])

  async function fetchProducts() {
    try {
      const { data, error } = await supabase
        .from('products')
        .select('*')
        .order('created_at', { ascending: false })
      if (error) throw error
      setProducts(data || [])
    } catch (error) {
      console.error('Error fetching products:', error.message)
    } finally {
      setLoading(false)
    }
  }

  async function fetchSales() {
    try {
      const { data, error } = await supabase
        .from('sales')
        .select('*')
        .order('sale_date', { ascending: false })
      if (error) throw error
      setSales(data || [])
    } catch (error) {
      console.error('Error fetching sales:', error.message)
    }
  }

  async function handleProductSubmit(e) {
    e.preventDefault()
    if (!productFormData.name.trim()) return
    setSubmitting(true)
    try {
      if (editingId) {
        const { error } = await supabase.from('products').update(productFormData).eq('id', editingId)
        if (error) throw error
        setNotification({ type: 'success', message: t('successUpdate') })
      } else {
        const { error } = await supabase.from('products').insert([productFormData])
        if (error) throw error
        setNotification({ type: 'success', message: t('successAdd') })
      }
      setIsProductModalOpen(false)
      setEditingId(null)
      setProductFormData({ name: '', barcode: '', description: '', stock_quantity: 0, main_category: 'DEPOT', sub_category: '' })
      setIsCreatingNewCategory(false)
      fetchProducts()
    } catch (error) {
      setNotification({ type: 'error', message: t('error') + ': ' + error.message })
    } finally {
      setSubmitting(false)
    }
  }

  async function handleSaleSubmit(e) {
    e.preventDefault()
    if (!saleFormData.product_id || !saleFormData.recipient) return
    setSubmitting(true)

    const product = products.find(p => p.id === saleFormData.product_id)
    if (!product || product.stock_quantity < saleFormData.quantity) {
      setNotification({ type: 'error', message: t('insufficientStock') })
      setSubmitting(false)
      return
    }

    try {
      // 1. Record Sale
      const { error: saleError } = await supabase.from('sales').insert([{
        product_id: product.id,
        product_name: product.name,
        recipient: saleFormData.recipient,
        quantity: saleFormData.quantity,
        total_price: saleFormData.total_price
      }])
      if (saleError) throw saleError

      // 2. Update Stock
      const { error: stockError } = await supabase.from('products')
        .update({ stock_quantity: product.stock_quantity - saleFormData.quantity })
        .eq('id', product.id)
      if (stockError) throw stockError

      setNotification({ type: 'success', message: t('successSale') })
      setIsSaleModalOpen(false)
      setSaleFormData({ product_id: '', recipient: '', quantity: 1, total_price: 0 })
      fetchProducts()
      fetchSales()
    } catch (error) {
      setNotification({ type: 'error', message: error.message })
    } finally {
      setSubmitting(false)
    }
  }

  const handleDelete = async (id) => {
    if (!confirm(t('confirmDelete'))) return
    try {
      await supabase.from('products').delete().eq('id', id)
      setNotification({ type: 'success', message: t('successDelete') })
      fetchProducts()
    } catch (error) {
      setNotification({ type: 'error', message: t('errorDelete') + ' ' + error.message })
    }
  }

  const handleStartEdit = (product) => {
    setEditingId(product.id)
    setProductFormData({
      name: product.name || '',
      barcode: product.barcode || '',
      description: product.description || '',
      stock_quantity: product.stock_quantity || 0,
      main_category: 'DEPOT',
      sub_category: product.sub_category || ''
    })
    setIsProductModalOpen(true)
  }

  const filteredProducts = products.filter(product => {
    const query = searchQuery.toLowerCase()
    const matchesSubCategory = activeSubCategory === 'Tümü' || product.sub_category === activeSubCategory
    const matchesSearch = (
      product.name?.toLowerCase().includes(query) ||
      product.barcode?.toLowerCase().includes(query) ||
      product.sub_category?.toLowerCase().includes(query) ||
      product.description?.toLowerCase().includes(query)
    )
    return matchesSubCategory && matchesSearch
  })

  const getAvailableSubCategories = () => {
    const subs = products.filter(p => p.sub_category).map(p => p.sub_category)
    return ['Tümü', ...new Set(subs)].sort()
  }

  const getExistingSubCategories = () => {
    const subs = products.filter(p => p.sub_category).map(p => p.sub_category)
    return [...new Set(subs)].sort()
  }

  async function handleLogin(e) {
    e.preventDefault()
    setSubmitting(true)
    setAuthError(null)
    try {
      const { data, error } = await supabase.auth.signInWithPassword({ email: loginData.email, password: loginData.password })
      if (error) throw error
      if (data.session) setSession(data.session)
    } catch (error) {
      setAuthError(t('authError') + ' ' + error.message)
    } finally {
      setSubmitting(false)
    }
  }

  const cycleLanguage = () => {
    const langs = ['tr', 'en', 'ar']
    setLanguage(langs[(langs.indexOf(language) + 1) % langs.length])
  }

  if (authLoading) return <div className="loader-overlay"><Loader2 className="animate-spin" size={48} color="var(--primary)" /></div>

  if (!session) {
    return (
      <div className="modal-overlay" style={{ background: 'var(--bg)' }}>
        <div className="card" style={{ width: '100%', maxWidth: '400px', padding: '2.5rem' }}>
          <div style={{ textAlign: 'center', marginBottom: '2rem' }}>
            <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '-2rem' }}>
              <button className="theme-toggle-btn" style={{ padding: '0.5rem' }} onClick={cycleLanguage}>
                <Globe size={18} /><span style={{ fontSize: '0.75rem', margin: '0 4px' }}>{language.toUpperCase()}</span>
              </button>
            </div>
            <div style={{ background: 'var(--primary)', width: '64px', height: '64px', borderRadius: '18px', display: 'flex', alignItems: 'center', justifyContent: 'center', margin: '0 auto 1.5rem', color: 'white' }}>
              <Package size={32} />
            </div>
            <h1 style={{ fontSize: '1.75rem', fontWeight: 800 }}>{t('appName')}</h1>
            <p style={{ color: 'var(--text-muted)' }}>{t('premiumTag')}</p>
          </div>
          <form onSubmit={handleLogin}>
            <div className="form-group"><label className="form-label">{t('email')}</label><input type="email" className="form-input" required value={loginData.email} onChange={(e) => setLoginData({ ...loginData, email: e.target.value })} placeholder="admin@ahmadstock.com" /></div>
            <div className="form-group"><label className="form-label">{t('password')}</label><input type="password" className="form-input" required value={loginData.password} onChange={(e) => setLoginData({ ...loginData, password: e.target.value })} placeholder="••••••••" /></div>
            {authError && <div className="auth-error">{authError}</div>}
            <button className="btn btn-primary" style={{ width: '100%', justifyContent: 'center' }} disabled={submitting}>{submitting ? <Loader2 className="animate-spin" size={20} /> : t('login')}</button>
          </form>
        </div>
      </div>
    )
  }

  return (
    <div className="container">
      <header className="header">
        <div>
          <h1 style={{ fontSize: '2rem', fontWeight: 900, letterSpacing: '-0.025em' }}>{t('appName')}</h1>
          <p style={{ color: 'var(--text-muted)', fontWeight: 500 }}>{t('tagline')}</p>
        </div>
        <div className="search-container">
          <Search className="search-icon" size={20} />
          <input type="text" placeholder={t('searchPlaceholder')} className="search-input" value={searchQuery} onChange={(e) => setSearchQuery(e.target.value)} />
        </div>
        <div style={{ display: 'flex', gap: '0.75rem', alignItems: 'center' }}>
          <button className="theme-toggle-btn" onClick={cycleLanguage}><Globe size={20} /><span style={{ fontSize: '0.75rem', margin: '0 4px' }}>{language.toUpperCase()}</span></button>
          <button className="theme-toggle-btn" onClick={() => setDarkMode(!darkMode)}>{darkMode ? <Sun size={20} /> : <Moon size={20} />}</button>
          <button className="btn btn-primary" onClick={() => { setEditingId(null); setProductFormData({ name: '', barcode: '', description: '', stock_quantity: 0, main_category: 'DEPOT', sub_category: '' }); setIsProductModalOpen(true); }}><Plus size={20} />{t('add')}</button>
          <button className="btn btn-danger" onClick={() => supabase.auth.signOut()}><LogOut size={20} /></button>
        </div>
      </header>

      <nav className="category-tabs" style={{ marginBottom: '2rem' }}>
        <button className={`category-tab ${currentView === 'inventory' ? 'active' : ''}`} onClick={() => setCurrentView('inventory')}><Package size={18} /> {t('inventory')}</button>
        <button className={`category-tab ${currentView === 'sales' ? 'active' : ''}`} onClick={() => setCurrentView('sales')}><History size={18} /> {t('sales')}</button>
      </nav>

      {currentView === 'inventory' ? (
        <>
          <div className="sub-category-filters">
            {getAvailableSubCategories().map(sub => (
              <button key={sub} className={`filter-chip ${activeSubCategory === sub ? 'active' : ''}`} onClick={() => setActiveSubCategory(sub)}>{sub === 'Tümü' ? t('all') : sub}</button>
            ))}
          </div>

          {loading ? <div className="loading-spinner"><Loader2 className="animate-spin" size={64} color="var(--primary)" /></div> : (
            <div className="grid">
              {filteredProducts.length === 0 ? (
                <div className="card empty-card"><Package size={64} /><h3>{t('noResults')}</h3><p>{searchQuery ? t('noResultsQuery') + ` "${searchQuery}"` : t('noInventory')}</p></div>
              ) : (
                filteredProducts.map(product => (
                  <div key={product.id} className="card">
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '1rem' }}>
                      <div>
                        <h3 style={{ fontSize: '1.25rem', fontWeight: 700 }}>{product.name}</h3>
                        {product.barcode && <div className="barcode">#{product.barcode}</div>}
                      </div>
                      <div style={{ textAlign: 'right' }}>
                        <div className={`badge ${product.stock_quantity > 10 ? 'badge-success' : product.stock_quantity > 0 ? 'badge-warning' : 'badge-error'}`}>{t('stock')}: {product.stock_quantity}</div>
                        {product.sub_category && <div className="sub-category-badge">{product.sub_category}</div>}
                      </div>
                    </div>
                    <p className="description">{product.description || t('noInventory')}</p>
                    <div className="card-actions">
                      <button className="btn btn-secondary" style={{ flex: 1 }} onClick={() => {
                        setSaleFormData({ ...saleFormData, product_id: product.id });
                        setIsSaleModalOpen(true);
                      }}><ArrowRightLeft size={18} /> {t('recordSale')}</button>
                      <button className="btn btn-secondary" onClick={() => handleStartEdit(product)}><Edit3 size={18} /></button>
                      <button className="btn btn-danger" onClick={() => handleDelete(product.id)}><Trash2 size={18} /></button>
                    </div>
                  </div>
                ))
              )}
            </div>
          )}
        </>
      ) : (
        <div className="grid" style={{ gridTemplateColumns: '1fr' }}>
          <div className="card">
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
              <h2 style={{ fontSize: '1.5rem', fontWeight: 800 }}>{t('salesHistory')}</h2>
              <button className="btn btn-primary" onClick={() => setIsSaleModalOpen(true)}><Plus size={18} /> {t('recordSale')}</button>
            </div>
            <div style={{ overflowX: 'auto' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', textAlign: language === 'ar' ? 'right' : 'left' }}>
                <thead>
                  <tr style={{ borderBottom: '2px solid var(--border)' }}>
                    <th style={{ padding: '1rem' }}>{t('date')}</th>
                    <th style={{ padding: '1rem' }}>{t('product')}</th>
                    <th style={{ padding: '1rem' }}>{t('recipient')}</th>
                    <th style={{ padding: '1rem' }}>{t('quantity')}</th>
                    <th style={{ padding: '1rem' }}>{t('amount')}</th>
                  </tr>
                </thead>
                <tbody>
                  {sales.length === 0 ? (
                    <tr><td colSpan="5" style={{ textAlign: 'center', padding: '2rem' }}>{t('noSales')}</td></tr>
                  ) : (
                    sales.map(sale => (
                      <tr key={sale.id} style={{ borderBottom: '1px solid var(--border)' }}>
                        <td style={{ padding: '1rem', fontSize: '0.875rem' }}>{new Date(sale.sale_date).toLocaleDateString(language === 'tr' ? 'tr-TR' : language === 'ar' ? 'ar-SA' : 'en-US')}</td>
                        <td style={{ padding: '1rem', fontWeight: 600 }}>{sale.product_name}</td>
                        <td style={{ padding: '1rem' }}>{sale.recipient}</td>
                        <td style={{ padding: '1rem' }}>{sale.quantity}</td>
                        <td style={{ padding: '1rem', fontWeight: 700, color: 'var(--primary)' }}>{sale.total_price} TL</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Product Modal */}
      {isProductModalOpen && (
        <div className="modal-overlay">
          <div className="modal-content">
            <div className="modal-header"><h2>{editingId ? t('editProduct') : t('addProduct')}</h2><button onClick={() => setIsProductModalOpen(false)}><X size={24} /></button></div>
            <form onSubmit={handleProductSubmit}>
              <div className="form-group"><label className="form-label">{t('productDescription')}</label><input ref={nameInputRef} className="form-input" required value={productFormData.name} onChange={(e) => setProductFormData({ ...productFormData, name: e.target.value })} placeholder={t('enterName')} /></div>
              <div className="form-row">
                <div className="form-group"><label className="form-label">{t('category')}</label>
                  {!isCreatingNewCategory && getExistingSubCategories().length > 0 ? (
                    <select className="form-input" value={productFormData.sub_category} onChange={(e) => e.target.value === "NEW" ? setIsCreatingNewCategory(true) : setProductFormData({ ...productFormData, sub_category: e.target.value })}><option value="">{t('select')}</option>{getExistingSubCategories().map(s => <option key={s} value={s}>{s}</option>)}<option value="NEW">{t('createBy')}</option></select>
                  ) : <div style={{ position: 'relative' }}><input className="form-input" value={productFormData.sub_category} onChange={(e) => setProductFormData({ ...productFormData, sub_category: e.target.value })} placeholder={t('category')} /><button type="button" className="cancel-new-cat" onClick={() => setIsCreatingNewCategory(false)}>{t('cancel')}</button></div>}
                </div>
                <div className="form-group"><label className="form-label">{t('quantity')}</label><input type="number" className="form-input" required min="0" value={productFormData.stock_quantity} onChange={(e) => setProductFormData({ ...productFormData, stock_quantity: parseInt(e.target.value) || 0 })} /></div>
              </div>
              <div className="form-group"><label className="form-label">{t('skuBarcode')}</label><input className="form-input" value={productFormData.barcode} onChange={(e) => setProductFormData({ ...productFormData, barcode: e.target.value })} placeholder={t('enterBarcode')} /></div>
              <div className="form-group"><label className="form-label">{t('notes')}</label><textarea className="form-input" rows="3" value={productFormData.description} onChange={(e) => setProductFormData({ ...productFormData, description: e.target.value })} placeholder={t('productInfo')}></textarea></div>
              <div className="modal-footer"><button type="button" className="btn btn-secondary" onClick={() => setIsProductModalOpen(false)}>{t('cancel')}</button><button className="btn btn-primary" disabled={submitting}>{submitting ? <Loader2 className="animate-spin" size={20} /> : t('save')}</button></div>
            </form>
          </div>
        </div>
      )}

      {/* Sale Modal */}
      {isSaleModalOpen && (
        <div className="modal-overlay">
          <div className="modal-content">
            <div className="modal-header"><h2>{t('recordSale')}</h2><button onClick={() => setIsSaleModalOpen(false)}><X size={24} /></button></div>
            <form onSubmit={handleSaleSubmit}>
              <div className="form-group">
                <label className="form-label">{t('product')}</label>
                <select className="form-input" required value={saleFormData.product_id} onChange={(e) => setSaleFormData({ ...saleFormData, product_id: e.target.value })}>
                  <option value="">{t('select')}</option>
                  {products.map(p => <option key={p.id} value={p.id}>{p.name} ({t('stock')}: {p.stock_quantity})</option>)}
                </select>
              </div>
              <div className="form-group"><label className="form-label">{t('recipient')}</label><input className="form-input" required value={saleFormData.recipient} onChange={(e) => setSaleFormData({ ...saleFormData, recipient: e.target.value })} placeholder={t('recipientPlaceholder')} /></div>
              <div className="form-row">
                <div className="form-group"><label className="form-label">{t('quantity')}</label><input type="number" className="form-input" required min="1" value={saleFormData.quantity} onChange={(e) => setSaleFormData({ ...saleFormData, quantity: parseInt(e.target.value) || 1 })} /></div>
                <div className="form-group"><label className="form-label">{t('totalPrice')} (TL)</label><input type="number" className="form-input" required min="0" value={saleFormData.total_price} onChange={(e) => setSaleFormData({ ...saleFormData, total_price: parseFloat(e.target.value) || 0 })} placeholder={t('pricePlaceholder')} /></div>
              </div>
              <div className="modal-footer"><button type="button" className="btn btn-secondary" onClick={() => setIsSaleModalOpen(false)}>{t('cancel')}</button><button className="btn btn-primary" disabled={submitting}>{submitting ? <Loader2 className="animate-spin" size={20} /> : t('save')}</button></div>
            </form>
          </div>
        </div>
      )}

      {notification && <div className={`notification notification-${notification.type}`}>{notification.message}</div>}
    </div>
  )
}

export default App
