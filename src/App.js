import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';

export default function PeckoraSurge() {
  const [rawData, setRawData] = useState([]);
  const [filteredData, setFilteredData] = useState([]);
  const [activeView, setActiveView] = useState('leaderboard');
  const [lastUpdated, setLastUpdated] = useState('');
  const [dataLoaded, setDataLoaded] = useState(false);
  
  // Filters
  const [dateFrom, setDateFrom] = useState('');
  const [dateTo, setDateTo] = useState('');
  const [selectedProducts, setSelectedProducts] = useState([]);
  const [selectedAMs, setSelectedAMs] = useState([]);
  const [allProducts, setAllProducts] = useState([]);
  const [allAMs, setAllAMs] = useState([]);
  
  // Autocomplete
  const [productSearch, setProductSearch] = useState('');
  const [amSearch, setAMSearch] = useState('');
  const [showProductDropdown, setShowProductDropdown] = useState(false);
  const [showAMDropdown, setShowAMDropdown] = useState(false);
  const [showFiltersPanel, setShowFiltersPanel] = useState(false);
  
  const fileInputRef = useRef(null);
  const productFilterRef = useRef(null);
  const amFilterRef = useRef(null);
  
  useEffect(() => {
    applyFilters();
  }, [dateFrom, dateTo, selectedProducts, selectedAMs, rawData]);
  
  useEffect(() => {
    const handleClickOutside = (e) => {
      if (productFilterRef.current && !productFilterRef.current.contains(e.target)) {
        setShowProductDropdown(false);
      }
      if (amFilterRef.current && !amFilterRef.current.contains(e.target)) {
        setShowAMDropdown(false);
      }
      if (!e.target.closest('.filters-panel') && !e.target.closest('#filters-toggle-btn')) {
        setShowFiltersPanel(false);
      }
    };
    document.addEventListener('click', handleClickOutside);
    return () => document.removeEventListener('click', handleClickOutside);
  }, []);
  
  const parseExcelDate = (excelDate) => {
    if (!excelDate) return null;
    if (excelDate instanceof Date) return excelDate;
    if (typeof excelDate === 'number') {
      return new Date((excelDate - 25569) * 86400 * 1000);
    }
    if (typeof excelDate === 'string') {
      const parsed = new Date(excelDate);
      if (!isNaN(parsed.getTime())) return parsed;
    }
    return null;
  };
  
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);
        
        const processed = jsonData.map(row => ({
          accountName: row['Account Name'] || '',
          spend: parseFloat(row['ATR']) || 0,
          renewalDate: row['Contract End Date'] || '',
          renewalDateParsed: parseExcelDate(row['Contract End Date']),
          oppLink: row['Opp'] || '',
          cbLink: row['C&B'] || '',
          product: row['Product'] || '',
          am: row['Account Owner'] || '',
          quarter: row['FY Hierarchy - Quarter'] || '',
          evoStatus: row['AM Conversion Status'] || 'Not Engaged',
          contractLength: parseFloat(row['New Contract Length']) || null,
          uplift: parseFloat(row['Evo Uplift %']) || null,
          engagementDate: row['AM Evo Engagement Date'] || null,
          conversionDate: row['Evo CW Date'] || null
        }));
        
        setRawData(processed);
        setAllProducts([...new Set(processed.map(r => r.product).filter(p => p))].sort());
        setAllAMs([...new Set(processed.map(r => r.am).filter(a => a))].sort());
        setDataLoaded(true);
        
        const now = new Date();
        setLastUpdated(now.toLocaleString('en-GB', {
          day: '2-digit',
          month: 'short',
          year: 'numeric',
          hour: '2-digit',
          minute: '2-digit'
        }));
      } catch (error) {
        console.error('Error parsing file:', error);
      }
    };
    reader.readAsArrayBuffer(file);
  };
  
  const applyFilters = () => {
    let filtered = [...rawData];
    
    if (dateFrom || dateTo) {
      filtered = filtered.filter(row => {
        const renewalDate = row.renewalDateParsed;
        if (!renewalDate) return false;
        
        if (dateFrom) {
          const fromDate = new Date(dateFrom);
          if (renewalDate < fromDate) return false;
        }
        
        if (dateTo) {
          const toDate = new Date(dateTo);
          toDate.setHours(23, 59, 59, 999);
          if (renewalDate > toDate) return false;
        }
        
        return true;
      });
    }
    
    if (selectedProducts.length > 0) {
      filtered = filtered.filter(row => selectedProducts.includes(row.product));
    }
    
    if (selectedAMs.length > 0) {
      filtered = filtered.filter(row => selectedAMs.includes(row.am));
    }
    
    setFilteredData(filtered);
  };
  
  const resetFilters = () => {
    setDateFrom('');
    setDateTo('');
    setProductSearch('');
    setAMSearch('');
    setSelectedProducts([]);
    setSelectedAMs([]);
  };
  
  const getFilteredAutocomplete = (type) => {
    const searchTerm = type === 'product' ? productSearch : amSearch;
    const items = type === 'product' ? allProducts : allAMs;
    const selected = type === 'product' ? selectedProducts : selectedAMs;
    
    let matches = items.filter(item => 
      item.toLowerCase().includes(searchTerm.toLowerCase()) && !selected.includes(item)
    );
    
    matches.sort((a, b) => {
      const aLower = a.toLowerCase();
      const bLower = b.toLowerCase();
      const term = searchTerm.toLowerCase();
      const aExact = aLower === term;
      const bExact = bLower === term;
      const aStarts = aLower.startsWith(term);
      const bStarts = bLower.startsWith(term);
      
      if (aExact && !bExact) return -1;
      if (!aExact && bExact) return 1;
      if (aStarts && !bStarts) return -1;
      if (!aStarts && bStarts) return 1;
      return a.localeCompare(b);
    });
    
    if (searchTerm === '') {
      matches = items.filter(item => !selected.includes(item));
    }
    
    return matches.slice(0, 50);
  };
  
  const selectItem = (type, item) => {
    if (type === 'product') {
      if (!selectedProducts.includes(item)) {
        setSelectedProducts([...selectedProducts, item]);
      }
      setProductSearch('');
      setShowProductDropdown(false);
    } else {
      if (!selectedAMs.includes(item)) {
        setSelectedAMs([...selectedAMs, item]);
      }
      setAMSearch('');
      setShowAMDropdown(false);
    }
  };
  
  const removeFilter = (type, item) => {
    if (type === 'product') {
      setSelectedProducts(selectedProducts.filter(p => p !== item));
    } else {
      setSelectedAMs(selectedAMs.filter(a => a !== item));
    }
  };
  
  const calculateAMMetrics = () => {
    const amMap = {};
    
    filteredData.forEach(row => {
      if (!row.am) return;
      
      if (!amMap[row.am]) {
        amMap[row.am] = {
          name: row.am,
          total: 0,
          converted: 0,
          uplifts: [],
          contracts: [],
          totalARR: 0
        };
      }
      
      amMap[row.am].total++;
      
      if (row.evoStatus === 'Converted') {
        amMap[row.am].converted++;
        if (row.uplift) {
          amMap[row.am].uplifts.push(row.uplift);
          amMap[row.am].totalARR += row.spend * (row.uplift / 100);
        }
        if (row.contractLength) {
          amMap[row.am].contracts.push(row.contractLength);
        }
      }
    });
    
    const metrics = Object.values(amMap).map(am => ({
      name: am.name,
      total: am.total,
      converted: am.converted,
      conversionRate: am.total > 0 ? (am.converted / am.total * 100) : 0,
      avgUplift: am.uplifts.length > 0 ? am.uplifts.reduce((a,b) => a+b, 0) / am.uplifts.length : 0,
      avgContract: am.contracts.length > 0 ? am.contracts.reduce((a,b) => a+b, 0) / am.contracts.length : 0,
      totalARR: am.totalARR
    }));
    
    return metrics.sort((a, b) => b.conversionRate - a.conversionRate);
  };
  
  const totalFilters = selectedProducts.length + selectedAMs.length;
  
  if (!dataLoaded) {
    return <WelcomeScreen onFileUpload={handleFileUpload} fileInputRef={fileInputRef} />;
  }
  
  return (
    <div style={{ fontFamily: '-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Oxygen, Ubuntu, Cantarell, sans-serif', background: '#f5f5f7', minHeight: '100vh', padding: '20px' }}>
      <Header onFileUpload={handleFileUpload} fileInputRef={fileInputRef} lastUpdated={lastUpdated} />
      
      <Filters 
        dateFrom={dateFrom}
        dateTo={dateTo}
        productSearch={productSearch}
        amSearch={amSearch}
        onDateFromChange={setDateFrom}
        onDateToChange={setDateTo}
        onProductSearchChange={setProductSearch}
        onAMSearchChange={setAMSearch}
        showProductDropdown={showProductDropdown}
        showAMDropdown={showAMDropdown}
        onProductFocus={() => setShowProductDropdown(true)}
        onAMFocus={() => setShowAMDropdown(true)}
        productMatches={getFilteredAutocomplete('product')}
        amMatches={getFilteredAutocomplete('am')}
        onSelectProduct={(item) => selectItem('product', item)}
        onSelectAM={(item) => selectItem('am', item)}
        onReset={resetFilters}
        totalFilters={totalFilters}
        showFiltersPanel={showFiltersPanel}
        onToggleFiltersPanel={() => setShowFiltersPanel(!showFiltersPanel)}
        selectedProducts={selectedProducts}
        selectedAMs={selectedAMs}
        onRemoveFilter={removeFilter}
        productFilterRef={productFilterRef}
        amFilterRef={amFilterRef}
      />
      
      <Tabs activeView={activeView} onViewChange={setActiveView} />
      
      {activeView === 'leaderboard' && <Leaderboard metrics={calculateAMMetrics()} lastUpdated={lastUpdated} />}
      {activeView === 'progress' && <ProgressOverview data={filteredData} lastUpdated={lastUpdated} />}
      {activeView === 'at-risk' && <AtRisk data={filteredData} lastUpdated={lastUpdated} />}
      {activeView === 'master-list' && <MasterList data={filteredData} lastUpdated={lastUpdated} />}
    </div>
  );
}

function WelcomeScreen({ onFileUpload, fileInputRef }) {
  return (
    <div style={{ maxWidth: '800px', margin: '80px auto 0', background: 'white', padding: '40px', borderRadius: '8px', boxShadow: '0 1px 3px rgba(0,0,0,0.1)' }}>
      <input type="file" ref={fileInputRef} accept=".xlsx,.xls" style={{ display: 'none' }} onChange={onFileUpload} />
      
      <div style={{ textAlign: 'center', marginBottom: '40px', paddingBottom: '24px', borderBottom: '1px solid #e5e5e7' }}>
        <h2 style={{ fontSize: '28px', fontWeight: '400', color: '#1d1d1f', marginBottom: '8px', lineHeight: '1.4' }}>
          <span style={{ display: 'block', fontSize: '14px', fontWeight: '500', color: '#86868b', textTransform: 'uppercase', letterSpacing: '0.1em', marginBottom: '8px' }}>WELCOME TO</span>
          <strong style={{ fontWeight: '900', color: '#86868b', letterSpacing: '0.15em' }}>PECKORA SURGE</strong>
        </h2>
        <p style={{ color: '#86868b', fontSize: '14px' }}>Evo Conversion Tracker</p>
      </div>
      
      <p style={{ fontSize: '16px', lineHeight: '1.6', color: '#1d1d1f', textAlign: 'center', marginBottom: '40px', maxWidth: '600px', marginLeft: 'auto', marginRight: 'auto' }}>
        Track your Evo conversion campaign in real-time. Monitor AM performance, identify at-risk accounts, and drive competitive momentum across your renewal pipeline.
      </p>
      
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '20px', marginBottom: '40px' }}>
        {[
          { icon: '📊', title: 'Leaderboard', desc: 'Competitive AM rankings with conversion rates and ARR impact' },
          { icon: '📈', title: 'Progress Overview', desc: 'Real-time conversion metrics and quarterly performance trends' },
          { icon: '⚠️', title: 'At Risk', desc: 'Immediate visibility into stalled opportunities and non-engaged accounts' },
          { icon: '📋', title: 'Master List', desc: 'Complete account view with status tracking and quick links to Salesforce' }
        ].map(feature => (
          <div key={feature.title} style={{ display: 'flex', gap: '16px', padding: '20px', background: '#f5f5f7', borderRadius: '8px', alignItems: 'flex-start' }}>
            <div style={{ fontSize: '28px', flexShrink: 0 }}>{feature.icon}</div>
            <div>
              <strong style={{ fontSize: '15px', fontWeight: '600', color: '#1d1d1f', display: 'block', marginBottom: '4px' }}>{feature.title}</strong>
              <span style={{ fontSize: '13px', color: '#86868b', lineHeight: '1.4' }}>{feature.desc}</span>
            </div>
          </div>
        ))}
      </div>
      
      <div style={{ textAlign: 'center', paddingTop: '24px', borderTop: '1px solid #e5e5e7' }}>
        <button onClick={() => fileInputRef.current.click()} style={{ padding: '14px 32px', background: '#0066cc', color: 'white', border: 'none', borderRadius: '8px', fontSize: '16px', fontWeight: '600', cursor: 'pointer', boxShadow: '0 2px 8px rgba(0, 102, 204, 0.2)' }}>
          Upload Excel File to Get Started
        </button>
        <p style={{ marginTop: '12px', fontSize: '13px', color: '#86868b' }}>
          Upload your Ops Evo Renewal Master Tracker file to view your conversion dashboard
        </p>
      </div>
    </div>
  );
}

function Header({ onFileUpload, fileInputRef, lastUpdated }) {
  return (
    <div style={{ background: 'white', padding: '24px 32px', marginBottom: '24px', borderRadius: '8px', boxShadow: '0 1px 3px rgba(0,0,0,0.1)' }}>
      <input type="file" ref={fileInputRef} accept=".xlsx,.xls" style={{ display: 'none' }} onChange={onFileUpload} />
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '20px' }}>
        <div>
          <h1 style={{ fontSize: '32px', fontWeight: '900', marginBottom: '4px', letterSpacing: '0.15em', color: '#86868b', textTransform: 'uppercase' }}>PECKORA SURGE</h1>
          <div style={{ color: '#86868b', fontSize: '14px' }}>Evo Conversion Tracker</div>
        </div>
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'flex-end', gap: '8px' }}>
          <button onClick={() => fileInputRef.current.click()} style={{ padding: '10px 20px', background: '#0066cc', color: 'white', border: 'none', borderRadius: '6px', fontSize: '14px', fontWeight: '500', cursor: 'pointer', whiteSpace: 'nowrap' }}>
            Upload New File
          </button>
          {lastUpdated && <div style={{ fontSize: '12px', color: '#34c759' }}>Imported: {lastUpdated}</div>}
        </div>
      </div>
    </div>
  );
}

function Filters({ dateFrom, dateTo, productSearch, amSearch, onDateFromChange, onDateToChange, onProductSearchChange, onAMSearchChange, showProductDropdown, showAMDropdown, onProductFocus, onAMFocus, productMatches, amMatches, onSelectProduct, onSelectAM, onReset, totalFilters, showFiltersPanel, onToggleFiltersPanel, selectedProducts, selectedAMs, onRemoveFilter, productFilterRef, amFilterRef }) {
  return (
    <>
      <div style={{ background: 'white', padding: '20px 32px', marginBottom: '24px', borderRadius: '8px', boxShadow: '0 1px 3px rgba(0,0,0,0.1)', display: 'flex', gap: '12px', alignItems: 'flex-end', flexWrap: 'wrap' }}>
        <FilterGroup label="Start Date" width="160px">
          <input type="date" value={dateFrom} onChange={(e) => onDateFromChange(e.target.value)} style={inputStyle} />
        </FilterGroup>
        
        <FilterGroup label="End Date" width="160px">
          <input type="date" value={dateTo} onChange={(e) => onDateToChange(e.target.value)} style={inputStyle} />
        </FilterGroup>
        
        <div ref={productFilterRef} style={{ width: '220px', flex: '0 0 220px' }}>
          <FilterGroup label="Product" width="220px">
            <input type="text" value={productSearch} onChange={(e) => onProductSearchChange(e.target.value)} onFocus={onProductFocus} placeholder="Search products..." autoComplete="off" style={inputStyle} />
            {showProductDropdown && productMatches.length > 0 && (
              <AutocompleteDropdown items={productMatches} onSelect={onSelectProduct} />
            )}
          </FilterGroup>
        </div>
        
        <div ref={amFilterRef} style={{ width: '240px', flex: '0 0 240px' }}>
          <FilterGroup label="Account Manager" width="240px">
            <input type="text" value={amSearch} onChange={(e) => onAMSearchChange(e.target.value)} onFocus={onAMFocus} placeholder="Search account managers..." autoComplete="off" style={inputStyle} />
            {showAMDropdown && amMatches.length > 0 && (
              <AutocompleteDropdown items={amMatches} onSelect={onSelectAM} />
            )}
          </FilterGroup>
        </div>
        
        <button id="filters-toggle-btn" onClick={onToggleFiltersPanel} style={{ ...buttonStyle, background: showFiltersPanel ? '#0066cc' : 'white', color: showFiltersPanel ? 'white' : '#1d1d1f', borderColor: showFiltersPanel ? '#0066cc' : '#e5e5e7' }}>
          {totalFilters > 0 ? `Filters: ${totalFilters}` : 'Filters'}
        </button>
        <button onClick={onReset} style={{ ...buttonStyle, background: '#f5f5f7' }}>Reset Filters</button>
      </div>
      
      {showFiltersPanel && (
        <FiltersPanel selectedProducts={selectedProducts} selectedAMs={selectedAMs} onRemoveFilter={onRemoveFilter} onClose={onToggleFiltersPanel} />
      )}
    </>
  );
}

function FilterGroup({ label, children, width = '220px' }) {
  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px', width: width, flex: `0 0 ${width}`, position: 'relative' }}>
      <label style={{ fontSize: '12px', fontWeight: '600', color: '#86868b', textTransform: 'uppercase', letterSpacing: '0.5px' }}>{label}</label>
      {children}
    </div>
  );
}

function AutocompleteDropdown({ items, onSelect }) {
  return (
    <div style={{ position: 'absolute', top: '100%', left: 0, right: 0, background: 'white', border: '1px solid #e5e5e7', borderRadius: '6px', marginTop: '4px', maxHeight: '200px', overflowY: 'auto', zIndex: 1000, boxShadow: '0 4px 12px rgba(0,0,0,0.1)' }}>
      {items.map(item => (
        <div key={item} onClick={() => onSelect(item)} style={{ padding: '10px 14px', cursor: 'pointer', fontSize: '14px', borderBottom: '1px solid #f5f5f7' }} onMouseEnter={(e) => e.target.style.background = '#f5f5f7'} onMouseLeave={(e) => e.target.style.background = 'white'}>
          {item}
        </div>
      ))}
    </div>
  );
}

function FiltersPanel({ selectedProducts, selectedAMs, onRemoveFilter, onClose }) {
  const totalFilters = selectedProducts.length + selectedAMs.length;
  
  return (
    <div className="filters-panel" style={{ background: 'white', borderRadius: '8px', boxShadow: '0 4px 12px rgba(0,0,0,0.15)', marginBottom: '24px', overflow: 'hidden' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '16px 24px', borderBottom: '1px solid #e5e5e7' }}>
        <span style={{ fontSize: '14px', fontWeight: '600', color: '#1d1d1f' }}>Active Filters</span>
        <button onClick={onClose} style={{ background: 'none', border: 'none', fontSize: '24px', color: '#86868b', cursor: 'pointer', padding: 0, width: '24px', height: '24px' }}>×</button>
      </div>
      <div style={{ padding: '20px 24px' }}>
        {totalFilters === 0 ? (
          <div style={{ textAlign: 'center', padding: '40px 20px', color: '#86868b' }}>
            <p style={{ fontSize: '14px' }}>No active filters</p>
          </div>
        ) : (
          <>
            {selectedProducts.length > 0 && (
              <div style={{ marginBottom: selectedAMs.length > 0 ? '20px' : '0' }}>
                <div style={{ fontSize: '11px', fontWeight: '600', color: '#86868b', textTransform: 'uppercase', letterSpacing: '0.5px', marginBottom: '10px' }}>Product</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                  {selectedProducts.map(item => (
                    <FilterChip key={item} label={item} onRemove={() => onRemoveFilter('product', item)} />
                  ))}
                </div>
              </div>
            )}
            {selectedAMs.length > 0 && (
              <div>
                <div style={{ fontSize: '11px', fontWeight: '600', color: '#86868b', textTransform: 'uppercase', letterSpacing: '0.5px', marginBottom: '10px' }}>Account Manager</div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px' }}>
                  {selectedAMs.map(item => (
                    <FilterChip key={item} label={item} onRemove={() => onRemoveFilter('am', item)} />
                  ))}
                </div>
              </div>
            )}
          </>
        )}
      </div>
    </div>
  );
}

function FilterChip({ label, onRemove }) {
  return (
    <div style={{ display: 'inline-flex', alignItems: 'center', gap: '8px', padding: '6px 12px', background: '#f5f5f7', borderRadius: '6px', fontSize: '13px', color: '#1d1d1f' }}>
      {label}
      <span onClick={onRemove} style={{ cursor: 'pointer', color: '#86868b', fontSize: '16px', fontWeight: '600', lineHeight: '1' }} onMouseEnter={(e) => e.target.style.color = '#ff3b30'} onMouseLeave={(e) => e.target.style.color = '#86868b'}>×</span>
    </div>
  );
}

function Tabs({ activeView, onViewChange }) {
  const tabs = [
    { id: 'leaderboard', label: 'Leaderboard' },
    { id: 'progress', label: 'Progress Overview' },
    { id: 'at-risk', label: 'At Risk' },
    { id: 'master-list', label: 'Master List' }
  ];
  
  return (
    <div style={{ display: 'flex', gap: '8px', marginBottom: '24px' }}>
      {tabs.map(tab => (
        <button key={tab.id} onClick={() => onViewChange(tab.id)} style={{ background: activeView === tab.id ? '#0066cc' : 'white', color: activeView === tab.id ? 'white' : '#1d1d1f', border: 'none', padding: '12px 24px', borderRadius: '8px', cursor: 'pointer', fontSize: '14px', fontWeight: '500', boxShadow: '0 1px 3px rgba(0,0,0,0.1)' }}>
          {tab.label}
        </button>
      ))}
    </div>
  );
}

function Leaderboard({ metrics, lastUpdated }) {
  const top3 = metrics.slice(0, 3);
  const inTheHunt = metrics.slice(3, 8);
  const medals = ['🥇', '🥈', '🥉'];
  
  return (
    <>
      <Section title="AM Performance Podium">
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '16px', marginTop: '20px' }}>
          {top3.map((am, idx) => (
            <AMCard key={am.name} am={am} medal={medals[idx]} isTop={idx === 0} />
          ))}
        </div>
      </Section>
      
      {inTheHunt.length > 0 && (
        <Section title="In the Hunt">
          <div style={{ display: 'flex', flexDirection: 'column', gap: '12px', marginTop: '20px' }}>
            {inTheHunt.map((am, idx) => (
              <HuntItem key={am.name} am={am} rank={idx + 4} />
            ))}
          </div>
        </Section>
      )}
      
      <Section title="All AMs Ranked by Conversion Rate" lastUpdated={lastUpdated}>
        <table style={{ width: '100%', borderCollapse: 'collapse' }}>
          <thead>
            <tr>
              {['Rank', 'Account Manager', 'Conversion Rate', 'Avg Uplift', 'Avg Contract', 'Total ARR Impact'].map(header => (
                <th key={header} style={thStyle}>{header}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {metrics.map((am, idx) => (
              <AMRow key={am.name} am={am} rank={idx + 1} isTop={idx === 0} isBottom={am.conversionRate === 0 && idx >= metrics.length - 2} />
            ))}
          </tbody>
        </table>
      </Section>
    </>
  );
}

function AMCard({ am, medal, isTop }) {
  return (
    <div style={{ background: isTop ? '#f0fdf4' : '#f5f5f7', padding: '20px', borderRadius: '8px', borderLeft: `4px solid ${isTop ? '#34c759' : '#0066cc'}` }}>
      <div style={{ fontSize: '16px', fontWeight: '600', marginBottom: '12px' }}>{medal} {am.name}</div>
      <AMMetric label="Conversion Rate" value={`${am.converted}/${am.total} (${am.conversionRate.toFixed(0)}%)`} />
      <AMMetric label="Avg Uplift" value={am.avgUplift > 0 ? `${am.avgUplift.toFixed(1)}%` : '—'} />
      <AMMetric label="Avg Contract" value={am.avgContract > 0 ? `${am.avgContract.toFixed(1)} years` : '—'} />
      <AMMetric label="Total ARR Impact" value={`£${am.totalARR.toLocaleString('en-GB', {maximumFractionDigits: 0})}`} />
      <div style={{ width: '100%', height: '8px', background: '#e5e5e7', borderRadius: '4px', overflow: 'hidden', marginTop: '12px' }}>
        <div style={{ height: '100%', width: `${am.conversionRate}%`, background: isTop ? '#34c759' : '#ff9500', borderRadius: '4px' }}></div>
      </div>
    </div>
  );
}

function AMMetric({ label, value }) {
  return (
    <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '8px', fontSize: '13px' }}>
      <span style={{ color: '#86868b' }}>{label}</span>
      <span style={{ fontWeight: '600' }}>{value}</span>
    </div>
  );
}

function HuntItem({ am, rank }) {
  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: '20px', padding: '16px 20px', background: '#fafafa', borderRadius: '6px', borderLeft: '3px solid #0066cc' }}>
      <div style={{ fontSize: '18px', fontWeight: '700', color: '#86868b', minWidth: '36px' }}>#{rank}</div>
      <div style={{ flex: 1 }}>
        <div style={{ fontSize: '15px', fontWeight: '600', color: '#1d1d1f', marginBottom: '6px' }}>{am.name}</div>
        <div style={{ fontSize: '12px', color: '#86868b', display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <span>{am.converted}/{am.total} ({am.conversionRate.toFixed(0)}%)</span>
          <span>•</span>
          <span>Avg Uplift: {am.avgUplift > 0 ? `${am.avgUplift.toFixed(1)}%` : '—'}</span>
          <span>•</span>
          <span>{am.avgContract > 0 ? `${am.avgContract.toFixed(1)} yrs` : '—'}</span>
          <span>•</span>
          <span>£{am.totalARR.toLocaleString('en-GB', {maximumFractionDigits: 0})}</span>
        </div>
      </div>
      <div style={{ width: '120px' }}>
        <div style={{ width: '100%', height: '6px', background: '#e5e5e7', borderRadius: '3px', overflow: 'hidden' }}>
          <div style={{ height: '100%', width: `${am.conversionRate}%`, background: '#0066cc', borderRadius: '3px' }}></div>
        </div>
      </div>
    </div>
  );
}

function AMRow({ am, rank, isTop, isBottom }) {
  const bgColor = isTop ? '#f0fdf4' : isBottom ? '#ffe5e5' : 'transparent';
  const bold = rank <= 3;
  
  return (
    <tr style={{ background: bgColor }}>
      <td style={{ ...tdStyle, fontWeight: bold ? '600' : 'normal' }}>{rank}</td>
      <td style={{ ...tdStyle, fontWeight: bold ? '600' : 'normal' }}>{am.name}</td>
      <td style={tdStyle}>{am.converted}/{am.total} ({am.conversionRate.toFixed(0)}%)</td>
      <td style={tdStyle}>{am.avgUplift > 0 ? `${am.avgUplift.toFixed(1)}%` : '—'}</td>
      <td style={tdStyle}>{am.avgContract > 0 ? `${am.avgContract.toFixed(1)} years` : '—'}</td>
      <td style={tdStyle}>£{am.totalARR.toLocaleString('en-GB', {maximumFractionDigits: 0})}</td>
    </tr>
  );
}

function ProgressOverview({ data, lastUpdated }) {
  const total = data.length;
  const converted = data.filter(r => r.evoStatus === 'Converted').length;
  const engaged = data.filter(r => r.evoStatus === 'Engaged').length;
  const notEngaged = data.filter(r => r.evoStatus === 'Not Engaged').length;
  const refused = data.filter(r => r.evoStatus === 'Refused').length;
  
  const conversionRate = total > 0 ? (converted / total * 100).toFixed(0) : 0;
  const convertedRows = data.filter(r => r.evoStatus === 'Converted' && r.uplift);
  const totalARRUplift = convertedRows.reduce((sum, r) => sum + (r.spend * r.uplift / 100), 0);
  const avgContract = convertedRows.length > 0 ? convertedRows.reduce((sum, r) => sum + (r.contractLength || 0), 0) / convertedRows.length : 0;
  
  return (
    <>
      <Section title="Overall Progress">
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginTop: '20px' }}>
          <StatCard label="Overall Conversion Rate" value={`${conversionRate}%`} />
          <StatCard label="Total ARR Uplift" value={`£${(totalARRUplift/1000).toFixed(1)}k`} />
          <StatCard label="Avg Contract Length" value={`${avgContract.toFixed(1)} yrs`} />
          <StatCard label="Accounts Remaining" value={total - converted} />
        </div>
      </Section>
      
      <Section title="Conversion Status Breakdown" lastUpdated={lastUpdated}>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginTop: '20px' }}>
          <StatCard label="Converted" value={converted} color="#34c759" bg="#f0fdf4" />
          <StatCard label="Engaged" value={engaged} color="#ff9500" bg="#fff8e6" />
          <StatCard label="Not Engaged" value={notEngaged} color="#ff3b30" bg="#ffe5e5" />
          <StatCard label="Refused" value={refused} color="#86868b" bg="#f5f5f7" />
        </div>
      </Section>
    </>
  );
}

function StatCard({ label, value, color, bg }) {
  return (
    <div style={{ background: bg || '#f5f5f7', padding: '20px', borderRadius: '8px', borderLeft: color ? `4px solid ${color}` : 'none' }}>
      <div style={{ fontSize: '12px', color: '#86868b', textTransform: 'uppercase', letterSpacing: '0.5px', marginBottom: '8px' }}>{label}</div>
      <div style={{ fontSize: '32px', fontWeight: '600' }}>{value}</div>
    </div>
  );
}

function AtRisk({ data, lastUpdated }) {
  const notEngaged = data.filter(r => r.evoStatus === 'Not Engaged');
  const engaged = data.filter(r => r.evoStatus === 'Engaged');
  
  return (
    <>
      {notEngaged.length > 0 && (
        <>
          <div style={{ background: '#ffe5e5', borderLeft: '4px solid #ff3b30', padding: '16px 20px', borderRadius: '8px', marginBottom: '16px', fontSize: '14px' }}>
            <strong>Critical:</strong> {notEngaged.length} accounts not yet engaged with renewal approaching
          </div>
          <Section title="Not Engaged - Immediate Action Required">
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  {['Account Name', 'Spend', 'Contract End Date', 'Account Manager'].map(h => <th key={h} style={thStyle}>{h}</th>)}
                </tr>
              </thead>
              <tbody>
                {notEngaged.map(row => (
                  <AtRiskRow key={row.accountName} row={row} bgColor="#ffe5e5" />
                ))}
              </tbody>
            </table>
          </Section>
        </>
      )}
      
      {engaged.length > 0 && (
        <>
          <div style={{ background: '#fff3cd', borderLeft: '4px solid #ff9500', padding: '16px 20px', borderRadius: '8px', marginBottom: '16px', fontSize: '14px' }}>
            <strong>Attention:</strong> {engaged.length} accounts currently engaged
          </div>
          <Section title="Engaged Accounts" lastUpdated={lastUpdated}>
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  {['Account Name', 'Spend', 'Contract End Date', 'Engagement Date', 'Account Manager'].map(h => <th key={h} style={thStyle}>{h}</th>)}
                </tr>
              </thead>
              <tbody>
                {engaged.map(row => (
                  <tr key={row.accountName} style={{ background: '#fff8e6' }}>
                    <td style={tdStyle}>{row.accountName}</td>
                    <td style={tdStyle}>£{row.spend.toLocaleString('en-GB', {maximumFractionDigits: 0})}</td>
                    <td style={tdStyle}>{row.renewalDateParsed ? row.renewalDateParsed.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : row.renewalDate}</td>
                    <td style={tdStyle}>{row.engagementDate || '—'}</td>
                    <td style={tdStyle}>{row.am}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </Section>
        </>
      )}
    </>
  );
}

function AtRiskRow({ row, bgColor }) {
  const formattedDate = row.renewalDateParsed ? 
    row.renewalDateParsed.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : 
    row.renewalDate;
  
  return (
    <tr style={{ background: bgColor }}>
      <td style={tdStyle}>{row.accountName}</td>
      <td style={tdStyle}>£{row.spend.toLocaleString('en-GB', {maximumFractionDigits: 0})}</td>
      <td style={tdStyle}>{formattedDate}</td>
      <td style={tdStyle}>{row.am}</td>
    </tr>
  );
}

function MasterList({ data, lastUpdated }) {
  return (
    <Section title="Complete Account List" lastUpdated={lastUpdated}>
      <table style={{ width: '100%', borderCollapse: 'collapse' }}>
        <thead>
          <tr>
            {['Account Name', 'Spend', 'Contract End Date', 'Salesforce Link', 'C&B', 'Evo Status', 'Uplift %', 'Contract Length', 'AM'].map(h => <th key={h} style={thStyle}>{h}</th>)}
          </tr>
        </thead>
        <tbody>
          {data.map(row => (
            <MasterListRow key={row.accountName} row={row} />
          ))}
        </tbody>
      </table>
    </Section>
  );
}

function MasterListRow({ row }) {
  const statusClass = {
    'Not Engaged': '#ff3b30',
    'Engaged': '#ff9500',
    'Converted': '#34c759',
    'Refused': '#86868b'
  }[row.evoStatus] || '#86868b';
  
  const formattedDate = row.renewalDateParsed ? 
    row.renewalDateParsed.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : 
    row.renewalDate;
  
  return (
    <tr>
      <td style={tdStyle}>{row.accountName}</td>
      <td style={tdStyle}>£{row.spend.toLocaleString('en-GB', {maximumFractionDigits: 0})}</td>
      <td style={tdStyle}>{formattedDate}</td>
      <td style={tdStyle}><a href={row.oppLink} target="_blank" rel="noopener noreferrer" style={linkButtonStyle}>View</a></td>
      <td style={tdStyle}><a href={row.cbLink} target="_blank" rel="noopener noreferrer" style={linkButtonStyle}>View</a></td>
      <td style={tdStyle}>
        <span style={{ display: 'inline-block', width: '12px', height: '12px', borderRadius: '50%', background: statusClass, marginRight: '8px' }}></span>
        {row.evoStatus}
      </td>
      <td style={tdStyle}>{row.uplift ? `${row.uplift.toFixed(1)}%` : '—'}</td>
      <td style={tdStyle}>{row.contractLength ? `${row.contractLength.toFixed(1)} years` : '—'}</td>
      <td style={tdStyle}>{row.am}</td>
    </tr>
  );
}

function Section({ title, children, lastUpdated }) {
  return (
    <div style={{ background: 'white', padding: '32px', borderRadius: '8px', marginBottom: '24px', boxShadow: '0 1px 3px rgba(0,0,0,0.1)' }}>
      <div style={{ fontSize: '20px', fontWeight: '600', marginBottom: '20px', paddingBottom: '12px', borderBottom: '1px solid #e5e5e7' }}>{title}</div>
      {children}
      {lastUpdated && <div style={{ textAlign: 'right', color: '#86868b', fontSize: '12px', marginTop: '16px' }}>Last updated: {lastUpdated}</div>}
    </div>
  );
}

const inputStyle = {
  padding: '10px 14px',
  border: '1px solid #e5e5e7',
  borderRadius: '6px',
  background: 'white',
  fontSize: '14px',
  color: '#1d1d1f',
  height: '40px',
  boxSizing: 'border-box'
};

const labelStyle = {
  fontSize: '12px',
  fontWeight: '600',
  color: '#86868b',
  textTransform: 'uppercase',
  letterSpacing: '0.5px'
};

const buttonStyle = {
  padding: '10px 20px',
  border: '1px solid #e5e5e7',
  borderRadius: '6px',
  fontSize: '14px',
  fontWeight: '500',
  cursor: 'pointer',
  transition: 'all 0.2s ease'
};

const thStyle = {
  textAlign: 'left',
  padding: '12px',
  fontSize: '12px',
  fontWeight: '600',
  color: '#86868b',
  textTransform: 'uppercase',
  letterSpacing: '0.5px',
  borderBottom: '1px solid #e5e5e7'
};

const tdStyle = {
  padding: '16px 12px',
  borderBottom: '1px solid #f5f5f7',
  fontSize: '14px'
};

const linkButtonStyle = {
  display: 'inline-block',
  padding: '6px 12px',
  background: '#f5f5f7',
  border: '1px solid #e5e5e7',
  borderRadius: '4px',
  color: '#0066cc',
  textDecoration: 'none',
  fontSize: '12px',
  fontWeight: '500'
};