import ast
import json
import io
import pathlib
import csv
import math
import os
import requests
import urllib.parse
import datetime as dt
import pandas as pd
from pypdf import PdfReader
import re
import yfinance as yf
import sys
from functools import lru_cache

# Load exact production definitions without executing Streamlit UI.
tree=ast.parse(pathlib.Path('app.py').read_text(encoding='utf-8'))
names={'emission_adjustment','investment_score','show','roic_company_data','GROUPS','CAT','ADDITIONAL_COMPANIES','ALL_COMPANIES','INVESTMENT_TICKERS','BANK_TICKERS','INSURANCE_TICKERS','PROPERTY_TICKERS','VOLATI_Q3_2026','REPORTED_NAV','current_reported_nav','VALUATION_PROFILES','PROFILE_TICKERS','PROFILE_BY_SYMBOL','RESEARCH_TICKERS','HYBRID_PHARMA_TICKERS','ESTABLISHED_PHARMA_TICKERS','KNOWN_GROUP_BY_TICKER','ADDITIONAL_GROUP_FALLBACK','numeric','primary_model_tax_fcff','val','fx_rate','ecb_exchange_rates','borsapi_instruments','borsapi_instrument','borsapi_instrument_events','borsapi_reports','borsapi_history','borsapi_annual_frames','borsapi_r12_records','borsapi_r12_response','matched_primary_quarter_components','borsapi_quarter_components','verified_r12_periods','request_borsdata','borsapi_market_cap_map','bd_field','bd_alias_conflict','primary_ebita_components_conflict','yahoo_isin_reverse_match','yahoo_identity_matches','matched_yahoo_quote','yahoo_annual_statements','yahoo_r12_bridge','matched_yahoo_r12','comparable_yahoo_periods','comparable_yahoo_balance_periods','nordea_annual_common_equity','fill_matching_statement_periods','abb_r12_ebita','cynca_continuing_cash_reference','garo_r12_cash_reference','xano_r12_cash_reference','yubico_r12_cash_reference','nibe_r12_cash_reference','systemair_r12_cash_reference','fenix_r12_cash_reference','storytel_r12_cash_reference','karnov_r12_cash_reference','nolato_r12_cash_reference','official_r12_fcff','reported_operating_metrics','overview_verified_market_ev_ebita','overview_current_report','overview_xano_issuer_cfo','overview_fenix_issuer_cfo','trailing_dividend_yield','report_ebita_extract','avanza_market_snapshot','verified_capitalization','fetch','operating_valuation_profile','comparable_ev_ebita','verified_market_ev_ebita','valuation_category','matched_annual_bank_roe','matched_annual_common_profit','matched_current_annual_period','reverse_dcf_market_ev','finite_dcf_enterprise','valuation_engine'}
nodes=[]
for node in tree.body:
    if isinstance(node,ast.FunctionDef) and node.name in names:
        node.decorator_list=[]
        nodes.append(node)
    elif isinstance(node,ast.Assign) and any(isinstance(t,ast.Name) and t.id in names for t in node.targets):
        nodes.append(node)
    elif isinstance(node,ast.Expr) and ast.unparse(node).startswith(('KNOWN_GROUP_BY_TICKER.update(','VALUATION_PROFILES.update(','PROFILE_BY_SYMBOL.update(')):
        nodes.append(node)
exec(compile(ast.Module(body=nodes,type_ignores=[]),'app.py','exec'))
fx_rate=lru_cache(maxsize=128)(fx_rate)
yahoo_isin_reverse_match=lru_cache(maxsize=512)(yahoo_isin_reverse_match)
roic_company_data=lru_cache(maxsize=256)(roic_company_data)
def roic_key():
    return os.environ.get('ROIC_API_KEY','').strip()

def borsapi_key():
    # CI does not have Streamlit Secrets. Do not require credentials for mathematical tests.
    return os.environ.get('BORSAPI_API_KEY','').strip()

production_adapters={name:globals()[name] for name in ('borsapi_instruments','borsapi_instrument','borsapi_reports','borsapi_history','borsapi_annual_frames','borsapi_r12_records','borsapi_r12_response','borsapi_quarter_components','borsapi_market_cap_map','avanza_market_snapshot','verified_capitalization')}

def borsapi_instrument(symbol, api_key):
    return {},'Offline audit'

def borsapi_reports(symbol, api_key):
    # Deterministic offline fallback; integration is tested separately.
    return {}, 'Börsdata API unavailable in offline audit'

def borsapi_history(symbol, api_key):
    return pd.DataFrame(), 'Börsdata API unavailable in offline audit'

def borsapi_annual_frames(symbol, api_key):
    return None, 'Börsdata API unavailable in offline audit'

def borsapi_r12_response(symbol, api_key):
    return [],'Offline audit'

def borsapi_quarter_components(symbol, api_key, record, period):
    return {}

def borsapi_r12_records(symbol, api_key):
    # Offline audit: R12 endpoint is unavailable without credentials.
    return []

def borsapi_instruments(api_key):
    return [],'Offline audit'
def borsapi_market_cap_map(api_key):
    return {},'Offline audit'
def avanza_market_snapshot(symbol):
    return {},'Offline audit'
def verified_capitalization(symbol,info,quick,fin,history):
    return {'market_cap':None,'shares':None,'source':'Offline audit','warnings':[],'verified':False}
def live_audit_adapters(adapters):
    # Unlike Streamlit's data cache, functools.lru_cache requires hashable
    # arguments. Reconciliation receives an entire R12 dict; capitalization
    # receives DataFrames. Do not cache these by incomplete identity keys.
    uncached={'verified_capitalization','borsapi_annual_frames','borsapi_quarter_components'}
    return {name:adapter if name in uncached else lru_cache(maxsize=512)(adapter)
            for name,adapter in adapters.items()}

def avanza_registry_identity_matches(entry, snapshot):
    # Compare independently observed listing evidence, including actual API ticker.
    normalize=lambda value: re.sub(r'[^A-Z0-9]','',str(value or '').upper())
    return bool(snapshot.get('verified') and entry.get('orderbook_id') and
                str(entry['orderbook_id'])==str(snapshot.get('id')) and
                entry.get('isin') and entry['isin']==snapshot.get('isin') and
                entry.get('currency') and entry['currency']==snapshot.get('currency') and
                entry.get('market_code') and entry['market_code']==snapshot.get('market') and
                normalize(entry.get('ticker')) and normalize(entry.get('ticker'))==normalize(snapshot.get('ticker')))

def selected_price_diagnostic(info, valuation, history, snapshot, registry_match, now):
    """Check the price actually used by the valuation, not merely an available quote."""
    price=numeric(valuation.get('price'))
    primary=numeric(info.get('currentPrice'))
    source=str(info.get('_price_source') or '')
    if price is None or price<=0 or primary is None or not math.isclose(price,primary,rel_tol=1e-10):
        return 'missing-or-inconsistent-model-price'
    if not registry_match or valuation.get('currency')!=snapshot.get('currency') or info.get('currency')!=snapshot.get('currency'):
        return 'unverified-listing-or-currency'
    avprice=numeric(snapshot.get('price'))
    stamp=numeric(snapshot.get('quote_timestamp'))
    fresh=(snapshot.get('quote_status')=='fresh' and avprice is not None and avprice>0 and
           stamp is not None and 0<=now.timestamp()-stamp/1000<=7*86400)
    if source.startswith('Börsdata Pro+ (stängning '):
        if history.empty or 'Close' not in history.columns or not history.index.is_unique or not history.index.is_monotonic_increasing:
            return 'unverified-primary-history'
        date=history.index[-1].date()
        close=numeric(history.Close.iloc[-1])
        if (source!='Börsdata Pro+ (stängning '+str(date)+')' or
            not 0<=(now.date()-date).days<=7 or close is None or close<=0 or
            not math.isclose(price,close,rel_tol=1e-10)):
            return 'unverified-primary-close'
        if not fresh: return 'avanza-cross-check-unavailable'
        if abs(avprice/price-1)>0.05: return 'cross-source-price-divergence'
        return 'primary-verified'
    if source=='Avanza (reserv)':
        return 'avanza-verified' if fresh and math.isclose(price,avprice,rel_tol=1e-10) else 'unverified-avanza-reserve'
    if source.startswith('Yahoo Finance (matchad reserv,'):
        # With a fresh verified Avanza quote, Yahoo must never win the fallback order.
        return 'fallback-order-conflict' if fresh else 'avanza-cross-check-unavailable'
    return 'unknown-price-source'

def divergent_quote_date_diagnostic(history, snapshot):
    """Distinguish different trading dates without disclosing licensed quotes.
    This is diagnostic only: a newer quote does not clear the divergence gate.
    """
    stamp=numeric(snapshot.get('quote_timestamp'))
    if stamp is None or history.empty or not isinstance(history.index,pd.DatetimeIndex):
        return 'date-unavailable'
    try:
        # The active universe uses Stockholm/Copenhagen local trading dates.
        from zoneinfo import ZoneInfo
        local=ZoneInfo('Europe/Stockholm')
        quote_date=dt.datetime.fromtimestamp(stamp/1000,dt.timezone.utc).astimezone(local).date()
        primary=history.index[-1]
        if primary.tzinfo is not None:
            primary=primary.tz_convert(local)
        close_date=primary.date()
        return ('same-trading-date' if quote_date==close_date else
                'avanza-newer-date' if quote_date>close_date else 'avanza-older-date')
    except (ValueError,TypeError,OverflowError,OSError):
        return 'date-unavailable'

def operating_gap_diagnostics(record, valuation, today):
    """Report only fixed availability/consistency labels, not licensed values."""
    inputs=valuation.get('operating_inputs',valuation.get('inputs',{}))
    evidence=valuation.get('r12_ebita_evidence') or {}
    fields=('revenues','net_Sales','operating_Income','ebita',
            'amortization_Of_Intangibles','depreciation_And_Amortization',
            'capital_Expenditure','change_In_Working_Capital',
            'cash_Flow_From_Operating_Activities','net_Debt')
    if not record:
        period_status='missing'
        currency_status='missing'
    else:
        date=pd.to_datetime(record.get('report_End_Date') or record.get('reportEndDate'),errors='coerce',utc=True)
        if pd.isna(date):
            period_status='invalid'
        else:
            report_date=date.date()
            model_period=valuation.get('operating_period',valuation.get('period'))
            period_status=('future-or-stale' if not 0<=(today-report_date).days<=180 else
                           'model-period-mismatch' if str(model_period)[:10]!=str(report_date) else 'match')
        currency=str(record.get('currency') or '').upper()
        model_currency=str(valuation.get('report_currency') or '').upper()
        currency_status='missing' if not currency or not model_currency else 'match' if currency==model_currency else 'mismatch'
    # Evidence may exist without a comparable EV/EBITA or a usable model.
    return {'period':period_status,'currency':currency_status,
            'primary_fields_missing':[k for k in fields if bd_field(record,k) is None],
            'matched_ebita_evidence':bool(evidence),
            'r12_ebita_conflict':valuation.get('r12_ebita_conflict') is True,
            'model_ebita_present':numeric(inputs.get('EBITA')) is not None or numeric(inputs.get('EBITA (beräknad)')) is not None,
            'model_fcff_status':('missing' if numeric(inputs.get('FCFF')) is None else 'nonpositive' if numeric(inputs.get('FCFF'))<=0 else 'positive'),
            'r12_integrity_rejected':bool(valuation.get('r12_integrity_block')),
            'model_debt_present':numeric(inputs.get('Nettoskuld')) is not None,
            'operating_ev_bridge_status':valuation.get('operating_ev_bridge_status') if valuation.get('operating_ev_bridge_status') in ('available','unavailable') else 'not-assessed',
            'model_fx_present':numeric(inputs.get('Valutakurs')) is not None,
            'model_shares_present':numeric(inputs.get('Antal aktier')) is not None,
            'historical_cash_only':valuation.get('reported_fcf_reference') is not None,
            'ev_model_present':'EV/EBITA' in valuation.get('models',{}),
            'dcf_model_present':'DCF' in valuation.get('models',{})}

def historical_cash_reference_diagnostics(symbol, record, period):
    """Classify filing-anchor gaps without printing licensed provider values."""
    # Public Q3 report anchors, identical to the production filing helpers.
    specs={
        'GARO.ST':(1045.4,-147.5,32.0,0.3,garo_r12_cash_reference),
        'XANO-B.ST':(3299,206,201,1.5,xano_r12_cash_reference),
        'CYNCA.ST':(2255,-33,125,1,cynca_continuing_cash_reference),
        'YUBICO.ST':(2279.5,279.1,416.3,0.3,yubico_r12_cash_reference),
        'NIBE-B.ST':(42731,4884,6426,1.5,nibe_r12_cash_reference),
        'SYSR.ST':(12690,1177,1128,1.5,systemair_r12_cash_reference),
        'FOI-B.ST':(708.7,31.6,64.0,0.3,fenix_r12_cash_reference),
        'STORY-B.ST':(4326.8,516.0,800.5,0.3,storytel_r12_cash_reference),
        'KAR.ST':(2549.0,1161.1,414.2,0.3,karnov_r12_cash_reference),
        'NOLA-B.ST':(9583,954,1154,1.5,nolato_r12_cash_reference),
    }
    if symbol not in specs: return {}
    if not record: return {'record':'missing'}
    sales,ebit,cfo,tol,matcher=specs[symbol]
    def check(field, expected):
        value=bd_field(record,field)
        return 'missing' if value is None else 'match' if abs(value-expected)<=tol else 'mismatch'
    revenue_check=check('revenues',sales)
    if symbol=='GARO.ST' and revenue_check=='mismatch' and check('net_Sales',sales)=='match':
        if any(check('revenues',v)=='match' for v in (1047.2,1048.2)):
            revenue_check='documented operating-income alias'
    if symbol=='NIBE-B.ST' and revenue_check=='mismatch' and check('net_Sales',sales)=='match' and check('revenues',43230)=='match':
        revenue_check='documented operating-income alias'
    if symbol=='SYSR.ST' and revenue_check=='mismatch' and check('net_Sales',sales)=='match' and check('revenues',12925)=='match':
        revenue_check='documented operating-income alias'
    if symbol=='FOI-B.ST' and revenue_check=='mismatch' and check('net_Sales',sales)=='match' and check('revenues',719.8)=='match':
        revenue_check='documented operating-income alias'
    if symbol=='STORY-B.ST' and revenue_check=='mismatch' and check('net_Sales',sales)=='match' and check('revenues',4361.5)=='match':
        revenue_check='documented operating-income alias'
    # Diagnostic only: a match to another public subtotal or time window is
    # not a reconciled R12 CFO. Never accept it as FCFF or replace the input.
    subtotal_candidates={}
    if symbol=='XANO-B.ST':
        # Q3 2026 p.9: consolidated cash flow, SEK m.
        subtotal_candidates={'R12 before working capital':285,'R12 after net investing':42,
                             'R12 excluding acquisitions':107,'nine months 2026':66,
                             'third quarter 2026':92,'full year 2025':444,
                             'nine months 2025':309,'third quarter 2025':161}
    elif symbol=='GARO.ST':
        # Q3 2026 pp.13,16: consolidated income and cash flows, SEK m.
        subtotal_candidates={'R12 before working capital':14.9,'R12 after net investing':9.3,
                             'R12 excluding acquisitions':10.8,'nine months 2026':-5.0,
                             'third quarter 2026':-10.8,'full year 2025':57.9}
    alternatives=[label for label,value in subtotal_candidates.items()
                  if check('cash_Flow_From_Operating_Activities',value)=='match']
    revenue_alternatives=[]
    if symbol=='GARO.ST':
        revenue_alternatives=[label for label,value in
            {'net sales plus capitalized production':1046.4,'prior full-year net sales':1043.5,
             'prior full-year operating income':1046.0,'nine months net sales':784.4}.items()
            if check('revenues',value)=='match']
    return {
        'other_public_cash_subtotals':alternatives,
        'other_public_revenue_subtotals':revenue_alternatives,
        'period':'match' if str(period)[:10]==('2026-07-31' if symbol=='SYSR.ST' else '2026-09-30') else 'mismatch',
        'currency':'match' if str(record.get('currency') or '').upper()==('EUR' if symbol=='FOI-B.ST' else 'SEK') else 'mismatch',
        'revenues':revenue_check,
        'net_sales':check('net_Sales',sales),
        'ebit':check('operating_Income',ebit),
        'cfo':check('cash_Flow_From_Operating_Activities',cfo),
        'filing_match':bool(matcher(record,period)),
    }

def probe_dividend_yield_present(symbol, info, quick, model):
    """Use the same price, report currency and integrity gates as the overview."""
    if model.get('r12_integrity_block') or info.get('_r12_integrity_rejected'):
        return False
    value,period=trailing_dividend_yield(symbol,model.get('price'),info.get('financialCurrency'),
                                         info.get('currency') or quick.get('currency'))
    return value is not None and period is not None


def tests():
    # Exercise the actual probe adapter offline, including its loaded report-date dependency.
    assert overview_current_report('SEK','SEK','2026-09-30','2026-12-05')
    assert not probe_dividend_yield_present('STOR-B.ST',{'financialCurrency':'SEK','currency':'SEK'}, {}, {'price':11.10})
    original=globals()['trailing_dividend_yield']
    try:
        def fixture(symbol,price,report,trade):
            assert (symbol,price,report,trade)==('STOR-B.ST',11.10,'EUR','SEK')
            return 0.0,'2026-09-30'
        globals()['trailing_dividend_yield']=fixture
        info={'financialCurrency':'EUR'}
        quick={'currency':'SEK'}
        model={'price':11.10}
        assert probe_dividend_yield_present('STOR-B.ST',info,quick,model)
        assert not probe_dividend_yield_present('STOR-B.ST',info,quick,{**model,'r12_integrity_block':True})
        assert not probe_dividend_yield_present('STOR-B.ST',{**info,'_r12_integrity_rejected':True},quick,model)
    finally:
        globals()['trailing_dividend_yield']=original
    # Diagnostic labels must distinguish zero from missing, and stale data from
    # a current period that the model did not actually consume.
    record={'report_End_Date':'2026-09-30','currency':'SEK','ebita':0,
            'operating_Income':10,'net_Debt':0,'capital_Expenditure':0}
    model={'report_currency':'SEK','operating_period':'2026-09-30',
           'operating_inputs':{'Nettoskuld':0,'Valutakurs':1,'Antal aktier':100},
           'models':{'DCF':5},'r12_ebita_evidence':{'value':0}}
    today=dt.date(2026,12,5)
    diagnostic=operating_gap_diagnostics(record,model,today)
    assert diagnostic['period']=='match' and diagnostic['currency']=='match'
    assert 'ebita' not in diagnostic['primary_fields_missing'] and 'net_Debt' not in diagnostic['primary_fields_missing']
    assert 'amortization_Of_Intangibles' in diagnostic['primary_fields_missing']
    assert diagnostic['model_debt_present'] and diagnostic['matched_ebita_evidence']
    assert diagnostic['operating_ev_bridge_status']=='not-assessed'
    assert operating_gap_diagnostics(record,{**model,'operating_ev_bridge_status':'available'},today)['operating_ev_bridge_status']=='available'
    blocked=operating_gap_diagnostics(record,{**model,'operating_ev_bridge_status':'unavailable'},today)
    assert blocked['model_debt_present'] and blocked['operating_ev_bridge_status']=='unavailable'
    assert diagnostic['dcf_model_present'] and not diagnostic['ev_model_present']
    assert diagnostic['model_fcff_status']=='missing' and not diagnostic['model_ebita_present']
    conflicted={**model,'r12_ebita_conflict':True,'operating_inputs':{'FCFF':0}}
    assert operating_gap_diagnostics(record,conflicted,today)['r12_ebita_conflict']
    assert operating_gap_diagnostics(record,conflicted,today)['model_fcff_status']=='nonpositive'
    assert operating_gap_diagnostics(record,{**model,'operating_inputs':{'FCFF':1,'EBITA':0}},today)['model_ebita_present']
    assert operating_gap_diagnostics(record,{**model,'operating_inputs':{'FCFF':1}},today)['model_fcff_status']=='positive'
    assert operating_gap_diagnostics(record,{**model,'operating_period':'2026-06-30'},today)['period']=='model-period-mismatch'
    assert operating_gap_diagnostics({**record,'currency':'EUR'},model,today)['currency']=='mismatch'
    assert operating_gap_diagnostics({**record,'report_End_Date':'2025-12-31'},model,today)['period']=='future-or-stale'
    assert operating_gap_diagnostics({**record,'report_End_Date':'broken'},model,today)['period']=='invalid'
    assert operating_gap_diagnostics({},model,today)['period']=='missing'
    # Verify the price actually consumed by the model independently of identity coverage.
    now=dt.datetime(2026,12,4,20,tzinfo=dt.timezone.utc)
    quote={'quote_status':'fresh','price':100,'quote_timestamp':now.timestamp()*1000,'currency':'SEK'}
    h=pd.DataFrame({'Close':[100.]},index=pd.DatetimeIndex(['2026-12-04']))
    i={'currentPrice':100,'currency':'SEK','_price_source':'Börsdata Pro+ (stängning 2026-12-04)'}
    v={'price':100,'currency':'SEK'}
    assert selected_price_diagnostic(i,v,h,quote,True,now)=='primary-verified'
    assert selected_price_diagnostic(i,{**v,'price':101},h,quote,True,now)=='missing-or-inconsistent-model-price'
    assert selected_price_diagnostic(i,{**v,'currency':'EUR'},h,quote,True,now)=='unverified-listing-or-currency'
    assert selected_price_diagnostic(i,v,h,quote,False,now)=='unverified-listing-or-currency'
    assert selected_price_diagnostic(i,v,h,{**quote,'price':110},True,now)=='cross-source-price-divergence'
    assert divergent_quote_date_diagnostic(h,quote)=='same-trading-date'
    assert divergent_quote_date_diagnostic(h,{**quote,'quote_timestamp':(now+dt.timedelta(days=1)).timestamp()*1000})=='avanza-newer-date'
    assert divergent_quote_date_diagnostic(h,{**quote,'quote_timestamp':(now-dt.timedelta(days=1)).timestamp()*1000})=='avanza-older-date'
    assert divergent_quote_date_diagnostic(h,{})=='date-unavailable'
    assert divergent_quote_date_diagnostic(pd.DataFrame(),quote)=='date-unavailable'
    assert selected_price_diagnostic(i,v,h,{**quote,'quote_status':'stale_timestamp'},True,now)=='avanza-cross-check-unavailable'
    assert selected_price_diagnostic({**i,'_price_source':'Börsdata Pro+ (stängning 2026-12-03)'},v,h,quote,True,now)=='unverified-primary-close'
    assert selected_price_diagnostic({**i,'_price_source':'Avanza (reserv)'},v,h,quote,True,now)=='avanza-verified'
    assert selected_price_diagnostic({**i,'_price_source':'Yahoo Finance (matchad reserv, stängning 2026-12-04)'},v,h,quote,True,now)=='fallback-order-conflict'
    entry={'orderbook_id':'123','isin':'SE0011337708','currency':'SEK','market_code':'XSTO','ticker':'AAK B'}
    snapshot={'verified':True,'id':'123','isin':'SE0011337708','currency':'SEK','market':'XSTO','ticker':'AAK-B'}
    assert avanza_registry_identity_matches(entry,snapshot)
    for key,value in [('verified',False),('id','124'),('isin','SE0000000000'),('currency','EUR'),('market','FNSE'),('ticker','AAK A'),('ticker',None)]:
        assert not avanza_registry_identity_matches(entry,{**snapshot,key:value})
    # Exercise the actual live setup, not only the pure reconciliation function.
    # Different records for the same instrument/period must not reuse a result.
    calls=[]
    def reconcile(symbol,key,record,period):
        calls.append(record['revenues'])
        return {'revenues':record['revenues']}
    def lookup(symbol,key):
        return symbol
    adapters=live_audit_adapters({'borsapi_quarter_components':reconcile,
                                  'borsapi_instrument':lookup})
    for value in (100,200):
        assert adapters['borsapi_quarter_components']('AAK.ST','test',{'revenues':value},'2026-09-30')=={'revenues':value}
    assert calls==[100,200]
    assert adapters['borsapi_instrument']('AAK.ST','test')=='AAK.ST'
    assert adapters['borsapi_instrument']('AAK.ST','test')=='AAK.ST'
    assert adapters['borsapi_instrument'].cache_info().hits==1
    # Filing-backed FCFF is independent of unavailable separate EBITA.
    true_record={'currency':'SEK','revenues':1706.674,'net_Sales':1669.792,'operating_Income':319.403,'cash_Flow_From_Operating_Activities':390.495}
    true_fcff=official_r12_fcff('TRUE-B.ST',true_record,'2026-09-30')
    assert true_fcff and abs(true_fcff['fcff']-(319403*.794+66054-31608-62981)*1000)<1e-6
    assert 'value' not in true_fcff and 'ebita' not in true_fcff
    assert official_r12_fcff('TRUE-B.ST',dict(true_record,currency='EUR'),'2026-09-30') is None
    assert official_r12_fcff('TRUE-B.ST',true_record,'2026-06-30') is None
    assert official_r12_fcff('TRUE-B.ST',dict(true_record,cash_Flow_From_Operating_Activities=400),'2026-09-30') is None
    assert official_r12_fcff('TRUE-B.ST',dict(true_record,operating_Income=320.5),'2026-09-30') is None
    assert official_r12_fcff('TRUE-B.ST',dict(true_record,net_Sales=1700),'2026-09-30') is None
    # Exercise the exact IFRS 5 scope helper in the extracted live namespace.
    cynca_record={'currency':'SEK','revenues':2255,'net_Sales':2255,'operating_Income':-33,'cash_Flow_From_Operating_Activities':125}
    scope=cynca_continuing_cash_reference(cynca_record,'2026-09-30')
    assert scope and scope['continuing_scope_verified'] and scope['reported_fcf']==11e6
    assert 'fcff' not in scope and 'ebita' not in scope
    assert official_r12_fcff('CYNCA.ST',cynca_record,'2026-09-30') is None
    assert cynca_continuing_cash_reference(dict(cynca_record,currency='EUR'),'2026-09-30') is None
    assert cynca_continuing_cash_reference(dict(cynca_record,revenues=3000),'2026-09-30') is None
    diagnostic=historical_cash_reference_diagnostics('CYNCA.ST',cynca_record,'2026-09-30')
    assert diagnostic=={'period':'match','currency':'match','revenues':'match','net_sales':'match','ebit':'match','cfo':'match','filing_match':True,
                        'other_public_cash_subtotals':[],'other_public_revenue_subtotals':[]}
    wrong_cfo=historical_cash_reference_diagnostics('CYNCA.ST',dict(cynca_record,cash_Flow_From_Operating_Activities=130),'2026-09-30')
    assert wrong_cfo['cfo']=='mismatch' and wrong_cfo['filing_match'] is False
    assert historical_cash_reference_diagnostics('XANO-B.ST',{},None)=={'record':'missing'}
    assert historical_cash_reference_diagnostics('ABB.ST',{},None)=={}
    # Exercise the exact NAV production helper in the extracted audit namespace.
    nav=current_reported_nav('BALD-B.ST','SEK','2026-11-27')
    assert nav and nav['nav']==97.03 and nav['date']=='2026-09-30'
    assert current_reported_nav('BALD-B.ST','EUR','2026-11-27') is None
    assert current_reported_nav('BALD-B.ST','SEK','2027-04-01') is None
    from unittest.mock import patch
    # Explicitly freeze the published report date, independent of runner clock.
    with patch.dict(globals(),{'current_reported_nav':lambda symbol,currency: nav}):
        nav_model=valuation_engine('BALD-B.ST',{'currentPrice':80,'currency':'SEK','financialCurrency':'SEK','sharesOutstanding':100,'marketCap':8000,'_cap_verified':True},pd.DataFrame(),pd.DataFrame(),pd.DataFrame(),{},pd.DataFrame(),use_roic=False)
    assert nav_model['nav_reference']==97.03 and nav_model['nav_kind']
    assert not nav_model['models'] and nav_model['target'] is None
    assert nav_model.get('upside') is None and nav_model.get('buy_limit') is None
    # Registry is a checked-in set of independently observed Avanza listing identities,
    # never a substitute for fresh detail validation in production.
    registry_path=pathlib.Path(__file__).with_name('avanza-registry.json')
    if registry_path.exists():
        import json
        registry=json.loads(registry_path.read_text(encoding='utf-8'))['listings']
        assert set(registry)==set(ALL_COMPANIES.values()), 'Avanza registry does not cover active universe'
        assert len({r['orderbook_id'] for r in registry.values()})==len(registry)
        for symbol,r in registry.items():
            assert str(r['orderbook_id']).isdigit()
            assert re.fullmatch(r'[A-Z]{2}[A-Z0-9]{9}[0-9]',r['isin'])
            assert re.sub(r'[^A-Z0-9]','',r['ticker'].upper())==re.sub(r'[^A-Z0-9]','',symbol.rsplit('.',1)[0].upper())
            assert r['currency']==('EUR' if symbol=='VSURE.ST' else 'DKK' if symbol.endswith('.CO') else 'SEK')
            assert r['market_code']==('FNSE' if symbol in ('BOKUS.ST','SUS.ST','SES.ST') else 'XCSE' if symbol.endswith('.CO') else 'XSTO')
        print('Avanza registry coverage:',len(registry),'of',len(set(ALL_COMPANIES.values())))
    # Simulate a migrated orderbook. Reject the old registry identity,
    # rediscover using Börsdata ISIN, then validate all four fields again.
    from unittest.mock import patch
    import time
    class FakeResponse:
        status_code=200
        def __init__(self,payload): self.payload=payload
        def raise_for_status(self): pass
        def json(self): return self.payload
    class FakeSession:
        def __init__(self,ambiguous=False,wrong_currency=False):
            self.headers={}
            self.ambiguous=ambiguous
            self.wrong_currency=wrong_currency
            self.searched=False
        def __enter__(self): return self
        def __exit__(self,*args): pass
        def post(self,url,json,timeout):
            assert json['query']=='SE0011337708'
            self.searched=True
            hits=[{'type':'STOCK','id':'900001'}]
            if self.ambiguous: hits.append({'type':'STOCK','id':'900002'})
            return FakeResponse({'hits':hits})
        def get(self,url,timeout):
            iid=url.rsplit('/',1)[-1]
            return FakeResponse({'orderbookId':iid,'isin':'SE0011337708' if iid.startswith('90000') else 'SE0000000000',
                'listing':{'tickerSymbol':'AAK','currency':'USD' if self.wrong_currency else 'SEK','marketPlaceCode':'XSTO'},
                'quote':{'last':123,'updated':int(time.time()*1000)}})
    with patch.dict(globals(),{'borsapi_instrument':lambda *args:({'isin':'SE0011337708','stockPriceCurrency':'SEK'},'')}):
        for ambiguous,wrong_currency in [(False,False),(True,False),(False,True)]:
            session=FakeSession(ambiguous,wrong_currency)
            with patch.object(requests,'Session',return_value=session):
                snapshot,error=production_adapters['avanza_market_snapshot']('AAK.ST')
            assert session.searched
            if ambiguous or wrong_currency:
                assert not snapshot and error
            else:
                assert not error and snapshot['id']=='900001' and snapshot['price']==123
                assert snapshot['quote_timestamp']>0 and snapshot['verified'] and snapshot['ticker']=='AAK'
    # Yahoo is a last-resort quote, never an unverified ticker lookup.
    class FakeYahooQuote:
        def __init__(self, ticker='AAK.ST', currency='SEK', exchange='STO',
                     isin='SE0011337708', age=1):
            self.profile={'symbol':ticker,'currency':currency,'exchange':exchange}
            self.isin=isin
            self.age=age
        def get_info(self): return self.profile
        def get_isin(self): return self.isin
        def history(self,**kwargs):
            assert kwargs['auto_adjust'] is False
            return pd.DataFrame({'Close':[123.]},index=[pd.Timestamp.today().normalize()-pd.Timedelta(days=self.age)])
    quote_identity={'isin':'SE0011337708','stockPriceCurrency':'SEK'}
    for overrides in ({},{'ticker':'AAK-A.ST'},{'currency':'EUR'},{'exchange':'CPH'},
                      {'isin':'SE0000000000'},{'age':8},{'age':-1}):
        with patch.object(yf,'Ticker',return_value=FakeYahooQuote(**overrides)):
            result,error=matched_yahoo_quote('AAK.ST',quote_identity,'SEK')
        if overrides: assert not result and error
        else: assert result['price']==123 and not error
    with patch.object(yf,'Ticker',return_value=FakeYahooQuote(ticker='BOKUS.ST')):
        assert not matched_yahoo_quote('BOKUS.ST',quote_identity,'SEK')[0]
    with patch.object(yf,'Ticker',side_effect=AssertionError('Unverified currency queried')):
        assert not matched_yahoo_quote('AAK.ST',{'isin':'SE0011337708'},'SEK')[0]
    # The same exact identity gate applies to annual and R12 financial reserves.
    # Currency or ticker similarity alone must never permit statement reads.
    from unittest.mock import Mock
    for overrides in ({},{'ticker':'AAK-A.ST'},{'currency':'EUR'},{'exchange':'CPH'},{'isin':'SE0000000000'}):
        listing=FakeYahooQuote(**overrides)
        listing.profile['financialCurrency']='SEK'
        assert yahoo_identity_matches(listing,listing.profile,'AAK.ST',quote_identity,'SEK','SEK') == (not overrides)
    listing=FakeYahooQuote()
    listing.profile['financialCurrency']='USD'
    assert not yahoo_identity_matches(listing,listing.profile,'AAK.ST',quote_identity,'SEK','SEK')
    wrong=Mock()
    wrong.get_info.return_value={'symbol':'AAK.ST','currency':'SEK','financialCurrency':'SEK','exchange':'STO'}
    wrong.get_isin.return_value='SE0000000000'
    with patch.dict(globals(),{'borsapi_instrument':lambda *args:(quote_identity,'')}):
        with patch.object(yf,'Ticker',return_value=wrong):
            assert yahoo_annual_statements('AAK.ST','SEK','SEK') is None
            assert matched_yahoo_r12('AAK.ST','SEK','SEK',{'currency':'SEK'},'2026-09-30')=={}
    assert abs(comparable_ev_ebita(245e6,1331e6,79406571,12,1)-20.263)<0.01
    assert comparable_ev_ebita(100,None,10,12,1) is None
    assert comparable_ev_ebita(100,1300,10,12,1) is None
    p=pd.Timestamp('2025-12-31')
    fin=pd.DataFrame({p:[1000e6,100e6,90e6]},index=['Total Revenue','EBITA','Operating Income'])
    balance=pd.DataFrame({p:[200e6]},index=['Net Debt'])
    cash=pd.DataFrame({p:[20e6,-25e6,-5e6]},index=['Depreciation And Amortization','Capital Expenditure','Change In Working Capital'])
    info={'currency':'SEK','financialCurrency':'SEK','currentPrice':100,'sharesOutstanding':10e6,'marketCap':1e9,'_cap_verified':True,'_capital_structure_verified':True,'_preferred_cap':0.0,'_common_cap':1e9}
    v=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
    assert abs(v['models']['EV/EBITA']-90)<1e-8
    # Marknadsdata utan verifierad kapitalstruktur får aldrig ge automatisk riktkurs.
    unverified=valuation_engine('VOLO-TEST.ST',{**info,'_cap_verified':False},fin,cash,balance,{},pd.DataFrame(),use_roic=False)
    assert unverified.get('target') is None
    assert not unverified.get('models')
    assert any('Börsvärde ej verifierat' in msg for msg in unverified.get('audit',[]))
    for flag in ('_cap_verified','_capital_structure_verified'):
        missing_flag={k: value for k,value in info.items() if k != flag}
        blocked=valuation_engine('VOLO-TEST.ST',{**missing_flag,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame(),use_roic=False)
        assert blocked.get('target') is None and not blocked.get('models')
        assert blocked.get('upside') is None and blocked.get('buy_limit') is None
    assert abs(v['inputs']['FCFF']-61.46e6)<1
    assert v['operating_inputs']==v['inputs']
    assert v['operating_period']==str(p)[:10]
    assert abs(v['target']-sum(v['models'].values())/len(v['models']))<1e-8
    assert valuation_category('AAK.ST')=='Rörelsedrivande bolag'
    assert operating_valuation_profile('AAK.ST')=='Livsmedelsproduktion'
    assert comparable_ev_ebita(4777e6,3134e6,259708000,11,1)>0
    # A matched partial R12 is not replaced by the old AAK snapshot.
    # In particular missing EBITA must not erase FCFF or override share count.
    r12={'currency':'SEK','report_End_Date':'2026-09-30','revenues':1000,
         'operating_Income':90,'net_Debt':200,'depreciation_And_Amortization':20,
         'capital_Expenditure':25,'change_In_Working_Capital':-5}
    original_r12=borsapi_r12_records
    original_bridge=matched_yahoo_r12
    try:
        globals()['borsapi_r12_records']=lambda *args:[r12]
        globals()['matched_yahoo_r12']=lambda *args:{}
        partial_fin=fin.drop(index='EBITA')
        partial=valuation_engine('AAK.ST',info,partial_fin,cash,balance,{},pd.DataFrame())
        assert partial['operating_period']=='2026-09-30'
        assert partial['operating_inputs']['EBIT']==90e6
        assert partial['operating_inputs']['Antal aktier']==10e6
        assert abs(partial['operating_inputs']['FCFF']-61.46e6)<1
        assert partial['operating_inputs']['Nettoskuld']==200e6
    finally:
        globals()['borsapi_r12_records']=original_r12
        globals()['matched_yahoo_r12']=original_bridge
    # A conflict in acquisition-related EBITA must not erase separately
    # matched operating cash flow. Use the actual valuation engine and public
    # filing anchors, never the disputed EBITA or an annual-period substitute.
    clas_record={'currency':'SEK','report_End_Date':'2026-07-31',
                 'revenues':12978.0,'net_Sales':12977.9,'operating_Income':1642.4,
                 'cash_Flow_From_Operating_Activities':2313.4,'ebita':1800.0}
    for ocf,expected in ((2313.4,2031.5214e6),(2000,None)):
        sample=dict(clas_record,cash_Flow_From_Operating_Activities=ocf)
        with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[sample],
                                   'borsapi_quarter_components':lambda *args:{},
                                   'matched_yahoo_r12':lambda *args:{'ebita':1700e6}}):
            conflict=valuation_engine('CLAS-B.ST',info,fin,cash,balance,{},pd.DataFrame())
        assert not conflict.get('r12_ebita_evidence')
        assert conflict['operating_period']=='2026-07-31'
        assert conflict['operating_inputs']['EBIT']==1642.4e6
        assert 'EBITA' not in conflict['operating_inputs']
        assert conflict['target'] is None and conflict['upside'] is None
        assert any('EBITA spärrad' in note for note in conflict['missing'])
        if expected is not None:
            assert abs(conflict['operating_inputs']['FCFF']-expected)<0.1
            assert conflict.get('fcff_sources') and conflict.get('fcff_note')
        else:
            assert conflict['operating_inputs']['FCFF'] is None
    # Exercise GARO through the actual extracted valuation engine.
    garo_record={'currency':'SEK','report_End_Date':'2026-09-30',
                 'revenues':1045.4,'net_Sales':1045.4,'operating_Income':-147.5,
                 'cash_Flow_From_Operating_Activities':32.0}
    with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[garo_record],
                               'borsapi_quarter_components':lambda *args:{},
                               'matched_yahoo_r12':lambda *args:{}}):
        garo=valuation_engine('GARO.ST',info,fin,cash,balance,{},pd.DataFrame())
    assert abs(garo['reported_fcf_reference']-10.8e6)<0.1
    assert garo['operating_period']=='2026-09-30'
    assert garo['operating_inputs']['FCFF'] is None
    assert garo['target'] is None and garo['upside'] is None
    for revenue in (1047.2,1048.2):
        alias={**garo_record,'revenues':revenue}
        diagnostic=historical_cash_reference_diagnostics('GARO.ST',alias,'2026-09-30')
        assert diagnostic['revenues']=='documented operating-income alias' and diagnostic['filing_match']
        with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[alias],
                                   'borsapi_quarter_components':lambda *args:{},
                                   'matched_yahoo_r12':lambda *args:{}}):
            aliased=valuation_engine('GARO.ST',info,fin,cash,balance,{},pd.DataFrame())
        assert abs(aliased['reported_fcf_reference']-10.8e6)<0.1
        assert aliased['operating_inputs']['FCFF'] is None
        assert aliased['target'] is None and aliased['upside'] is None
    # Other report windows and subtotals must never pass the R12 filing gate.
    xano={'currency':'SEK','net_Sales':3299,'revenues':3299,'operating_Income':206,
          'cash_Flow_From_Operating_Activities':285}
    diagnostic=historical_cash_reference_diagnostics('XANO-B.ST',xano,'2026-09-30')
    assert diagnostic['other_public_cash_subtotals']==['R12 before working capital']
    assert diagnostic['cfo']=='mismatch' and not diagnostic['filing_match']
    garo_alias={**garo_record,'revenues':1046.4}
    diagnostic=historical_cash_reference_diagnostics('GARO.ST',garo_alias,'2026-09-30')
    assert 'net sales plus capitalized production' in diagnostic['other_public_revenue_subtotals']
    assert diagnostic['revenues']=='mismatch' and not diagnostic['filing_match']
    # Historical filing references retain original period/currency and must
    # never acquire an FCFF source label or enter the model's FCFF field.
    for ticker,record,expected in (
        ('GARO.ST',garo_record,10.8e6),
        ('XANO-B.ST',{'currency':'SEK','report_End_Date':'2026-09-30',
                      'revenues':3299,'net_Sales':3299,'operating_Income':206,
                      'cash_Flow_From_Operating_Activities':201},107e6),
        ('CYNCA.ST',{'currency':'SEK','report_End_Date':'2026-09-30',
                     'revenues':2255,'net_Sales':2255,'operating_Income':-33,
                     'cash_Flow_From_Operating_Activities':125},11e6),
        ('YUBICO.ST',{'currency':'SEK','report_End_Date':'2026-09-30',
                      'revenues':2279.5,'net_Sales':2279.5,'operating_Income':279.1,
                      'cash_Flow_From_Operating_Activities':416.3},339.9e6),
        ('NIBE-B.ST',{'currency':'SEK','report_End_Date':'2026-09-30',
                      'revenues':42731,'net_Sales':42731,'operating_Income':4884,
                      'cash_Flow_From_Operating_Activities':6426},4908e6)):
        with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[record],
                                   'borsapi_quarter_components':lambda *args:{},
                                   'matched_yahoo_r12':lambda *args:({} if ticker in ('YUBICO.ST','NIBE-B.ST') else {'fcff':100e6}),
                                   'official_r12_fcff':lambda *args:({'fcff':123e6,'fcff_tax_rate':.206,'fcff_note':'Mixed-scope fixture','sources':('test',)} if ticker=='CYNCA.ST' else None)}):
            reference=valuation_engine(ticker,info,fin,cash,balance,{},pd.DataFrame())
            mismatch=valuation_engine(ticker,{**info,'financialCurrency':'EUR'},fin,cash,balance,{},pd.DataFrame())
            rejected=valuation_engine(ticker,{**info,'_r12_integrity_rejected':True},fin,cash,balance,{},pd.DataFrame())
        assert abs(reference['reported_fcf_reference']-expected)<0.1
        assert reference['reported_fcf_period']=='2026-09-30'
        assert reference['reported_fcf_currency']=='SEK'
        assert reference['reported_fcf_note'] and reference['reported_fcf_sources']
        assert not reference.get('fcff_sources')
        assert reference['operating_inputs']['FCFF'] is None
        assert reference['target'] is None and reference['upside'] is None
        assert 'reported_fcf_reference' not in mismatch
        assert 'reported_fcf_reference' not in rejected
    # Exercise the actual extracted valuation engine with a EUR report and
    # a SEK-traded listing. FX is a deterministic offline fixture only.
    fenix_record={'currency':'EUR','report_End_Date':'2026-09-30',
                  'revenues':719.8,'net_Sales':708.7,'operating_Income':31.6,
                  'cash_Flow_From_Operating_Activities':64.0}
    diagnostic=historical_cash_reference_diagnostics('FOI-B.ST',fenix_record,'2026-09-30')
    assert diagnostic['currency']=='match' and diagnostic['filing_match']
    assert diagnostic['revenues']=='documented operating-income alias'
    bad_currency=historical_cash_reference_diagnostics('FOI-B.ST',dict(fenix_record,currency='SEK'),'2026-09-30')
    assert bad_currency['currency']=='mismatch' and not bad_currency['filing_match']
    with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[fenix_record],
                               'borsapi_quarter_components':lambda *args:{},
                               'matched_yahoo_r12':lambda *args:{},
                               'fx_rate':lambda source,target:1.0 if source==target else 11.0}):
        fenix=valuation_engine('FOI-B.ST',{**info,'financialCurrency':'EUR'},fin,cash,balance,{},pd.DataFrame())
        rejected_fenix=valuation_engine('FOI-B.ST',{**info,'financialCurrency':'SEK'},fin,cash,balance,{},pd.DataFrame())
    assert abs(fenix['reported_fcf_reference']-42.1e6)<0.1
    assert fenix['reported_fcf_period']=='2026-09-30'
    assert fenix['reported_fcf_currency']=='EUR'
    assert fenix['reported_fcf_sources'] and fenix['reported_fcf_note']
    assert not fenix.get('fcff_sources')
    assert fenix['operating_inputs']['FCFF'] is None
    assert fenix['target'] is None and fenix['upside'] is None
    assert 'reported_fcf_reference' not in rejected_fenix
    # Even a synthetic complete secondary bridge must not revive the
    # mixed-scope operating model after the disposal veto.
    karnov_record={'currency':'SEK','report_End_Date':'2026-09-30',
                   'revenues':2549.0,'net_Sales':2549.0,'operating_Income':1161.1,
                   'cash_Flow_From_Operating_Activities':414.2,'net_Debt':1807.1}
    with patch.dict(globals(),{'borsapi_r12_records':lambda *args:[karnov_record],
                               'borsapi_quarter_components':lambda *args:{},
                               'matched_yahoo_r12':lambda *args:{'ebita':1380e6,'fcff':100e6},
                               'official_r12_fcff':lambda *args:None}):
        karnov=valuation_engine('KAR.ST',{**info,'financialCurrency':'SEK'},fin,cash,balance,{},pd.DataFrame())
    assert abs(karnov['reported_fcf_reference']-206.3e6)<0.1
    assert karnov['reported_fcf_currency']=='SEK' and karnov['reported_fcf_period']=='2026-09-30'
    assert karnov['operating_inputs']['FCFF'] is None
    assert not karnov.get('r12_ebita_evidence')
    assert karnov['target'] is None and karnov['upside'] is None
    assert historical_cash_reference_diagnostics('KAR.ST',karnov_record,'2026-09-30')['filing_match']
    assert abs(v['buy_limit']-v['target']*.8)<1e-8
    assert abs(v['upside']-(v['target']/v['price']-1)*100)<1e-8
    score,items,coverage=investment_score(v,info)
    assert score is None or 0<=score<=100
    assert 0<=coverage<=100
    now=pd.Timestamp.now(tz='UTC').normalize()
    eps_current=str((now-pd.Timedelta(days=30)).date())
    for eps,expected in [(5,20),(-5,-20),(0,None)]:
        for eps_currency in ('SEK','EUR',None):
            for eps_period in (eps_current,None,'invalid',str((now-pd.Timedelta(days=181)).date()),str((now+pd.Timedelta(days=1)).date())):
                valid=eps_currency=='SEK' and eps_period==eps_current
                result=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials','trailingEps':eps,'_eps_currency':eps_currency,'_eps_period':eps_period},fin,cash,balance,{},pd.DataFrame())
                assert result.get('pe_ttm')==(expected if valid else None), (eps,eps_currency,eps_period,result.get('pe_ttm'))
                assert result.get('pe_zero')==(eps==0 and valid)
    rejected_eps=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials','trailingEps':5,'_eps_currency':'SEK','_eps_period':eps_current,'_r12_integrity_rejected':True},fin,cash,balance,{},pd.DataFrame())
    assert rejected_eps.get('pe_ttm') is None and rejected_eps.get('pe_period') is None
    q=pd.Timestamp('2024-12-31')
    bank_fin=pd.DataFrame({p:[150e6],q:[120e6]},index=['Net Income Common Stockholders'])
    bank_balance=pd.DataFrame({p:[1100e6],q:[900e6]},index=['Common Stock Equity'])
    bank=valuation_engine('SEB-A.ST',info,bank_fin,pd.DataFrame(),bank_balance,{},pd.DataFrame())
    assert abs(bank['roe']-.15)<1e-9
    assert abs(bank['inputs']['Motiverat P/B']-1.625)<1e-9
    # Annual NOPAT must use consecutive opening and closing invested capital.
    roic_fin=fin.copy()
    roic_fin.loc['Tax Provision',p]=18e6
    roic_fin.loc['Pretax Income',p]=90e6
    for previous,expected in ((q,14.4),(pd.Timestamp('2023-12-31'),None)):
        roic_balance=pd.DataFrame({p:[200e6,600e6],previous:[150e6,400e6]},
                                  index=['Net Debt','Invested Capital'])
        # Include the matching annual income date, but not a fabricated profit.
        roic_frame=roic_fin.reindex(columns=[p,previous])
        model=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},roic_frame,cash,roic_balance,{},pd.DataFrame(),use_roic=False)
        if expected is None: assert model['roic'] is None
        else: assert abs(model['roic']-expected)<1e-9
    # Market cap KPI may be valid even when current shares/other classes are not.
    for symbol, statements in [('SEB-A.ST',(bank_fin,pd.DataFrame(),bank_balance)),
                               ('VOLO-TEST.ST',(fin,cash,balance))]:
        blocked=valuation_engine(symbol,{**info,'_cap_verified':True,'_capital_structure_verified':False,
                                         'sector':'Industrials'},*statements,{},pd.DataFrame(),use_roic=False)
        assert blocked.get('target') is None and not blocked.get('models')
        assert blocked.get('upside') is None and blocked.get('buy_limit') is None
        assert blocked.get('reverse_growth') is None and blocked.get('unreviewed_target') is None
        assert any('KPI 50' in note for note in blocked['missing'])
    # Missing profile metadata must not be mistaken for a successful valuation.
    no_currency=valuation_engine('VOLO-TEST.ST',{**info,'financialCurrency':None,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame(),use_roic=False)
    assert no_currency.get('target') is None
    recovered=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame(),use_roic=False)
    assert recovered.get('target') is not None
    assert 'VOLV-A.ST' not in ALL_COMPANIES.values() and 'VOLV-B.ST' in ALL_COMPANIES.values()
    reported={'currency':'SEK','operating_Income':100,'net_Debt':50,'free_Cash_Flow':20}
    # Use the same verified capitalization and enterprise-value gate as the app.
    verified_bridge={**info,'_operating_ev_bridge_status':'available'}
    assert reported_operating_metrics(reported,'SEK','SEK',950e6,verified_bridge,'VOLO-TEST.ST')=={
        'ebit':100e6,'net_debt':50e6,'free_cash_flow':20e6,'ev_ebit':10.0,
    }
    assert reported_operating_metrics(reported,'USD','SEK',950e6,verified_bridge,'VOLO-TEST.ST')=={}
    assert reported_operating_metrics({**reported,'operating_Income':-100},'SEK','SEK',950e6,verified_bridge,'VOLO-TEST.ST')['ev_ebit'] is None
    for context,symbol in ((info,'VOLO-TEST.ST'),
                           ({**info,'_operating_ev_bridge_status':'unavailable'},'VOLO-TEST.ST'),
                           ({**info,'_operating_ev_bridge_status':'not-assessed'},'VOLO-TEST.ST'),
                           ({**verified_bridge,'_cap_verified':False},'VOLO-TEST.ST'),
                           ({**verified_bridge,'_capital_structure_verified':False},'VOLO-TEST.ST'),
                           (verified_bridge,'CLAS-B.ST'),(verified_bridge,'OEM-B.ST')):
        gated=reported_operating_metrics(reported,'SEK','SEK',950e6,context,symbol)
        assert gated['ev_ebit'] is None
        assert gated['ebit']==100e6 and gated['free_cash_flow']==20e6
    abb=abb_r12_ebita('ABB.ST',{'currency':'USD','operating_Income':6716},'2026-09-30')
    assert abb['value']==6911e6
    assert abs(abb['fcff']-(6716*(1-1601/6702)+880-1077+208)*1e6)<1
    assert abb_r12_ebita('ABB.ST',{'currency':'USD','operating_Income':6000},'2026-09-30') is None
    bokus={'currency':'SEK','revenues':2210.3,'operating_Income':106.7}
    # Volati: continuing operations only, following the Salix distribution.
    volati={'currency':'SEK','revenues':4594,'operating_Income':155}
    assert abb_r12_ebita('VOLO.ST',volati,'2026-09-30')['value']==245e6
    assert abb_r12_ebita('VOLO.ST',{**volati,'revenues':7000},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',{**volati,'operating_Income':300},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',{**volati,'currency':'USD'},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',volati,'2026-06-30') is None
    official=abb_r12_ebita('BOKUS.ST',bokus,'2026-09-30')
    assert official['value']==152.6e6 and 'fcff' not in official
    bokus_full={**bokus,'cash_Flow_From_Operating_Activities':268.6,'net_Debt':453.0}
    bokus_bridge=abb_r12_ebita('BOKUS.ST',bokus_full,'2026-09-30')
    assert abs(bokus_bridge['fcff']-(106.7*(1-18.5/105.3)+201.9-26.1-13.2-4.7)*1e6)<1
    assert abs(bokus_bridge['fcff_tax_rate']-18.5/105.3)<1e-10
    assert 'fcff' not in abb_r12_ebita('BOKUS.ST',{**bokus_full,'net_Debt':177.3},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('BOKUS.ST',{**bokus_full,'cash_Flow_From_Operating_Activities':194.0},'2026-09-30')
    assert abb_r12_ebita('BOKUS.ST',{**bokus,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('BOKUS.ST',{**bokus,'operating_Income':100},'2026-09-30') is None
    assert abb_r12_ebita('BOKUS.ST',{**bokus,'revenues':2000},'2026-09-30') is None
    assert abb_r12_ebita('BOKUS.ST',bokus,'2026-06-30') is None
    assert abb_r12_ebita('BOKUS-OTHER.ST',bokus,'2026-09-30') is None
    addtech={'currency':'SEK','revenues':23493,'operating_Income':3288,'cash_Flow_From_Operating_Activities':2982}
    add=abb_r12_ebita('ADDT-B.ST',addtech,'2026-09-30')
    assert add['value']==3888e6
    assert abs(add['fcff']-(3288*(2357/3064)+1086-192-310)*1e6)<1
    assert abs(add['fcff_tax_rate']-707/3064)<1e-10
    assert 'fcff' not in abb_r12_ebita('ADDT-B.ST',{**addtech,'cash_Flow_From_Operating_Activities':3500},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('ADDT-B.ST',{k:v for k,v in addtech.items() if k!='cash_Flow_From_Operating_Activities'},'2026-09-30')
    assert abb_r12_ebita('ADDT-B.ST',addtech,'2026-06-30') is None
    brav={'currency':'SEK','revenues':29614,'operating_Income':1996,
          'cash_Flow_From_Operating_Activities':2411,'net_Debt':2564}
    brav_bridge=abb_r12_ebita('BRAV.ST',brav,'2026-09-30')
    assert brav_bridge['value']==1996e6
    assert abs(brav_bridge['fcff']-(2724-(1996-158)*0.206)*1e6)<1
    assert brav_bridge['fcff_tax_rate']==0.206
    assert 'fcff' not in abb_r12_ebita('BRAV.ST',{**brav,'net_Debt':1115},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('BRAV.ST',{**brav,'cash_Flow_From_Operating_Activities':1453},'2026-09-30')
    assert abb_r12_ebita('BRAV.ST',{**brav,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('BRAV.ST',brav,'2026-06-30') is None
    instal={'currency':'SEK','revenues':14705,'net_Sales':14604,'operating_Income':858,
            'cash_Flow_From_Operating_Activities':723,'net_Debt':4724}
    instal_bridge=abb_r12_ebita('INSTAL.ST',instal,'2026-09-30')
    assert instal_bridge['value']==1001e6
    assert abs(instal_bridge['fcff']-(859*0.794+572-151-226)*1e6)<1
    assert abb_r12_ebita('INSTAL.ST',{**instal,'revenues':14604},'2026-09-30')['value']==1001e6
    assert abb_r12_ebita('INSTAL.ST',{**instal,'revenues':14900},'2026-09-30') is None
    assert abb_r12_ebita('INSTAL.ST',{**instal,'net_Sales':14000},'2026-09-30') is None
    assert abb_r12_ebita('INSTAL.ST',{**instal,'operating_Income':850},'2026-09-30') is None
    assert abb_r12_ebita('INSTAL.ST',instal,'2026-06-30') is None
    assert abb_r12_ebita('INSTAL.ST',{**instal,'currency':'EUR'},'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('INSTAL.ST',{**instal,'net_Debt':3846},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('INSTAL.ST',{**instal,'cash_Flow_From_Operating_Activities':800},'2026-09-30')
    atlas={'currency':'SEK','revenues':176216,'operating_Income':35930,
           'cash_Flow_From_Operating_Activities':32147,'net_Debt':14244}
    atlas_bridge=abb_r12_ebita('ATCO-B.ST',atlas,'2026-09-30')
    assert atlas_bridge['value']==38603e6
    assert abs(atlas_bridge['fcff_tax_rate']-7700/35385)<1e-10
    assert abs(atlas_bridge['fcff']-(35930*(1-7700/35385)+10289-7407-2335)*1e6)<1
    assert abb_r12_ebita('ATCO-A.ST',atlas,'2026-09-30')==atlas_bridge
    assert abb_r12_ebita('ATCO-B.ST',{**atlas,'revenues':170000},'2026-09-30') is None
    assert abb_r12_ebita('ATCO-B.ST',{**atlas,'operating_Income':35000},'2026-09-30') is None
    assert abb_r12_ebita('ATCO-B.ST',{**atlas,'currency':'USD'},'2026-09-30') is None
    assert abb_r12_ebita('ATCO-B.ST',atlas,'2026-06-30') is None
    assert 'fcff' not in abb_r12_ebita('ATCO-B.ST',{**atlas,'net_Debt':13000},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('ATCO-B.ST',{**atlas,'cash_Flow_From_Operating_Activities':30000},'2026-09-30')
    addlife={'currency':'SEK','revenues':10698,'net_Sales':10698,'operating_Income':1079,
             'cash_Flow_From_Operating_Activities':1393,'net_Debt':4746}
    alif=abb_r12_ebita('ALIF-B.ST',addlife,'2026-09-30')
    assert alif['value']==1501e6
    assert abs(alif['fcff_tax_rate']-248/894)<1e-10
    assert abs(alif['fcff']-(1079*(1-248/894)+740-9-279)*1e6)<1
    assert abb_r12_ebita('ALIF-B.ST',{**addlife,'net_Sales':10000},'2026-09-30') is None
    assert abb_r12_ebita('ALIF-B.ST',{**addlife,'operating_Income':1000},'2026-09-30') is None
    assert abb_r12_ebita('ALIF-B.ST',{**addlife,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('ALIF-B.ST',addlife,'2026-06-30') is None
    assert abb_r12_ebita('ALIF-A.ST',addlife,'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('ALIF-B.ST',{**addlife,'net_Debt':3866},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('ALIF-B.ST',{**addlife,'cash_Flow_From_Operating_Activities':1000},'2026-09-30')
    epi={'currency':'SEK','revenues':63918,'operating_Income':12777,
         'cash_Flow_From_Operating_Activities':8101,'net_Debt':11222}
    epi_bridge=abb_r12_ebita('EPI-A.ST',epi,'2026-09-30')
    assert epi_bridge['value']==13853e6
    assert abs(epi_bridge['fcff']-(12777*(1-2925/12223)+3167-567-65-2424-2848)*1e6)<1
    assert abb_r12_ebita('EPI-A.ST',epi,'2026-06-30') is None
    assert abb_r12_ebita('EPI-A.ST',{**epi,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('EPI-A.ST',{**epi,'revenues':47828},'2026-09-30') is None
    assert abb_r12_ebita('EPI-A.ST',{**epi,'operating_Income':9573},'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('EPI-A.ST',{**epi,'cash_Flow_From_Operating_Activities':7217},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('EPI-A.ST',{**epi,'net_Debt':10000},'2026-09-30')

    indt={'currency':'SEK','revenues':34148,'net_Sales':34148,'operating_Income':4098,
          'cash_Flow_From_Operating_Activities':4331,'net_Debt':9574}
    indt_bridge=abb_r12_ebita('INDT.ST',indt,'2026-09-30')
    assert indt_bridge['value']==4844e6
    assert abs(indt_bridge['fcff']-(4098*(1-851/3664)+1827-156-477)*1e6)<1
    assert abb_r12_ebita('INDT.ST',indt,'2026-06-30') is None
    for wrong in ({'currency':'EUR'},{'revenues':32229},{'net_Sales':32229},{'operating_Income':3769}):
        assert abb_r12_ebita('INDT.ST',{**indt,**wrong},'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('INDT.ST',{**indt,'net_Debt':6476},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('INDT.ST',{**indt,'cash_Flow_From_Operating_Activities':3990},'2026-09-30')

    assa={'currency':'SEK','net_Sales':154088,'revenues':154088,'operating_Income':25702,
          'cash_Flow_From_Operating_Activities':25041,'net_Debt':64212}
    matched=abb_r12_ebita('ASSA-B.ST',assa,'2026-09-30')
    assert matched['value']==27442e6
    assert abs(matched['fcff']-(25702*(1-5747/22717)+6287-3129+814)*1e6)<1
    assert abb_r12_ebita('ASSA-B.ST',{**assa,'currency':'USD'},'2026-09-30') is None
    assert abb_r12_ebita('ASSA-B.ST',assa,'2026-06-30') is None
    assert abb_r12_ebita('ASSA-B.ST',{**assa,'operating_Income':25690},'2026-09-30') is None
    assert abb_r12_ebita('ASSA-A.ST',assa,'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('ASSA-B.ST',{**assa,'net_Debt':57039},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('ASSA-B.ST',{**assa,'cash_Flow_From_Operating_Activities':24662},'2026-09-30')
    sand={'currency':'SEK','net_Sales':137625,'revenues':137625,'operating_Income':26376,
          'cash_Flow_From_Operating_Activities':21904,'net_Debt':36949}
    sandvik=abb_r12_ebita('SAND.ST',sand,'2026-09-30')
    assert sandvik['value']==28195e6
    assert abs(sandvik['fcff']-(26376*(1-6176/25261)+7917-4808-7680)*1e6)<1
    assert abb_r12_ebita('SAND.ST',{**sand,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('SAND.ST',sand,'2026-06-30') is None
    assert abb_r12_ebita('SAND.ST',{**sand,'operating_Income':27514},'2026-09-30') is None
    assert abb_r12_ebita('SAND.ST',{**sand,'net_Sales':120680},'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('SAND.ST',{**sand,'net_Debt':30387},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('SAND.ST',{**sand,'cash_Flow_From_Operating_Activities':14499},'2026-09-30')
    lifco={'currency':'SEK','net_Sales':29822,'revenues':29822,'operating_Income':5597,
           'cash_Flow_From_Operating_Activities':5500,'net_Debt':12321}
    matched=abb_r12_ebita('LIFCO-B.ST',lifco,'2026-09-30')
    assert matched['value']==6764e6
    assert abs(matched['fcff']-(5597*(1-0.206)+1987-80-420)*1e6)<1
    assert abb_r12_ebita('LIFCO-B.ST',{**lifco,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('LIFCO-B.ST',lifco,'2026-06-30') is None
    assert abb_r12_ebita('LIFCO-B.ST',{**lifco,'operating_Income':6790},'2026-09-30') is None
    assert abb_r12_ebita('LIFCO-B.ST',{**lifco,'net_Sales':28251},'2026-09-30') is None
    assert 'fcff' not in abb_r12_ebita('LIFCO-B.ST',{**lifco,'net_Debt':9603},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('LIFCO-B.ST',{**lifco,'cash_Flow_From_Operating_Activities':3514},'2026-09-30')
    beij={'currency':'SEK','net_Sales':39238,'revenues':39440,'operating_Income':3825,
          'cash_Flow_From_Operating_Activities':4331,'net_Debt':11703}
    matched=abb_r12_ebita('BEIJ-B.ST',beij,'2026-09-30')
    assert matched['value']==4063e6
    assert abs(matched['fcff']-(3825*(1-836/3357)+1133+621-455)*1e6)<1
    assert abb_r12_ebita('BEIJ-B.ST',{**beij,'revenues':39238},'2026-09-30')['value']==4063e6
    for wrong in ({'currency':'EUR'},{'operating_Income':3976},{'net_Sales':37067},{'revenues':37067}):
        assert abb_r12_ebita('BEIJ-B.ST',{**beij,**wrong},'2026-09-30') is None
    assert abb_r12_ebita('BEIJ-B.ST',beij,'2026-06-30') is None
    assert 'fcff' not in abb_r12_ebita('BEIJ-B.ST',{**beij,'net_Debt':8868},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('BEIJ-B.ST',{**beij,'cash_Flow_From_Operating_Activities':4584},'2026-09-30')
    vol={'currency':'SEK','net_Sales':4594,'revenues':4594,'operating_Income':155,
         'cash_Flow_From_Operating_Activities':566,'net_Debt':1669}
    matched=abb_r12_ebita('VOLO.ST',vol,'2026-09-30')
    assert matched['value']==245e6
    assert abs(matched['fcff']-(155*(1-0.206)+306-12+85-97)*1e6)<1
    assert abb_r12_ebita('VOLO.ST',{**vol,'net_Sales':6500},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',{**vol,'revenues':6500},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',{**vol,'currency':'EUR'},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',{**vol,'operating_Income':235},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',vol,'2026-06-30') is None
    assert 'fcff' not in abb_r12_ebita('VOLO.ST',{**vol,'net_Debt':1331},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('VOLO.ST',{**vol,'cash_Flow_From_Operating_Activities':321},'2026-09-30')
    # Synthetic mismatched income scope (not live provider values):
    # the official restatement must be adopted as an entire operating bundle.
    old_scope={**vol,'net_Sales':6500,'revenues':6500,'operating_Income':350}
    restated=abb_r12_ebita('VOLO.ST',old_scope,'2026-09-30')
    assert restated['value']==245e6 and restated['restated_sales']==4594e6
    assert restated['restated_ebit']==155e6 and restated['net_debt']==1669e6
    assert abs(restated['fcff']-matched['fcff'])<1
    for wrong in ({'currency':'EUR'},{'net_Debt':1331},{'cash_Flow_From_Operating_Activities':321},{'operating_Income':155}):
        assert abb_r12_ebita('VOLO.ST',{**old_scope,**wrong},'2026-09-30') is None
    assert abb_r12_ebita('VOLO.ST',old_scope,'2026-06-30') is None
    lag={'currency':'SEK','revenues':11576,'net_Sales':11576,'operating_Income':1838,
         'cash_Flow_From_Operating_Activities':1498,'net_Debt':5190}
    matched=abb_r12_ebita('LAGR-B.ST',lag,'2026-09-30')
    assert matched['value']==2080e6
    assert abs(matched['fcff_tax_rate']-335/1667)<1e-10
    assert abs(matched['fcff']-(1838*(1-335/1667)+614-226-159-299+152)*1e6)<1
    for wrong in ({'currency':'EUR'},{'operating_Income':1900},{'net_Sales':11000}):
        assert abb_r12_ebita('LAGR-B.ST',{**lag,**wrong},'2026-09-30') is None
    assert abb_r12_ebita('LAGR-B.ST',lag,'2026-06-30') is None
    assert 'fcff' not in abb_r12_ebita('LAGR-B.ST',{**lag,'net_Debt':4659},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('LAGR-B.ST',{**lag,'cash_Flow_From_Operating_Activities':1300},'2026-09-30')
    alfa={'currency':'SEK','revenues':71778,'net_Sales':71778,'operating_Income':11837,
          'cash_Flow_From_Operating_Activities':10419,'net_Debt':13813}
    alfa_r12=abb_r12_ebita('ALFA.ST',alfa,'2026-09-30')
    assert alfa_r12['value']==12560e6
    assert abs(alfa_r12['fcff']-(11837*(1-2985/11195)+2833+395-131-1117-3165)*1e6)<1
    assert abs(alfa_r12['fcff_tax_rate']-2985/11195)<1e-10
    for wrong in ({'currency':'EUR'},{'operating_Income':12560},{'net_Sales':52632}):
        assert abb_r12_ebita('ALFA.ST',{**alfa,**wrong},'2026-09-30') is None
    assert abb_r12_ebita('ALFA.ST',alfa,'2026-06-30') is None
    assert 'fcff' not in abb_r12_ebita('ALFA.ST',{**alfa,'net_Debt':10260},'2026-09-30')
    assert 'fcff' not in abb_r12_ebita('ALFA.ST',{**alfa,'cash_Flow_From_Operating_Activities':7023},'2026-09-30')
    # AFRY: use the reported unadjusted EBITA for the exact consolidated R12.
    afry={'currency':'SEK','revenues':25276,'net_Sales':25276,'operating_Income':1448}
    afry_r12=abb_r12_ebita('AFRY.ST',afry,'2026-09-30')
    assert afry_r12['value']==1613e6 and 'fcff' not in afry_r12
    assert abb_r12_ebita('AFRY.ST',{**afry,'revenues':25295},'2026-09-30')['value']==1613e6
    for wrong in ({'currency':'EUR'},{'operating_Income':1613},{'net_Sales':25758},{'revenues':18629}):
        assert abb_r12_ebita('AFRY.ST',{**afry,**wrong},'2026-09-30') is None
    assert abb_r12_ebita('AFRY.ST',afry,'2026-06-30') is None
    # A genuine negative current cash flow must not be masked by positive
    # annual earnings/cash flow; mismatched currency must remain rejected.
    old_r12=borsapi_r12_records
    old_yahoo=matched_yahoo_r12
    r12_record={'report_End_Date':'2026-09-30','currency':'SEK','revenues':1000,
                'operating_Income':90,'ebita':100,'net_Debt':200,
                'depreciation_And_Amortization':20,'capital_Expenditure':120,
                'change_In_Working_Capital':-5}
    try:
        globals()['matched_yahoo_r12']=lambda *args: {}
        globals()['borsapi_r12_records']=lambda *args: [r12_record]
        current=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2026-09-30'
        assert abs(current['operating_inputs']['FCFF']-(90*(1-0.206)+20-120-5)*1e6)<1
        assert 'DCF' not in current['models'] and current['target'] is None
        globals()['borsapi_r12_records']=lambda *args: [{**r12_record,'ebita':None}]
        current=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2026-09-30'
        assert current['operating_inputs']['FCFF']<0 and 'DCF' not in current['models']
        # A newer verified R12 with positive FCFF but missing EBITA must
        # not silently reinstate the older annual EBITA and target.
        globals()['borsapi_r12_records']=lambda *args: [{**r12_record,'ebita':None,'capital_Expenditure':25}]
        current=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2026-09-30'
        assert current['operating_inputs']['EBIT']==90e6
        assert abs(current['operating_inputs']['FCFF']-61.46e6)<1
        assert 'EV/EBITA' not in current['models'] and current['target'] is None
        # Missing R12 cash flow and debt cannot be borrowed from annual data.
        globals()['borsapi_r12_records']=lambda *args: [{**r12_record,'capital_Expenditure':None,'net_Debt':None}]
        current=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2026-09-30'
        assert current['operating_inputs']['EBITA']==100e6
        assert current['operating_inputs']['FCFF'] is None
        assert current['operating_inputs']['Nettoskuld'] is None
        assert current['target'] is None
        # Volati IFRS group cash flow still includes discontinued Salix.
        # A matched filing is required even if generic inputs look complete.
        group_vol={**vol,'ebita':245,'depreciation_And_Amortization':306,
                   'capital_Expenditure':97,'change_In_Working_Capital':85,
                   'cash_Flow_From_Operating_Activities':321}
        globals()['borsapi_r12_records']=lambda *args: [{**group_vol,'report_End_Date':'2026-09-30'}]
        current=valuation_engine('VOLO.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2026-09-30'
        assert current['operating_inputs']['EBITA']==245e6
        assert current['operating_inputs']['FCFF'] is None and 'DCF' not in current['models']
        globals()['borsapi_r12_records']=lambda *args: [{**group_vol,**vol,'report_End_Date':'2026-09-30'}]
        current=valuation_engine('VOLO.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert abs(current['operating_inputs']['FCFF']-(155*(1-0.206)+306-12+85-97)*1e6)<1
        globals()['borsapi_r12_records']=lambda *args: [{**r12_record,'currency':'USD'}]
        current=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert current['operating_period']=='2025-12-31'
        assert current['operating_inputs']['FCFF']>0
        assert current['r12_integrity_block'] and current['target'] is None and not current['models']
        assert current.get('upside') is None
        for wrong in ({'revenues':None},{'operating_Income':None}):
            globals()['borsapi_r12_records']=lambda *args: [{**r12_record,**wrong}]
            rejected=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
            assert rejected['r12_integrity_block'] and rejected['target'] is None and not rejected['models']
        # R12 evidence from before the model date or outside the 180-day
        # freshness window is not counted as current EBITA coverage.
        for date,blocked in (('2024-12-31',False),('2025-12-31',True),('2099-12-31',True),('invalid',True)):
            globals()['borsapi_r12_records']=lambda *args: [{**r12_record,'report_End_Date':date}]
            outdated=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
            assert not outdated.get('r12_ebita_evidence'),date
            assert outdated['operating_period']=='2025-12-31',date
            if blocked:
                assert outdated['r12_integrity_block'] and outdated['target'] is None and not outdated['models'],date
        globals()['borsapi_r12_records']=lambda *args: []
        rejected=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials','_r12_integrity_rejected':True},fin,cash,balance,{},pd.DataFrame())
        assert rejected['r12_integrity_block'] and rejected['target'] is None and not rejected['models']
    finally:
        globals()['borsapi_r12_records']=old_r12
        globals()['matched_yahoo_r12']=old_yahoo
    # No secondary provider may replace the annual frames passed by fetch().
    original_roic=roic_company_data
    original_reports=borsapi_reports
    def forbidden(*args):
        raise AssertionError('valuation_engine must not re-query annual statements')
    try:
        globals()['roic_company_data']=forbidden
        globals()['borsapi_reports']=forbidden
        preserved=valuation_engine('VOLO-TEST.ST',{**info,'sector':'Industrials'},fin,cash,balance,{},pd.DataFrame())
        assert preserved['operating_inputs']==v['operating_inputs']
        assert preserved['target']==v['target']
    finally:
        globals()['roic_company_data']=original_roic
        globals()['borsapi_reports']=original_reports
    supplemental=pd.DataFrame({p:[200,20],q:[175,18]},index=['Operating Income','Capital Expenditure'])
    merged=fill_matching_statement_periods(fin,supplemental,fin.columns)
    assert merged.at['Operating Income',p]==90e6
    assert merged.at['Capital Expenditure',p]==20
    assert q not in merged.columns
    assert comparable_yahoo_periods(fin,supplemental).empty
    supplemental.at['Operating Income',p]=90e6
    assert comparable_yahoo_periods(fin,supplemental).empty
    supplemental.loc['Total Revenue',p]=1000e6
    assert list(comparable_yahoo_periods(fin,supplemental))==[p]
    # The R12 amortization bridge requires matching four-quarter OCF,
    # a coherent depreciation split and reconciliation to provider EBITDA.
    dates=pd.DatetimeIndex(['2026-09-30','2026-06-30','2026-03-31','2025-12-31'])
    income=pd.DataFrame([[250e6]*4,[50e6]*4],index=['Total Revenue','Operating Income'],columns=dates)
    flows=pd.DataFrame([[60e6]*4,[20e6]*4,[15e6]*4],index=[
        'Operating Cash Flow','Depreciation And Amortization','Depreciation'],columns=dates)
    rec={'revenues':1000,'operating_Income':200,'ebitda':280,'cash_Flow_From_Operating_Activities':240}
    assert yahoo_r12_bridge(income,flows,rec,'2026-09-30')['ebita']==220e6
    assert 'ebita' not in yahoo_r12_bridge(income,flows.drop(index='Depreciation'),rec,'2026-09-30')
    assert 'ebita' not in yahoo_r12_bridge(income,flows,{**rec,'cash_Flow_From_Operating_Activities':200},'2026-09-30')
    assert 'ebita' not in yahoo_r12_bridge(income,flows,{**rec,'ebitda':310},'2026-09-30')
    broken=flows.copy()
    broken.loc['Depreciation',dates[0]]=21e6
    assert 'ebita' not in yahoo_r12_bridge(income,broken,rec,'2026-09-30')
    missing=flows.copy()
    missing.loc['Depreciation',dates[0]]=float('nan')
    assert 'ebita' not in yahoo_r12_bridge(income,missing,rec,'2026-09-30')
    depletion=flows.rename(index={'Depreciation And Amortization':'Depreciation Amortization Depletion'})
    assert 'ebita' not in yahoo_r12_bridge(income,depletion,rec,'2026-09-30')
    depletion=depletion.rename(index={'Depreciation':'Depreciation And Depletion'})
    assert yahoo_r12_bridge(income,depletion,rec,'2026-09-30')['ebita']==220e6
    assert yahoo_r12_bridge(income.sum(axis=1).to_frame(dates[0]),flows.sum(axis=1).to_frame(dates[0]),rec,'2026-09-30',trailing=True)['ebita']==220e6
    print('Mathematical regression tests passed')

if __name__=='__main__':
    tests()
    if '--live' not in sys.argv:
        print('Live coverage was not checked. Pass --live to check production adapters.')
        sys.exit(0)
    if not borsapi_key():
        print('Live coverage requires BORSAPI_API_KEY.',file=sys.stderr)
        sys.exit(2)
    globals().update(live_audit_adapters(production_adapters))
    globals()['ecb_exchange_rates']=lru_cache(maxsize=1)(ecb_exchange_rates)
    ALL_COMPANIES={name:sym for name,sym in ALL_COMPANIES.items() if sym not in {'FNOX.ST','COALA.ST','ADDV-B.ST','ADDV-A.ST'}}
    if '--probe' in sys.argv:
        for symbol in ('HMS.ST','LATO-B.ST','ELUX-B.ST','HM-B.ST','VIT-B.ST','OEM-B.ST','ALLEI.ST','ARJO-B.ST','RUSTA.ST','BEIJ-B.ST','AFRY.ST','ABB.ST','VOLO.ST','AAK.ST','BOL.ST','ATCO-B.ST','TRUE-B.ST','BOKUS.ST','BRAV.ST','ADDT-B.ST','INSTAL.ST','ALIF-B.ST','LAGR-B.ST','LIFCO-B.ST','SAND.ST','ASSA-B.ST','EPI-A.ST','INDT.ST','ALFA.ST','SCST.ST','MIPS.ST','HPOL-B.ST','ACAD.ST','ATT.ST','TROAX.ST','SOBI.ST','XANO-B.ST','ASKER.ST','NOLA-B.ST','SAAB-B.ST','MMGR-B.ST','DUNI.ST','SALIX.ST','AQ.ST','BHG.ST','ELAN-B.ST','EKTA-B.ST','CLAS-B.ST','NEWA-B.ST','BETS-B.ST','SOF-B.ST','NCC-B.ST'):
            key=borsapi_key()
            info,hist,fin,cash,balance,quick,errors=fetch(symbol)
            annual,_=borsapi_reports(symbol,key)
            trailing=borsapi_r12_records(symbol,key)
            model=valuation_engine(symbol,info,fin,cash,balance,quick,hist)
            annual_records=annual.get('periods',[])
            print(symbol,'annual',len(annual_records),'R12',len(trailing),'prices',len(hist),
                  'report currency',info.get('financialCurrency'),'listing currency',info.get('currency'),
                  'EPS present',numeric(info.get('trailingEps')) is not None,'P/E present',numeric(model.get('pe_ttm')) is not None,
                  'dividend yield present',probe_dividend_yield_present(symbol,info,quick,model),
                  'report source',info.get('_report_source'),'market cap present',info.get('_cap_verified'),'profile',model.get('profile'),
                  'model names',list(model.get('models',{})),'issue count',len(model.get('missing',[])),'provider error labels',list(errors),
                  flush=True)
            # Only public filing comparisons and booleans; never log raw licensed values.
            if symbol in ('HMS.ST','LATO-B.ST'):
                record=trailing[0] if trailing else {}
                count=bd_field(record,'number_Of_Shares')
                candidates=(50.318868,50.194016,50.190,50.139) if symbol=='HMS.ST' else (639.84,639.318250,592.253640,591.731890,640.451250)
                print(symbol,'share count diagnostic', {
                    'report_period_match':str(record.get('report_End_Date') or record.get('reportEndDate') or '')[:10]=='2026-09-30',
                    'report_currency_match':str(record.get('currency') or '').upper()=='SEK',
                    'listing_currency_match':str(info.get('currency') or quick.get('currency') or '').upper()=='SEK',
                    'provider_count_present':count is not None,
                    'provider_count_matches_public_filing':count is not None and min(abs(count-v) for v in candidates)<=0.005+1e-9,
                    'capital_structure_verified':bool(info.get('_capital_structure_verified')),
                },flush=True)
            if symbol=='NCC-B.ST':
                record=trailing[0] if trailing else {}
                report_period=str(record.get('report_End_Date') or record.get('reportEndDate') or '')[:10]
                def scope_checks(expected):
                    return {field: ('missing' if bd_field(record,field) is None else
                                    'match' if abs(bd_field(record,field)-value)<=1.0 else 'mismatch')
                            for field,value in expected.items()}
                continuing=scope_checks({'revenues':41613,'net_Sales':41613,'operating_Income':-395})
                full_group=scope_checks({'revenues':54139,'net_Sales':54139,'operating_Income':553,
                                         'cash_Flow_From_Operating_Activities':2395})
                filing=abb_r12_ebita(symbol,record,report_period)
                print(symbol,'IFRS 5 filing reconciliation',
                      {'period_match':report_period=='2026-09-30',
                       'currency_match':str(record.get('currency') or '').upper()=='SEK',
                       'continuing_anchors':continuing,'full_group_anchors':full_group,
                       'primary_anchor_conflict':bd_alias_conflict(record,'revenues','net_Sales','operating_Income'),
                       'primary_ebita_conflict':bd_alias_conflict(record,'ebita','amortization_Of_Intangibles'),
                       'filing_matched':bool(filing),
                       'model_evidence':bool(model.get('r12_ebita_evidence')),
                       'integrity_block':bool(model.get('r12_integrity_block'))},flush=True)
            # Diagnose reserve coverage without printing restricted financial values.
            if trailing:
                record=trailing[0]
                period=pd.Timestamp(record.get('report_End_Date') or record.get('reportEndDate')).normalize()
                if symbol=='MIPS.ST':
                    n=bd_field(record,'number_Of_Shares')
                    # Public Q3 p. 7: basic/diluted averages, in thousands.
                    # R12 day-weighted estimate from rounded FY2025 and
                    # Jan-Sep 2025/2026 averages; rounding uncertainty < 0.002m.
                    r12_basic=(26.491*365-26.491*273+26.492*273)/365
                    r12_diluted=(26.497*365-26.503*273+26.492*273)/365
                    print(symbol,'share count diagnostic', {
                        'present': n is not None,
                        'closing_count_match': n is not None and (min(abs(n-v) for v in (26.497986,26.523830))<=0.001 or n in (26.50,26.52)),
                        'published_average_or_derived_r12_match': n is not None and min(abs(n-v) for v in (26.494,26.492,r12_basic,r12_diluted))<=0.002,
                        'capital_structure_verified': bool(info.get('_capital_structure_verified')),
                    },flush=True)
                listing=yf.Ticker(symbol)
                try:
                    profile=listing.get_info()
                    identity,_=borsapi_instrument(symbol,key)
                    identity_ok=yahoo_identity_matches(listing,profile,symbol,identity,info.get('currency'),info.get('financialCurrency'))
                    # Expose the reason for rejection, not proprietary financial values.
                    expected_exchange=({'FNSE','FIRSTNORTHSTOCKHOLM','FIRSTNORTHSWEDEN'} if symbol in ('BOKUS.ST','SUS.ST','SES.ST') else
                                       {'CPH','XCSE','COPENHAGEN','NASDAQCOPENHAGEN'} if symbol.endswith('.CO') else
                                       {'STO','XSTO','STOCKHOLM','NASDAQSTOCKHOLM'} if symbol.endswith('.ST') else set())
                    norm=lambda value: re.sub(r'[^A-Z0-9]','',str(value or '').upper())
                    try: yahoo_isin=str(listing.get_isin() or '').upper()
                    except Exception: yahoo_isin=''
                    primary_isin=str(identity.get('isin') or '').upper()
                    checks={'primary_isin_valid':bool(re.fullmatch(r'[A-Z]{2}[A-Z0-9]{9}[0-9]',primary_isin)),
                            'yahoo_isin_valid':bool(re.fullmatch(r'[A-Z]{2}[A-Z0-9]{9}[0-9]',yahoo_isin)),
                            'isin_match':bool(primary_isin and yahoo_isin==primary_isin),
                            'reverse_lookup_match':bool(primary_isin and yahoo_isin_reverse_match(primary_isin,symbol,tuple(sorted(expected_exchange)))) if identity_ok and yahoo_isin!=primary_isin else False,
                            'symbol_match':str(profile.get('symbol') or '').upper()==symbol.upper(),
                            'exchange_match':norm(profile.get('exchange')) in expected_exchange,
                            'primary_trade_currency_match':str(identity.get('stockPriceCurrency') or '').upper()==info.get('currency'),
                            'yahoo_trade_currency_match':str(profile.get('currency') or '').upper()==info.get('currency'),
                            'report_currency_match':str(profile.get('financialCurrency') or '').upper()==info.get('financialCurrency')}
                    print(symbol,'Yahoo identity match',identity_ok,'identity checks',checks,flush=True)
                    for attrs,is_ttm in ((('quarterly_income_stmt','quarterly_cashflow'),False),
                                         (('ttm_income_stmt','ttm_cashflow'),True)):
                        frames=[]
                        for attr in attrs:
                            try:
                                frame=getattr(listing,attr).copy()
                                frame.columns=pd.to_datetime(frame.columns,errors='coerce',utc=True).tz_localize(None).normalize()
                                frame=frame.loc[:,frame.columns.notna() & ~frame.columns.duplicated(keep=False)]
                            except Exception:
                                frame=pd.DataFrame()
                            frames.append(frame)
                        needed=pd.DatetimeIndex([period] if is_ttm else [period-pd.offsets.MonthEnd(3*i) for i in range(4)])
                        bridge=yahoo_r12_bridge(*frames,record,period,trailing=is_ttm) if identity_ok else {}
                        print(symbol,'Yahoo',attrs[0],'income periods',int(needed.isin(frames[0].columns).sum()),
                              'cash periods',int(needed.isin(frames[1].columns).sum()),
                              'income labels',sorted(str(x) for x in frames[0].index if any(k in str(x).lower() for k in ('revenue','operating income','amort','ebita'))),
                              'cash labels',sorted(str(x) for x in frames[1].index if any(k in str(x).lower() for k in ('amort','depreciation','depletion','cash flow','capital expenditure','working capital'))),
                              'matched components',sorted(bridge),flush=True)
                except Exception as exc:
                    print(symbol,'Yahoo diagnostic failure',type(exc).__name__,flush=True)
            if symbol in ('SCST.ST','MIPS.ST','HPOL-B.ST','ACAD.ST','ATT.ST','TROAX.ST','SOBI.ST','XANO-B.ST','ASKER.ST','NOLA-B.ST','SAAB-B.ST','MMGR-B.ST','DUNI.ST','SALIX.ST','AQ.ST','BHG.ST','ELAN-B.ST','EKTA-B.ST','CLAS-B.ST','NEWA-B.ST','BETS-B.ST','SOF-B.ST'):
                # Only compare to public filing figures; never publish licensed provider values.
                public_anchors={
                    'SOF-B.ST':{'net_Sales':(978.3,), 'revenues':(978.3,980.6), 'operating_Income':(92.1,), 'cash_Flow_From_Operating_Activities':(93.9,)},
                    'BETS-B.ST':{'net_Sales':(1226.0,), 'revenues':(1226.0,), 'operating_Income':(175.5,), 'cash_Flow_From_Operating_Activities':(196.3,)},
                    'NEWA-B.ST':{'net_Sales':(10745,), 'revenues':(10745,10855), 'operating_Income':(1281,), 'cash_Flow_From_Operating_Activities':(964,)},
                    'CLAS-B.ST':{'net_Sales':(13496.2,), 'revenues':(13496.2,13495.5), 'operating_Income':(1748.2,), 'cash_Flow_From_Operating_Activities':(2312.6,),'net_Debt':(430.7,)},
                    'EKTA-B.ST':{'net_Sales':(16898,), 'revenues':(16898,), 'operating_Income':(631,), 'cash_Flow_From_Operating_Activities':(2239,)},
                    'ELAN-B.ST':{'net_Sales':(11790,), 'revenues':(11790,11883), 'operating_Income':(658,), 'cash_Flow_From_Operating_Activities':(1254,), 'net_Debt':(7895,)},
                    'BHG.ST':{'net_Sales':(11209.7,), 'revenues':(11209.7,11249.0), 'operating_Income':(399.6,), 'cash_Flow_From_Operating_Activities':(750.7,)},
                    'DUNI.ST':{'net_Sales':(7586,), 'revenues':(7586,7633), 'operating_Income':(318,), 'cash_Flow_From_Operating_Activities':(104,)},
                    'SALIX.ST':{'net_Sales':(4575,), 'revenues':(4575,), 'operating_Income':(398,)},
                    'AQ.ST':{'net_Sales':(9823,), 'revenues':(9823,9969), 'operating_Income':(955,), 'cash_Flow_From_Operating_Activities':(753,)},
                    'SCST.ST':{'net_Sales':(14855,), 'revenues':(14855,14937,15216), 'operating_Income':(707,), 'cash_Flow_From_Operating_Activities':(897,), 'net_Debt':(2063,)},
                    'MIPS.ST':{'net_Sales':(744,), 'revenues':(744,), 'operating_Income':(245,), 'cash_Flow_From_Operating_Activities':(180,)},
                    'HPOL-B.ST':{'net_Sales':(19602,), 'revenues':(19602,), 'operating_Income':(2588,), 'cash_Flow_From_Operating_Activities':(2595,), 'net_Debt':(3263,)},
                    'ACAD.ST':{'net_Sales':(20939,), 'revenues':(20939,), 'operating_Income':(1998,), 'cash_Flow_From_Operating_Activities':(4379,), 'net_Debt':(14605,)},
                    'ATT.ST':{'net_Sales':(19119,), 'revenues':(19119,19151), 'operating_Income':(2082,), 'cash_Flow_From_Operating_Activities':(3081,), 'net_Debt':(15696,)},
                    'TROAX.ST':{'net_Sales':(314.1,), 'revenues':(314.1,), 'operating_Income':(25.1,), 'cash_Flow_From_Operating_Activities':(30.6,), 'net_Debt':(183.5,)},
                    'SOBI.ST':{'net_Sales':(31971,), 'revenues':(31971,), 'operating_Income':(9078,), 'cash_Flow_From_Operating_Activities':(7889,), 'net_Debt':(14781,)},
                    'MMGR-B.ST':{'net_Sales':(3219,), 'revenues':(3219,3225), 'operating_Income':(305,), 'cash_Flow_From_Operating_Activities':(420,)},
                    'SAAB-B.ST':{'net_Sales':(92867,), 'revenues':(92867,), 'operating_Income':(9920,), 'cash_Flow_From_Operating_Activities':(21226,)},
                    'NOLA-B.ST':{'net_Sales':(9583,), 'revenues':(9583,), 'operating_Income':(954,), 'cash_Flow_From_Operating_Activities':(1154,), 'net_Debt':(1537,1725,1792,1980)},
                    'ASKER.ST':{'net_Sales':(18639,), 'revenues':(18639,18718), 'operating_Income':(1252,), 'cash_Flow_From_Operating_Activities':(1439,)},
                    'XANO-B.ST':{'net_Sales':(3299,), 'revenues':(3299,), 'operating_Income':(206,), 'cash_Flow_From_Operating_Activities':(201,), 'net_Debt':(746,)},
                }
                if trailing:
                    record=trailing[0]
                    period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                    checks={}
                    for field,expected in public_anchors[symbol].items():
                        actual=bd_field(record,field)
                        checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=(0.15 if symbol=='TROAX.ST' else 0.3 if symbol=='BETS-B.ST' else 0.6 if symbol in ('BHG.ST','CLAS-B.ST','SOF-B.ST') else 1.5) else 'mismatch')
                    filing=abb_r12_ebita(symbol,record,period)
                    cash_filing=official_r12_fcff(symbol,record,period)
                    print(symbol,'public filing anchor checks',checks,
                          'expected period match',period==('2026-10-31' if symbol in ('CLAS-B.ST','EKTA-B.ST') else '2026-09-30'),
                          'report currency match',str(record.get('currency') or '').upper()==('EUR' if symbol in ('TROAX.ST','BETS-B.ST') else 'SEK'),
                          'filing EBITA matched',bool(filing and filing.get('value') is not None),
                          'filing FCFF matched',any(bool(r and r.get('fcff') is not None) for r in (filing,cash_filing)),
                          'matched R12 EBITA evidence',bool(model.get('r12_ebita_evidence')),
                          'model EBITA conflict',any('EBITA spärrad' in str(note) for note in model.get('missing',[])),
                          'model FCFF evidence',model.get('operating_inputs',{}).get('FCFF') is not None,
                          'R12 integrity block',bool(model.get('r12_integrity_block')),flush=True)
                else:
                    print(symbol,'no R12 record to reconcile',flush=True)
            if symbol=='ELUX-B.ST':
                print(symbol,'R12 diagnostic','records',len(trailing),'model missing',model.get('missing',[]),flush=True)
                if trailing:
                    record=trailing[0]
                    period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                    anchors={'net_Sales':131282+95031-96170,
                             'revenues':131282+95031-96170,
                             'operating_Income':3657-665-2140,
                             'cash_Flow_From_Operating_Activities':1177+123+3419}
                    checks={field:('missing' if bd_field(record,field) is None else
                                   'match' if abs(bd_field(record,field)-expected)<=1.5 else 'mismatch')
                            for field,expected in anchors.items()}
                    filing=abb_r12_ebita(symbol,record,period)
                    print(symbol,'official report anchor checks',checks,'expected period match',period=='2026-09-30',
                          'filing EBITA matched',bool(filing),'filing FCFF matched',bool(filing and filing.get('fcff') is not None),
                          'primary matched components',sorted(borsapi_quarter_components(symbol,key,record,period)),
                          flush=True)
            if symbol=='HM-B.ST' and trailing:
                # Public group report Q3 2026 p. 17 and FY2025 pp. 22-23.
                # R12 = FY2025 + 9M2026 - 9M2025; no combined D&A as EBITA.
                record=trailing[0]
                period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                anchors={'net_Sales':228285+161624-169064,
                         'operating_Income':18395+13462-12031,
                         'cash_Flow_From_Operating_Activities':31120+26524-22714}
                checks={field:('missing' if bd_field(record,field) is None else
                               'match' if abs(bd_field(record,field)-expected)<=1.5 else 'mismatch')
                        for field,expected in anchors.items()}
                components=borsapi_quarter_components(symbol,key,record,period)
                print(symbol,'official report anchor checks',checks,'expected period match',period=='2026-08-31',
                      'primary matched components',sorted(components),'model missing',model.get('missing',[]),
                      flush=True)
            if symbol=='OEM-B.ST' and trailing:
                record=trailing[0]
                period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                debt_variants=tuple(gross-359-lease+acq for gross in (180,181)
                                    for lease in (0,131) for acq in (0,44))
                anchors={'net_Sales':(5941,), 'revenues':(5941,5946),
                         'operating_Income':(879,), 'cash_Flow_From_Operating_Activities':(646,),
                         'net_Debt':debt_variants,'ebita':(940,941)}
                checks={}
                for field,expected in anchors.items():
                    actual=bd_field(record,field)
                    checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=1.5 else 'mismatch')
                filing=abb_r12_ebita(symbol,record,period)
                print(symbol,'public filing anchor checks',checks,'expected period match',period=='2026-09-30',
                      'filing EBITA matched',bool(filing),'filing debt matched',bool(filing and filing.get('net_debt') is not None),
                      'filing NCI matched',bool(filing and filing.get('minority_book_value') is not None),
                      'filing FCFF matched',bool(filing and filing.get('fcff') is not None),flush=True)
            if symbol=='VIT-B.ST' and trailing:
                record=trailing[0]
                period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                debt_variants=tuple(3005.680-c+l+p+a for c in (0,48.641) for l in (0,181.623)
                                    for p in (0,9.901) for a in (0,643.8))
                anchors={'net_Sales':(3642.199,), 'revenues':(3642.199,3827.318,4098.219,4283.338),
                         'operating_Income':(790.037,), 'cash_Flow_From_Operating_Activities':tuple(
                             1170.604+p-r for p in (0,126.754) for r in (0,6.948)),
                         'net_Debt':debt_variants, 'ebita':(1040.849,1054.857)}
                checks={}
                for field,expected in anchors.items():
                    actual=bd_field(record,field)
                    checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=0.6 else 'mismatch')
                ocf=bd_field(record,'cash_Flow_From_Operating_Activities')
                subtotals={'before working capital':1163.408,'before interest tax and working capital':1457.804,
                           'nine month OCF':1059.910}
                subtotal_matches=[name for name,value in subtotals.items() if ocf is not None and abs(ocf-value)<=0.6]
                print(symbol,'noncomparable cash subtotal matches',subtotal_matches,flush=True)
                matched=abb_r12_ebita(symbol,record,period)
                print(symbol,'public filing anchor checks',checks,'expected period match',period=='2026-09-30',
                      'filing EBITA matched',bool(matched),'filing debt matched',bool(matched and matched.get('net_debt') is not None),
                      'filing FCFF matched',bool(matched and matched.get('fcff') is not None),flush=True)
            if symbol=='ARJO-B.ST' and trailing:
                record=trailing[0]
                period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                anchors={'net_Sales':(11119,), 'revenues':(11119,11135),
                         'operating_Income':(783,), 'cash_Flow_From_Operating_Activities':(1579,),
                         'net_Debt':(4240,)}
                checks={}
                for field,expected in anchors.items():
                    actual=bd_field(record,field)
                    checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=1.5 else 'mismatch')
                filing=official_r12_fcff(symbol,record,period)
                print(symbol,'public filing anchor checks',checks,'expected period match',period=='2026-09-30',
                      'official FCFF matched',bool(filing and filing.get('fcff') is not None),flush=True)
            if symbol in ('RUSTA.ST','BEIJ-B.ST','AFRY.ST','ALFA.ST','ABB.ST','LIFCO-B.ST','VOLO.ST','BOKUS.ST','BRAV.ST','ADDT-B.ST','INSTAL.ST','ATCO-B.ST','ALIF-B.ST','LAGR-B.ST','SAND.ST','ASSA-B.ST','EPI-A.ST','INDT.ST'):
                if trailing:
                    record=trailing[0]
                    period=str(record.get('report_End_Date') or record.get('reportEndDate'))[:10]
                    matched=abb_r12_ebita(symbol,record,period)
                    # Compare only against public filing anchors; log booleans, never raw provider values.
                    if symbol=='RUSTA.ST':
                        anchors={'net_Sales':(12913,), 'revenues':(12913,13165,12939),
                                 'operating_Income':(1002,), 'cash_Flow_From_Operating_Activities':(1949,),
                                 'net_Debt':(4819,)}
                        checks={}
                        for field,expected_values in anchors.items():
                            actual=bd_field(record,field)
                            checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected_values)<=1.5 else 'mismatch')
                        print(symbol,'public filing anchor checks',checks,
                              'provider period corrected',bool(record.get('_provider_report_end_date')),
                              'expected period match',period=='2026-07-31',
                              'official FCFF matched',bool(matched and matched.get('fcff') is not None),flush=True)
                    if symbol in ('AFRY.ST','ALFA.ST'):
                        anchors=({'net_Sales':(25276,), 'revenues':(25276,25295), 'operating_Income':(1448,),
                                  'cash_Flow_From_Operating_Activities':(2153,), 'net_Debt':(6285,)}
                                 if symbol=='AFRY.ST' else
                                 {'net_Sales':(71778,), 'revenues':(71778,), 'operating_Income':(11837,),
                                  'cash_Flow_From_Operating_Activities':(10419,), 'net_Debt':(13813,)})
                        checks={}
                        for field,expected in anchors.items():
                            actual=bd_field(record,field)
                            checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=1.5 else 'mismatch')
                        print(symbol,'public filing anchor checks',checks,flush=True)
                    if symbol in ('VOLO.ST','BEIJ-B.ST'):
                        anchors=({'net_Sales':(4594,), 'revenues':(4594,), 'operating_Income':(155,),
                                  'cash_Flow_From_Operating_Activities':(566,), 'net_Debt':(1669,)}
                                 if symbol=='VOLO.ST' else
                                 {'net_Sales':(39238,), 'revenues':(39238,39440), 'operating_Income':(3825,),
                                  'cash_Flow_From_Operating_Activities':(4331,), 'net_Debt':(11703,)})
                        checks={}
                        for field,expected in anchors.items():
                            actual=bd_field(record,field)
                            checks[field]='missing' if actual is None else ('match' if min(abs(actual-x) for x in expected)<=1.5 else 'mismatch')
                        print(symbol,'public filing anchor checks',checks,flush=True)
                    print(symbol,'official filing matched',bool(matched),'official restatement used',bool(matched and matched.get('restated_sales') is not None),'R12 period',period,
                          'R12 reporting currency',record.get('currency'),'matched R12 EBITA evidence',bool(model.get('r12_ebita_evidence')),flush=True)
                else: print(symbol,'no R12 record to reconcile',flush=True)
            if symbol=='ABB.ST':
                for event_kind in ('calendar','insider'):
                    event_rows,event_error=borsapi_instrument_events(symbol,key,event_kind)
                    print('ABB.ST',event_kind,'rows',len(event_rows),'status',event_error or 'OK',flush=True)
                    if event_error: raise AssertionError(event_error)
                for period,records in (('annual',annual_records),('R12',trailing)):
                    print(period,'response fields', sorted(records[0]) if records else [],flush=True)
        sys.exit(0)
    registry=json.loads(pathlib.Path('avanza-registry.json').read_text(encoding='utf-8'))['listings']
    expected=set(ALL_COMPANIES.values())
    assert set(registry)==expected, 'Avanza registry differs from active universe'
    assert len({str(entry.get('orderbook_id')) for entry in registry.values()})==len(expected), 'Duplicate Avanza orderbook IDs'
    rows=[]
    failures=[]
    for symbol in dict.fromkeys(ALL_COMPANIES.values()):
        try:
            info,hist,fin,cash,balance,quick,errors=fetch(symbol)
            v=valuation_engine(symbol,info,fin,cash,balance,quick,hist)
            if v.get('r12_ebita_conflict') is True:
                inputs=v.get('operating_inputs',v.get('inputs',{}))
                assert not v.get('r12_ebita_evidence'), 'Rejected EBITA evidence restored'
                assert numeric(inputs.get('EBITA')) is None and numeric(inputs.get('EBITA (beräknad)')) is None, 'Rejected EBITA restored to model inputs'
                assert 'EV/EBITA' not in v.get('models',{}), 'Rejected EBITA restored to valuation'
            assert all(numeric(value) is not None and numeric(value)>0 for value in v.get('models',{}).values()), 'Invalid constituent valuation'
            if v.get('target') is None or numeric(v.get('price')) is None or v['price']<=0:
                assert v.get('upside') is None and v.get('buy_limit') is None, 'Upside or buy limit without target and valid price'
            if v.get('target') is not None:
                assert info.get('_capital_structure_verified') is True, 'Target with unverified share structure'
                assert math.isfinite(v['target']) and v['target']>0, 'Invalid target'
                assert abs(v['target']-sum(v['models'].values())/len(v['models']))<1e-7, 'Inconsistent model target'
                if v.get('price') and v['price']>0:
                    assert abs(v['buy_limit']-v['target']*.8)<1e-7, 'Inconsistent buy limit'
                    assert abs(v['upside']-(v['target']/v['price']-1)*100)<1e-7, 'Inconsistent upside'
            # Only emit fixed diagnostic labels, never provider values or raw warnings.
            if not info.get('_capital_structure_verified'):
                cap_warnings=info.get('_cap_warnings') or []
                checks=(
                    ('NP3 kontroll: period','report-period'),
                    ('NP3 kontroll: currency','report-currency'),
                    ('NP3 kontroll: provider count present','share-count-missing'),
                    ('NP3 kontroll: provider count reconciled','share-count-conflict'),
                    ('NP3 kontroll: provider period accepted','provider-period-rejected'),
                    ('Ingen kontrollerbar aktuell aktiestock','unverified-share-count'),
                    ('Aktuell aktiekurs eller handelsvaluta saknas','common-quote'),
                    ('Instrumentregistret kunde inte kontrolleras','instrument-registry'),
                    ('Separat aktieslag','additional-class-count'),
                    ('NP3: preferensaktiens ISIN','preferred-identity'),
                    ('Aktuell preferensaktiekurs saknas','preferred-quote'),
                    ('NP3: stängningskurser','quote-date-mismatch'),
                    ('Ogiltig preferensaktiekurs','invalid-preferred-quote'),
                    ('Ogiltig stamaktiekurs','invalid-common-quote'),
                )
                class_checks=(
                    ('report-period','report-period'),('report-currency','report-currency'),
                    ('provider-count-present','share-count-missing'),('provider-count-reconciled','share-count-conflict'),
                    ('provider-period-accepted','provider-period-rejected'),('issuer-count-date','issuer-count-stale'),
                    ('listing-currency','listing-currency'),('instrument-identity','class-identity'),
                    ('quote-missing','class-quote-missing'),('quote-stale-or-invalid','class-quote-invalid'),
                    ('quote-date-mismatch','quote-date-mismatch'),
                )
                checks+=tuple((issuer+' kontroll: '+prefix,label)
                              for issuer in ('Sagax','Corem','Mips','Sleep Cycle','Lundbergs','Elanders','Bactiguard','Bure','HMS','Latour') for prefix,label in class_checks)
                labels=sorted({label for prefix,label in checks if any(str(w).startswith(prefix) for w in cap_warnings)})
                print(symbol,'share structure blockers',','.join(labels) or 'unclassified',flush=True)
            # Verify actual model output for report-backed historical cash references,
            # independently of the unit tests for the filing parsers.
            has_cash_reference=v.get('reported_fcf_reference') is not None
            if symbol in ('GARO.ST','XANO-B.ST','CYNCA.ST','YUBICO.ST','NIBE-B.ST','SYSR.ST','FOI-B.ST','KAR.ST','NOLA-B.ST','STORY-B.ST'):
                records=borsapi_r12_records(symbol,borsapi_key())
                record=records[0] if records else {}
                period=record.get('report_End_Date') or record.get('reportEndDate')
                checks=historical_cash_reference_diagnostics(symbol,record,period)
                print(symbol,'historical cash reference checks',checks,
                      'reference displayed',has_cash_reference,
                      'R12 integrity rejected',bool(v.get('r12_integrity_block')),flush=True)
            if symbol=='XANO-B.ST':
                # The UI's standalone issuer CFO is deliberately not the model's
                # historical FCF reference. Exercise the exact overview helper
                # with the actual authenticated primary record and Avanza snapshot.
                overview_records=[] if v.get('r12_integrity_block') else records
                overview_period=None
                overview_cfo=None
                if overview_records:
                    latest=overview_records[0]
                    p=str(latest.get('report_End_Date') or latest.get('reportEndDate'))[:10]
                    if overview_current_report(info.get('financialCurrency'),str(latest.get('currency') or '').upper(),p):
                        overview_period=p
                        overview_cfo=bd_field(latest,'cash_Flow_From_Operating_Activities')
                issuer_cfo=overview_xano_issuer_cfo(symbol,info,overview_period,overview_cfo)
                snapshot=info.get('_avanza_snapshot') or {}
                identity_ok=avanza_registry_identity_matches(registry[symbol],snapshot)
                reference_current=overview_current_report(info.get('financialCurrency'),'SEK','2026-09-30')
                primary_matches=(overview_period=='2026-09-30' and overview_cfo is not None
                                 and abs(overview_cfo-201)<=1.5)
                fallback_expected=(identity_ok and reference_current and
                                   (overview_period is None or overview_period<='2026-09-30')
                                   and not primary_matches)
                assert bool(issuer_cfo)==fallback_expected, 'XANO overview CFO fallback selection mismatch'
                if issuer_cfo:
                    assert issuer_cfo['value']==201e6 and issuer_cfo['period']=='2026-09-30', 'Invalid issuer CFO amount or period'
                    assert issuer_cfo['currency']=='SEK' and issuer_cfo['source'], 'Issuer CFO provenance missing'
                print(symbol,'overview issuer CFO audit',{'identity_verified':identity_ok,
                      'primary_matches_public_filing':primary_matches,
                      'issuer_fallback_selected':bool(issuer_cfo),
                      'separate_from_model_historical_fcf':True},flush=True)
            if symbol=='FOI-B.ST':
                # The UI's standalone issuer CFO is deliberately not the model's
                # historical FCF reference. Exercise the exact overview helper
                # with the actual authenticated primary record and Avanza snapshot.
                overview_records=[] if v.get('r12_integrity_block') else records
                overview_period=None
                overview_cfo=None
                if overview_records:
                    latest=overview_records[0]
                    p=str(latest.get('report_End_Date') or latest.get('reportEndDate'))[:10]
                    if overview_current_report(info.get('financialCurrency'),str(latest.get('currency') or '').upper(),p):
                        overview_period=p
                        overview_cfo=bd_field(latest,'cash_Flow_From_Operating_Activities')
                issuer_cfo=overview_fenix_issuer_cfo(symbol,info,overview_period,overview_cfo)
                snapshot=info.get('_avanza_snapshot') or {}
                identity_ok=avanza_registry_identity_matches(registry[symbol],snapshot)
                reference_current=overview_current_report(info.get('financialCurrency'),'EUR','2026-09-30')
                primary_matches=(overview_period=='2026-09-30' and overview_cfo is not None
                                 and abs(overview_cfo-64.0)<=0.3)
                fallback_expected=(identity_ok and reference_current and
                                   (overview_period is None or overview_period<='2026-09-30')
                                   and not primary_matches)
                assert bool(issuer_cfo)==fallback_expected, 'Fenix overview CFO fallback selection mismatch'
                if issuer_cfo:
                    assert issuer_cfo['value']==64e6 and issuer_cfo['period']=='2026-09-30', 'Invalid issuer CFO amount or period'
                    assert issuer_cfo['currency']=='EUR' and issuer_cfo['source'], 'Issuer CFO provenance missing'
                print(symbol,'overview issuer CFO audit',{'identity_verified':identity_ok,
                      'primary_matches_public_filing':primary_matches,
                      'issuer_fallback_selected':bool(issuer_cfo),
                      'separate_from_model_historical_fcf':True},flush=True)
            if has_cash_reference:
                ref_period=v.get('reported_fcf_period')
                operating_period=v.get('operating_period',v.get('period'))
                assert numeric(v.get('reported_fcf_reference')) is not None, 'Invalid historical cash reference'
                assert ref_period and ref_period==operating_period, 'Historical cash reference period mismatch'
                assert v.get('reported_fcf_currency') and v.get('reported_fcf_currency')==v.get('report_currency'), 'Historical cash reference currency mismatch'
                assert v.get('reported_fcf_sources') and v.get('reported_fcf_note'), 'Historical cash reference missing provenance'
                operating_inputs=v.get('operating_inputs',v.get('inputs',{}))
                assert numeric(operating_inputs.get('FCFF')) is None, 'Historical cash reference must not populate FCFF'
                assert 'DCF' not in v.get('models',{}), 'Historical cash reference must not populate DCF'
                assert v.get('target') is None and v.get('upside') is None and v.get('buy_limit') is None, 'Historical cash reference leaked into actionable valuation'
                assert not v.get('r12_integrity_block'), 'Historical cash reference leaked from rejected R12'
                print(symbol,'verified historical cash reference (not FCFF)',flush=True)
            avanza=info.get('_avanza_snapshot') or {}
            entry=registry[symbol]
            registry_match=avanza_registry_identity_matches(entry,avanza)
            stamp=numeric(avanza.get('quote_timestamp'))
            quote_age=dt.datetime.now(dt.timezone.utc).timestamp()-stamp/1000 if stamp is not None else None
            fresh=bool(avanza.get('verified') and avanza.get('quote_status')=='fresh' and numeric(avanza.get('price')) is not None and avanza['price']>0 and quote_age is not None and 0<=quote_age<=7*86400 and avanza.get('currency')==v.get('currency'))
            price_diagnostic=selected_price_diagnostic(info,v,hist,avanza,registry_match,dt.datetime.now(dt.timezone.utc))
            if price_diagnostic=='cross-source-price-divergence':
                print(symbol,'divergent quote trading-date diagnostic',divergent_quote_date_diagnostic(hist,avanza),flush=True)
                assert info.get('_price_cross_source_conflict') is True, 'Live divergence was not passed to the valuation engine'
                assert v.get('target') is None and v.get('upside') is None and v.get('buy_limit') is None, 'Divergent price leaked into actionable valuation'
            nav_only=v.get('nav_reference') is not None and not v.get('models')
            if nav_only:
                assert v.get('target') is None and v.get('upside') is None and v.get('buy_limit') is None, 'NAV reference leaked into target or upside'
            rows.append({'selected_price_diagnostic':price_diagnostic,'historical_cash_reference_verified':has_cash_reference,'capital_structure_verified':info.get('_capital_structure_verified') is True,'avanza_registry_match':registry_match,'avanza_identity_verified':bool(avanza.get('verified')),'avanza_fresh_quote':fresh,'avanza_quote_status':avanza.get('quote_status') or ('fresh' if fresh else 'unavailable'),'avanza_quote_timestamp':stamp,'nav_reference_only':nav_only,'upside':v.get('upside'),'price_source':info.get('_price_source'),'ticker':symbol,'category':v.get('category'),'target':v.get('target'),'price':v.get('price'),'method':v.get('method'),'period':v.get('period'),'inputs':str(v.get('inputs')),'models':str(v.get('models')),'missing':str(v.get('missing')),'source':v.get('source','Source not recorded'),'fetch_errors':str(errors),'annual_reports':not fin.empty,'price_history':not hist.empty,'report_verified':bool((v.get('r12_ebita_evidence') or {}).get('source') in ('Bolagsrapport (avstämd)','Bolagsrapport (omräknad kvarvarande verksamhet)') or (nav_only and v.get('nav_kind'))),'status':v.get('status'),'audit':str(v.get('audit',[])),'finite_positive_target':bool(v.get('target') is not None and math.isfinite(v['target']) and v['target']>0)})
        except Exception as e:
            failures.append(symbol+': '+str(e))
            rows.append({'ticker':symbol,'missing':type(e).__name__+': '+str(e),'report_verified':False})
        if rows[-1].get('category'):
            inputs=v.get('operating_inputs',v.get('inputs',{}))
            earnings=inputs.get('EBITA')
            if earnings is None: earnings=inputs.get('EBITA (beräknad)')
            debt,fx,shares,price=(inputs.get('Nettoskuld'),inputs.get('Valutakurs'),inputs.get('Antal aktier'),v.get('price'))
            applicable=v.get('category') in ('Rörelsedrivande bolag','Etablerade läkemedelsbolag')
            preferred=numeric(info.get('_preferred_cap'))
            # EV must include the verified market value of preferred capital.
            # The report currency conversion applies to both equity components.
            overview_info=dict(info,_operating_ev_bridge_status=v.get('operating_ev_bridge_status'))
            multiple=overview_verified_market_ev_ebita(overview_info,symbol,info.get('marketCap'),fx,debt,earnings,inputs.get('Minoritetsintresse (bokfört värde)')) if applicable else None
            r12_evidence=v.get('r12_ebita_evidence') or {}
            rows[-1].update({'r12_ebita_matched':bool(r12_evidence),'r12_ebita_source':r12_evidence.get('source'),
                             'model_period':v.get('operating_period',v.get('period')),
                             'ebita':earnings,'ev_ebita':multiple,'ebita_status':'Ej tillämpligt' if not applicable else 'Saknas EBITA' if earnings is None else 'Saknas jämförbar EV/EBITA' if multiple is None else 'Underlag finns',
                             'fcff_status':'Ej tillämpligt' if not applicable else 'Saknas FCFF' if numeric(inputs.get('FCFF')) is None else 'FCFF <= 0' if inputs['FCFF']<=0 else 'Underlag finns',
                             'dual_model_status':'Ej tillämpligt' if not applicable else 'Underlag finns' if {'EV/EBITA','DCF'}<=set(v.get('models',{})) and v.get('target') is not None else 'Ofullständig huvudmodell'})
        if rows[-1].get('dual_model_status') in ('Underlag finns','Ofullständig huvudmodell'):
            # Include every applicable company, not only failed models, in the
            # bridge denominator. The endpoint already validates/sorts periods.
            records=borsapi_r12_records(symbol,borsapi_key())
            gap=operating_gap_diagnostics(records[0] if records else {},v,dt.date.today())
            rows[-1]['operating_ev_bridge_status']=gap['operating_ev_bridge_status']
            if gap['operating_ev_bridge_status']=='unavailable':
                assert not {'EV/EBITA','EV/EBIT','DCF'} & set(v.get('models',{})), 'Unreconciled EV bridge leaked into model'
                assert v.get('reverse_growth') is None, 'Unreconciled EV bridge leaked into reverse DCF'
            if rows[-1]['dual_model_status']=='Underlag finns':
                assert gap['operating_ev_bridge_status']=='available', 'Complete operating model has no assessed EV bridge'
            else:
                rows[-1]['operating_gap_diagnostic']=str(gap)
                print(symbol,'operating model gap',gap,flush=True)
        print(symbol,'target present',bool(rows[-1].get('finite_positive_target')),rows[-1].get('ebita_status'),rows[-1].get('fcff_status'),rows[-1].get('dual_model_status'),'matched R12 EBITA',bool(rows[-1].get('r12_ebita_matched')),flush=True)
        pd.DataFrame(rows).to_csv('valuation-audit.csv',index=False)
    print('Total:',len(rows),'With target:',sum(r.get('target') is not None for r in rows))

    print('EBITA coverage:',pd.Series([r.get('ebita_status','Fel') for r in rows]).value_counts().to_dict(),flush=True)
    print('FCFF coverage:',pd.Series([r.get('fcff_status','Fel') for r in rows]).value_counts().to_dict(),flush=True)
    print('Dual model coverage:',pd.Series([r.get('dual_model_status','Fel') for r in rows]).value_counts().to_dict(),flush=True)
    applicable_rows=[r for r in rows if r.get('dual_model_status') in ('Underlag finns','Ofullständig huvudmodell')]
    print('Operating EV bridge coverage:',pd.Series([r.get('operating_ev_bridge_status','not-assessed') for r in applicable_rows]).value_counts().to_dict(),flush=True)
    bridge_priority=[r['ticker'] for r in applicable_rows if r.get('operating_ev_bridge_status')=='unavailable' and r.get('r12_ebita_matched') and r.get('fcff_status')=='Underlag finns']
    print('Matched EBITA and positive FCFF but unavailable EV bridge tickers:',','.join(sorted(bridge_priority)) or 'none',flush=True)
    print('Verified historical cash references (not FCFF):',sum(bool(r.get('historical_cash_reference_verified')) for r in rows),flush=True)
    print('Matched R12 EBITA evidence (separate from model):',sum(bool(r.get('r12_ebita_matched')) for r in rows),flush=True)
    print('Live Avanza identity coverage:',sum(bool(r.get('avanza_identity_verified')) for r in rows),'of',len(rows),flush=True)
    print('Live Avanza fresh quote coverage:',sum(bool(r.get('avanza_fresh_quote')) for r in rows),'of',len(rows),flush=True)
    print('Verified share structure coverage:',sum(bool(r.get('capital_structure_verified')) for r in rows),'of',len(rows),flush=True)
    print('Execution failures:',len(failures),flush=True)
    # Emit only public tickers and Boolean diagnostic classifications, never licensed financial data.
    for label,select in (
        ('Unverified share structure',lambda r:not r.get('capital_structure_verified')),
        ('Missing applicable EBITA',lambda r:r.get('ebita_status')=='Saknas EBITA'),
        ('Missing comparable EV/EBITA',lambda r:r.get('ebita_status')=='Saknas jämförbar EV/EBITA'),
        ('Missing applicable FCFF',lambda r:r.get('fcff_status')=='Saknas FCFF'),
        ('Nonpositive applicable FCFF',lambda r:r.get('fcff_status')=='FCFF <= 0'),
        ('Preliminary model review',lambda r:r.get('status')=='Preliminär värdering – kontroll krävs'),
        ('Missing independent target',lambda r:not r.get('finite_positive_target')),
    ):
        print(label+' tickers:',','.join(sorted(r['ticker'] for r in rows if select(r))) or 'none',flush=True)
    if not any(row.get('annual_reports') for row in rows) or not any(row.get('price_history') for row in rows):
        raise AssertionError('No live annual reports or price history were loaded')
    if not any(row.get('finite_positive_target') for row in rows):
        raise AssertionError('No live valuation produced a target')
    if failures: raise AssertionError('; '.join(failures))
    # Successful execution is not equivalent to complete valuation coverage.
    expected=set(ALL_COMPANIES.values())
    actual={r['ticker'] for r in rows}
    assert actual==expected and len(rows)==len(expected), 'Incomplete active universe audit'
    # A finite model marked preliminary by the production engine is not a
    # fully verified investment target, even when both equations ran.
    preliminary=[r['ticker'] for r in rows if r.get('finite_positive_target') and r.get('status')=='Preliminär värdering – kontroll krävs']
    print('Preliminary positive targets requiring review:',len(preliminary),flush=True)
    missing_targets=[r['ticker'] for r in rows if not r.get('finite_positive_target') or r.get('nav_reference_only')]
    missing_upside=[r['ticker'] for r in rows if numeric(r.get('upside')) is None or r.get('nav_reference_only')]
    print('Independent positive model targets:',len(rows)-len(missing_targets),'of',len(rows),flush=True)
    print('NAV reference only:',sum(bool(r.get('nav_reference_only')) for r in rows),flush=True)
    print('Comparable model upside coverage:',len(rows)-len(missing_upside),'of',len(rows),flush=True)
    missing_dual=[r['ticker'] for r in rows if r.get('dual_model_status') not in ('Ej tillämpligt','Underlag finns')]
    missing_identity=[r['ticker'] for r in rows if not r.get('avanza_identity_verified')]
    missing_registry=[r['ticker'] for r in rows if not r.get('avanza_registry_match')]
    print('Live Avanza registry ID and identity coverage:',len(rows)-len(missing_registry),'of',len(rows),flush=True)
    if missing_registry: print('Registry entries requiring rediscovery:',','.join(missing_registry),flush=True)
    missing_quotes=[r['ticker'] for r in rows if not r.get('avanza_fresh_quote') or
                    numeric(r.get('price')) is None or r['price']<=0]
    if missing_quotes:
        print('Avanza quote coverage gaps:',','.join(r['ticker']+':'+str(r.get('avanza_quote_status','unavailable')) for r in rows if r['ticker'] in missing_quotes),flush=True)
    print('Positive targets without preliminary review flags:',len(rows)-len(missing_targets)-len(preliminary),'of',len(rows),flush=True)
    missing_capital=[r['ticker'] for r in rows if not r.get('capital_structure_verified')]
    unverified_model_prices=[r for r in rows if r.get('selected_price_diagnostic') not in ('primary-verified','avanza-verified')]
    print('Verified selected valuation prices:',len(rows)-len(unverified_model_prices),'of',len(rows),flush=True)
    if unverified_model_prices:
        print('Selected valuation price blockers:',','.join(r['ticker']+':'+str(r.get('selected_price_diagnostic','missing')) for r in unverified_model_prices),flush=True)
    incomplete=bool(missing_targets or missing_upside or missing_dual or missing_identity or missing_registry or missing_quotes or missing_capital or preliminary or unverified_model_prices)
    print('Missing verified capital structures:',len(missing_capital),flush=True)
    print('Publication coverage gate:', 'NOT READY' if incomplete else 'PASS',flush=True)
    print('Missing independent positive targets:',len(missing_targets),'Missing comparable upside:',len(missing_upside),'Missing applicable dual models:',len(missing_dual),
          'Missing verified identities:',len(missing_identity),'Missing fresh quotes:',len(missing_quotes),flush=True)
    if '--require-complete' in sys.argv and incomplete:
        raise AssertionError('Publication coverage gate failed: incomplete targets, models, capital structures, identities or prices')
