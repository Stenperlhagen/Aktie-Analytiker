import ast
import math
import re
import unittest
from pathlib import Path
from unittest.mock import Mock
import pandas as pd

SOURCE = Path("app.py").read_text(encoding="utf-8")
TREE = ast.parse(SOURCE)

def load_function(name, namespace):
    node = next(n for n in TREE.body if isinstance(n, ast.FunctionDef) and n.name == name)
    node.decorator_list = []
    exec(compile(ast.Module(body=[node], type_ignores=[]), "app.py", "exec"), namespace)
    return namespace[name]

class QualityTests(unittest.TestCase):

    def test_fenix_issuer_cfo_respects_report_currency_and_verified_listing(self):
        ns={"pd":pd,"math":math}
        for name in ("numeric","overview_current_report","overview_fenix_issuer_cfo"):
            load_function(name,ns)
        f=ns["overview_fenix_issuer_cfo"]
        snapshot={"verified":True,"isin":"CH0242214887","id":"488741","ticker":"FOI B","market":"XSTO","currency":"SEK"}
        info={"financialCurrency":"EUR","_avanza_snapshot":snapshot}
        def run(p="2026-09-30",v=80,today="2026-12-07",meta=info,symbol="FOI-B.ST"):
            return f(symbol,meta,p,v,today)
        ref=run()
        self.assertEqual(ref["value"],64e6)
        self.assertEqual(ref["currency"],"EUR")
        self.assertEqual(ref["period"],"2026-09-30")
        self.assertTrue(ref["source"].startswith("https://attachment.news.eu.nasdaq.com/"))
        self.assertNotIn("fcff",ref)
        self.assertEqual(run(None,None)["value"],64e6)
        self.assertIsNone(run(v=64.1))
        self.assertIsNone(run(p="2026-12-31"))
        self.assertIsNone(run(p="invalid"))
        self.assertIsNone(run(today="2026-10-27"))
        self.assertIsNone(run(today="2027-04-01"))
        self.assertIsNone(run(symbol="FOI-A.ST"))
        self.assertIsNone(run(meta=dict(info,financialCurrency="SEK")))
        for key in snapshot:
            self.assertIsNone(run(meta=dict(info,_avanza_snapshot={**snapshot,key:None})))
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        self.assertNotIn("overview_fenix_issuer_cfo",ast.unparse(engine))
        self.assertIn("for ref in (xano_cfo_reference,fenix_cfo_reference)",SOURCE)

    def test_xano_issuer_cfo_fallback_is_dated_and_separate_from_valuation(self):
        ns={"pd":pd,"math":math}
        for name in ("numeric","overview_current_report","overview_xano_issuer_cfo"):
            load_function(name,ns)
        f=ns["overview_xano_issuer_cfo"]
        snapshot={"verified":True,"isin":"SE0018014151","id":"5415","ticker":"XANO B","market":"XSTO","currency":"SEK"}
        info={"financialCurrency":"SEK","_avanza_snapshot":snapshot}
        def run(p="2026-09-30",v=285,today="2026-12-07",meta=info,symbol="XANO-B.ST"):
            return f(symbol,meta,p,v,today)
        reference=run()
        self.assertEqual(reference["value"],201e6)
        self.assertEqual(reference["period"],"2026-09-30")
        self.assertEqual(reference["currency"],"SEK")
        self.assertNotIn("fcff",reference)
        self.assertEqual(run(None,None)["value"],201e6)
        self.assertIsNone(run(v=201))
        self.assertIsNone(run(p="2026-12-31"))
        self.assertIsNone(run(p="invalid"))
        self.assertIsNone(run(today="2026-10-28"))
        self.assertIsNone(run(today="2027-04-01"))
        self.assertIsNone(run(symbol="XANO-A.ST"))
        self.assertIsNone(run(meta=dict(info,financialCurrency="EUR")))
        for key in snapshot:
            self.assertIsNone(run(meta=dict(info,_avanza_snapshot={**snapshot,key:None})))
        self.assertIn("reported.pop('free_cash_flow',None)",SOURCE)
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        self.assertNotIn("overview_xano_issuer_cfo",ast.unparse(engine))


    def test_legacy_filing_fallbacks_preserve_verified_share_count_and_eps(self):
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        fallbacks=[n for n in ast.walk(engine) if isinstance(n,ast.If)
                   and "allow_report_fallback" in ast.unparse(n.test)]
        self.assertEqual(len(fallbacks),3)
        for block in fallbacks:
            # Exercise each branch with intentionally different current shares/EPS.
            # A historical issuer snapshot is not the current capital denominator.
            ns={"shares":987654321,"price":100,"currency":"SEK","out":{"pe_ttm":17,"missing":[]},
                "VOLATI_Q3_2026":{"ebita_ltm":100,"net_debt":20,"ordinary_shares":123,
                                  "as_of":"2026-09-30","source":"issuer"},
                "fx_rate":lambda a,b:1}
            exec(compile(ast.Module(body=block.body,type_ignores=[]),"app.py","exec"),ns)
            self.assertEqual(ns["shares"],987654321)
            self.assertEqual(ns["out"]["pe_ttm"],17)
            self.assertEqual(ns["out"]["period"],"2026-09-30")

    def test_final_target_requires_explicit_capital_and_share_structure_verification(self):
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        guard=next(n for n in engine.body if isinstance(n,ast.If)
                   and "_cap_verified" in ast.unparse(n.test)
                   and "_capital_structure_verified" in ast.unparse(n.test))
        code=compile(ast.Module(body=[guard],type_ignores=[]),"app.py","exec")
        def run(info):
            out={"models":{"EV/EBITA":100,"DCF":200},"target":150,
                 "reverse_growth":0.1,"unreviewed_target":150}
            scope={"info":info,"out":out,"target":150}
            exec(code,scope)
            return scope
        flags={"_cap_verified":True,"_capital_structure_verified":True}
        self.assertEqual(run(flags)["out"]["target"],150)
        for key in flags:
            for value in (None,False,1,"true"):
                result=run(dict(flags,**{key:value}))
                self.assertIsNone(result["target"])
                self.assertIsNone(result["out"]["target"])
                self.assertEqual(result["out"]["models"],{})
                self.assertNotIn("reverse_growth",result["out"])
                self.assertNotIn("unreviewed_target",result["out"])
            self.assertIsNone(run({k:v for k,v in flags.items() if k!=key})["out"]["target"])


    def test_cross_source_price_conflict_blocks_actionable_valuation(self):
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        guard=next(n for n in engine.body if isinstance(n,ast.If)
                   and "_price_cross_source_conflict" in ast.unparse(n.test))
        code=compile(ast.Module(body=[guard],type_ignores=[]),"app.py","exec")
        def run(conflict):
            out={"models":{"EV/EBITA":100,"DCF":200},"target":150,
                 "reverse_growth":0.1,"unreviewed_target":150,"missing":[],"pe_ttm":12.5}
            scope={"info":{"_price_cross_source_conflict":conflict},"out":out,"target":150}
            exec(code,scope)
            return scope
        self.assertEqual(run(False)["out"]["target"],150)
        result=run(True)
        self.assertIsNone(result["target"])
        self.assertIsNone(result["out"]["target"])
        self.assertEqual(result["out"]["models"],{})
        self.assertNotIn("reverse_growth",result["out"])
        self.assertNotIn("unreviewed_target",result["out"])
        self.assertIsNone(result["out"]["pe_ttm"])
        self.assertEqual(run(False)["out"]["pe_ttm"],12.5)
        self.assertIn("kurspotential spärrade",result["out"]["missing"][0])
        self.assertIn("info['_price_cross_source_conflict']=bool(",SOURCE)

    def test_final_model_guard_rejects_nonpositive_or_nonfinite_constituents(self):
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        guard=next(n for n in engine.body if isinstance(n,ast.If)
                   and "Ogiltigt modellvärde efter värdering eller kapitaljustering" in ast.unparse(n))
        ns={"math":math}
        load_function("numeric",ns)
        code=compile(ast.Module(body=[guard],type_ignores=[]),"app.py","exec")
        def run(models,target):
            out={"models":models,"target":target,"reverse_growth":0.1,"unreviewed_target":target}
            exec(code,ns,{"out":out})
            return out
        self.assertEqual(run({"EV/EBITA":100,"DCF":200},150)["target"],150)
        for value in (0,-1,float("nan"),float("inf"),True,None):
            result=run({"EV/EBITA":100,"DCF":value},50)
            self.assertIsNone(result["target"])
            self.assertEqual(result["models"],{})
            self.assertNotIn("reverse_growth",result)
            self.assertNotIn("unreviewed_target",result)
        self.assertIsNone(run({"EV/EBITA":100,"DCF":200},float("inf"))["target"])
        self.assertIsNone(run({"EV/EBITA":100,"DCF":200},None)["target"])


    def test_operating_overview_preserves_current_periods_and_rejects_mixing(self):
        ns={"pd":pd,"math":math}
        for name in ("numeric","_annual_balance_value","matched_current_annual_period","annual_operating_overview"):
            load_function(name,ns)
        calc=ns["annual_operating_overview"]
        p,q=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")
        f=pd.DataFrame({p:[120,24,30],q:[100,20,25]},index=["Total Revenue","Operating Income","EBITDA"])
        c=pd.DataFrame({p:[21,6],q:[20,5]},index=["Operating Cash Flow","Depreciation And Amortization"])
        b=pd.DataFrame({p:[60],q:[50]},index=["Net Debt"])
        def run(fin=f,cash=c,balance=b,ccy="SEK",today="2026-12-06"):
            return calc(fin,cash,balance,ccy,today)
        self.assertAlmostEqual(run()["growth"],20)
        self.assertAlmostEqual(run()["margin"],0.2)
        self.assertEqual(run()["opcf"],21)
        self.assertEqual(run()["leverage"],2)
        self.assertEqual(run()["income_period"],"2025-12-31")
        self.assertEqual(run()["cash_period"],"2025-12-31")
        other=b.rename(columns={p:pd.Timestamp("2026-03-31")})
        self.assertIsNone(run(balance=other)["leverage"])
        self.assertIsNone(run(balance=b[[q]])["leverage"])
        cash_new=c.rename(columns={p:pd.Timestamp("2026-03-31")})
        self.assertEqual(run(cash=cash_new)["cash_period"],"2026-03-31")
        no_ebitda=f.drop("EBITDA")
        self.assertEqual(run(fin=no_ebitda)["leverage"],2)
        self.assertIsNone(run(fin=no_ebitda,cash=cash_new)["leverage"])
        missing=f.copy()
        missing.loc["Total Revenue",p]=float("nan")
        self.assertIsNone(run(fin=missing)["growth"])
        self.assertIsNone(run(fin=missing)["revenue"])
        self.assertIsNone(run(fin=f.rename(columns={q:p}))["revenue"])
        self.assertIsNone(run(ccy=None)["opcf"])
        self.assertIsNone(run(today="2027-12-06")["margin"])
        self.assertIn("annual_operating=annual_operating_overview(fin,cash,balance,report_ccy)",SOURCE)
        self.assertNotIn("if revenue is None: revenue=_record_number(latest",SOURCE)
        self.assertNotIn("sales_growth_pct=(current_rev/prior_rev-1)*100",SOURCE)


    def test_bank_annual_overview_uses_latest_valid_fields_without_period_mixing(self):
        ns={"pd":pd,"math":math}
        for name in ("numeric","_annual_balance_value","matched_current_annual_period","bank_annual_overview"):
            load_function(name,ns)
        calc=ns["bank_annual_overview"]
        p,q=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")
        f=pd.DataFrame({p:[50,100,-45],q:[40,80,-30]},index=["Net Interest Income","Total Revenue","Non Interest Expense"])
        b=pd.DataFrame({p:[17,100],q:[16,100]},index=["CET1 Capital","Risk Weighted Assets"])
        def run(fin=f,balance=b,ccy="SEK",today="2026-12-06"):
            return calc(fin,balance,ccy,today)
        self.assertAlmostEqual(run()["ki"],45)
        self.assertAlmostEqual(run()["cet1"],17)
        self.assertEqual(run()["interest"],50)
        self.assertEqual(run()["income_period"],p)
        self.assertEqual(run()["balance_period"],p)
        missing=b.copy()
        missing.loc["CET1 Capital",p]=float("nan")
        self.assertIsNone(run(balance=missing)["cet1"])
        missing=f.copy()
        missing.loc["Non Interest Expense",p]=float("nan")
        self.assertIsNone(run(fin=missing)["ki"])
        self.assertIsNone(run(balance=b.rename(columns={q:p}))["cet1"])
        self.assertIsNone(run(fin=f.rename(columns={q:"invalid"}))["ki"])
        self.assertIsNone(run(ccy=None)["interest"])
        self.assertIsNone(run(today="2027-12-06")["cet1"])
        self.assertIn("annual_bank=bank_annual_overview(fin,balance,report_ccy)",SOURCE)


    def test_roic_requires_current_matched_currency_and_consecutive_balance_periods(self):
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        load_function("matched_current_annual_period",ns)
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        row=next(n for n in engine.body if isinstance(n,ast.FunctionDef) and n.name=="row")
        block=next(n for n in engine.body if isinstance(n,ast.If) and any(
            isinstance(child,ast.Assign) and any(isinstance(t,ast.Subscript) and
                isinstance(t.slice,ast.Constant) and t.slice.value=="roic" for t in child.targets)
            for child in ast.walk(n)))
        code=compile(ast.Module(body=[row,block],type_ignores=[]),"app.py","exec")
        p=pd.Timestamp.today().normalize()-pd.Timedelta(days=340)
        q=p-pd.Timedelta(days=365)
        f=pd.DataFrame({p:[100,20,100],q:[80,16,80]},index=["Operating Income","Tax Provision","Pretax Income"])
        b=pd.DataFrame({p:[500],q:[300]},index=["Invested Capital"])
        def run(fin=f,balance=b,report="SEK"):
            scope={**ns,"fin":fin,"balance":balance,"report":report,
                   "category":"Rörelsedrivande bolag","out":{"roic":None}}
            exec(code,scope)
            return scope["out"]
        self.assertAlmostEqual(run()["roic"],20.0)
        self.assertEqual(run()["roic_period"],str(p.date()))
        self.assertIsNone(run(report=None)["roic"])
        self.assertIsNone(run(fin=f.rename(columns={p:p+pd.Timedelta(days=30)}))["roic"])
        self.assertIsNone(run(balance=b.rename(columns={q:q-pd.Timedelta(days=90)}))["roic"])
        self.assertIsNone(run(balance=b.assign(**{}).rename(columns={q:p}))["roic"])
        self.assertIsNone(run(fin=f.rename(columns={p:p-pd.Timedelta(days=730),q:q-pd.Timedelta(days=730)}),
                              balance=b.rename(columns={p:p-pd.Timedelta(days=730),q:q-pd.Timedelta(days=730)}))["roic"])
        intervening=b.copy()
        intervening[p-pd.Timedelta(days=90)]=450
        self.assertIsNone(run(balance=intervening)["roic"])

    def test_operating_annual_period_requires_latest_matched_current_statements(self):
        calc=load_function("matched_current_annual_period",{"pd":pd})
        p,q,r=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31"),pd.Timestamp("2026-03-31")
        a=pd.DataFrame({p:[100],q:[80]},index=["Operating Income"])
        b=pd.DataFrame({p:[200],q:[160]},index=["Net Debt"])
        c=pd.DataFrame({p:[50],q:[40]},index=["Capital Expenditure"])
        def run(*frames,currency="SEK",today="2026-12-06"):
            return calc(frames,currency,today)
        self.assertEqual(run(a,b,c),p)
        self.assertIsNone(run(a,b.rename(columns={p:r})))
        self.assertIsNone(run(a,b,c.rename(columns={p:r})))
        self.assertIsNone(run(a,b,c[[q]]))
        self.assertIsNone(run(a,b,c,currency=None))
        self.assertIsNone(run(a,b,c,today="2027-12-06"))
        self.assertIsNone(run(a,b,c,today="2025-12-30"))
        self.assertIsNone(run(a,b.rename(columns={q:"unknown"})))
        self.assertIsNone(run(a,b.rename(columns={q:p})))
        self.assertIn("annual_period=matched_current_annual_period((fin,balance),report)",SOURCE)
        self.assertIn("cash_period=matched_current_annual_period((fin,balance,cash),report)",SOURCE)



    def test_sector_overview_annual_fields_never_fall_back_to_older_year(self):
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        load_function("_annual_balance_value",ns)
        calc=load_function("current_sector_annual_metric",ns)
        p,q=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")
        frame=pd.DataFrame({p:[100,None,0],q:[80,30,1]},index=["Net Debt","Rental Revenue","Cash And Cash Equivalents"])
        def run(labels, data=frame, currency="SEK", date="2026-12-06"):
            return calc(data,labels,currency,date)
        self.assertEqual(run(["Net Debt"]),(100,"2025-12-31"))
        self.assertEqual(run(["Rental Revenue"]),(None,None))
        self.assertEqual(run(["Cash And Cash Equivalents"]),(0,"2025-12-31"))
        self.assertEqual(run(["Net Debt"],currency=None),(None,None))
        self.assertEqual(run(["Net Debt"],date="2027-12-06"),(None,None))
        self.assertEqual(run(["Net Debt"],date="2025-12-30"),(None,None))
        self.assertEqual(run(["Net Debt"],data=frame.rename(columns={q:"unknown"})),(None,None))
        self.assertEqual(run(["Net Debt"],data=frame.rename(columns={q:p})),(None,None))
        self.assertEqual(run(["Net Debt"],data=frame.rename(columns={q:"2025-12-31"})),(None,None))
        self.assertEqual(run(["Net Debt"],data=frame.rename(index={"Rental Revenue":"Net Debt"})),(None,None))
        self.assertIn("amount,period=current_sector_annual_metric(frame,labels,report_ccy)",SOURCE)
        self.assertNotIn("val(info,'combinedRatio')",SOURCE)


    def test_nordea_audited_common_equity_requires_two_reconciled_group_periods(self):
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        supplement=load_function("nordea_annual_common_equity",ns)
        roe=load_function("matched_annual_bank_roe",ns)
        p,q=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")
        fin=pd.DataFrame({p:[4840e6],q:[5059e6]},index=["Net Income Common Stockholders"])
        bal=pd.DataFrame({p:[654350e6,32419e6],q:[623355e6,32436e6]},index=["Total Assets","Total Equity Gross Minority Interest"])
        f,b,ok=supplement(fin,bal,"EUR")
        self.assertTrue(ok)
        self.assertEqual(f.at["Net Income Common Stockholders",p],4814e6)
        self.assertEqual(f.at["Borsdata Profit To Equity Holders (Original)",p],4840e6)
        self.assertEqual(b.at["Common Stock Equity",q],31686e6)
        self.assertEqual(b.at["Common Stock Equity",p],32419e6)
        self.assertAlmostEqual(roe(f,b,"2026-12-06")["roe"],4814/((32419+31686)/2))
        self.assertNotIn("Common Stock Equity",bal.index)
        for currency in ("SEK",None):
            self.assertFalse(supplement(fin,bal,currency)[2])
        self.assertFalse(supplement(fin,bal.drop(columns=q),"EUR")[2])
        wrong=bal.copy()
        wrong.at["Total Assets",p]=442189e6  # parent company, not consolidated
        self.assertFalse(supplement(fin,wrong,"EUR")[2])
        wrong=fin.copy()
        wrong.at["Net Income Common Stockholders",p]=4700e6
        self.assertFalse(supplement(wrong,bal,"EUR")[2])
        wrong=fin.copy()
        wrong.loc["Net Income Applicable To Common Shares",p]=4800e6
        self.assertFalse(supplement(wrong,bal,"EUR")[2])
        self.assertIn("nordea_annual_common_equity(fin,balance,info.get('financialCurrency'))",SOURCE)


    def test_investment_overview_separates_common_equity_pb_from_group_r12_equity(self):
        ns={"pd":pd,"math":math,"re":re,"fx_rate":lambda source,dest:10 if (source,dest)==("EUR","SEK") else None}
        for name in ("numeric","bd_field","overview_current_report","_annual_balance_value","matched_annual_bank_roe"):
            load_function(name,ns)
        calc=load_function("investment_overview_basis",ns)
        dates=pd.to_datetime(["2025-12-31","2024-12-31"])
        fin=pd.DataFrame([[30e6,20e6]],index=["Net Income Common Stockholders"],columns=dates)
        balance=pd.DataFrame([[100e6,80e6],[150e6,120e6]],index=["Common Stock Equity","Stockholders Equity"],columns=dates)
        record={"currency":"EUR","report_End_Date":"2026-09-30","total_Equity":160,"profit_To_Equity_Holders":35}
        info={"_cap_verified":True,"_capital_structure_verified":True,"_common_cap":2e9,"marketCap":2.5e9}
        today="2026-12-05"
        def run(rec=record,capital=info,bal=balance,inc=fin,report="EUR",trade="SEK",date=today):
            return calc(inc,bal,rec,report,trade,capital,date)
        result=run()
        self.assertEqual(result["equity"],160e6)
        self.assertEqual(result["equity_label"],"Eget kapital (koncern)")
        self.assertEqual(result["equity_period"],"R12 2026-09-30")
        self.assertEqual(result["profit"],35e6)
        self.assertEqual(result["profit_period"],"R12 2026-09-30")
        self.assertEqual(result["pb"],2.0)
        self.assertEqual(result["pb_period"],"Helår 2025-12-31")
        self.assertAlmostEqual(result["roe"],100*30/90)
        self.assertEqual(result["roe_period"],"Helår 2025-12-31")
        for rec in (dict(record,currency="SEK"),dict(record,report_End_Date="2026-12-31"),dict(record,report_End_Date="2026-03-31"),dict(record,reportEndDate="2026-06-30")):
            fallback=run(rec)
            self.assertEqual(fallback["equity"],100e6)
            self.assertEqual(fallback["profit"],30e6)
            self.assertEqual(fallback["equity_period"],"Helår 2025-12-31")
        for bad in (dict(info,_cap_verified=False),dict(info,_capital_structure_verified=False),dict(info,_common_cap=None),dict(info,_common_cap=0)):
            self.assertIsNone(run(capital=bad)["pb"])
        group_only=balance.drop(index="Common Stock Equity")
        self.assertIsNone(run(bal=group_only)["pb"])
        self.assertIsNone(run(bal=group_only)["roe"])
        self.assertIsNone(run(trade="DKK")["pb"])
        self.assertIsNone(run(report=None)["equity"])
        self.assertIsNone(run(date="2027-12-05")["pb"])
        zero=run(dict(record,profit_To_Equity_Holders=0))
        self.assertEqual(zero["profit"],0)
        self.assertIn("basis=investment_overview_basis(fin,balance,bd_overview[0] if bd_overview_period else None",SOURCE)

    def test_bank_records_require_current_report_currency_and_issuer_quarter(self):
        ns={"pd":pd,"math":math,"re":re}
        load_function("overview_current_report",ns)
        period=load_function("bank_record_period",ns)
        snapshot=load_function("bank_q3_2026_snapshot",ns)
        today="2026-12-05"
        row={"period_end_date":"2026-09-30","currency":"SEK"}
        self.assertEqual(period(row,"SEK",today),"2026-09-30")
        for bad in (None,"invalid","2026-12-31","2026-03-31","2026-09-30T00:00:00",20260930):
            self.assertIsNone(period({**row,"period_end_date":bad},"SEK",today))
        self.assertIsNone(period(row,"EUR",today))
        self.assertIsNone(period({**row,"currency":None},"SEK",today))
        nordea=snapshot("NDA-SE.ST","EUR",today)
        self.assertEqual((nordea["ki"],nordea["cet1"],nordea["credit_loss"]),(45.6,15.8,0.07))
        self.assertTrue(nordea["source"].startswith("https://www.nordea.com/"))
        self.assertIsNone(snapshot("NDA-SE.ST","SEK",today))
        self.assertIsNone(snapshot("NDA-SE.ST","EUR","2026-09-29"))
        self.assertIsNone(snapshot("NDA-SE.ST","EUR","2027-04-01"))
        self.assertIsNone(snapshot("OTHER.ST","SEK",today))
        for symbol in ("SEB-A.ST","SEB-C.ST"):
            seb=snapshot(symbol,"SEK",today)
            self.assertAlmostEqual(seb["ki"],8178/18626*100)
            self.assertEqual(seb["cet1"],17.1)
            self.assertIsNone(seb["credit_loss"])
            self.assertTrue(seb["source"].startswith("https://sebgroup.com/"))
        self.assertEqual(snapshot("SHB-A.ST","SEK",today)["credit_loss"],0.0)
        self.assertIn("period=bank_record_period(record,report_ccy)",SOURCE)
        self.assertIn("period>=cet1_period",SOURCE)
        self.assertIn("overview_current_report(report_ccy,'SEK',end)",SOURCE)
        self.assertNotIn("interest=_record_number(bank_record",SOURCE)
        self.assertNotIn("bank_report_data=",SOURCE)


    def test_bank_overview_labels_and_dated_pb(self):
        ns={"pd":pd,"math":math,"re":re,"fx_rate":lambda source,dest:10 if (source,dest)==("EUR","SEK") else 1}
        for name in ("numeric","matched_annual_bank_roe","_annual_balance_value","investment_overview_basis"):
            load_function(name,ns)
        label=load_function("bank_overview_label",ns)
        for raw,expected in (("EBITA (MSEK)","EBITA"),("EBITA","EBITA"),("EBITA (rapportperiod)","EBITA"),("Nettoskuld/EBITDA (R12 2026-09-30)","Nettoskuld/EBITDA"),("EV/EBITA (R12)","EV/EBITA"),("Operativt kassaflöde (MEUR)","Operativt kassaflöde"),("Rörelsemarginal","Rörelsemarginal")):
            self.assertEqual(label(raw),expected)
        pb=load_function("bank_overview_pb",ns)
        dates=pd.to_datetime(["2025-12-31","2024-12-31"])
        fin=pd.DataFrame([[30,20]],index=["Net Income Common Stockholders"],columns=dates)
        balance=pd.DataFrame([[100,80]],index=["Common Stock Equity"],columns=dates)
        verified={"_cap_verified":True,"_capital_structure_verified":True,"_common_cap":2000,"marketCap":2500}
        self.assertEqual(pb(fin,balance,"EUR","SEK",verified,"2026-12-05"),(2.0,"2025-12-31"))
        self.assertEqual(pb(fin,balance,"SEK","SEK",dict(verified,_common_cap=200),"2026-12-05"),(2.0,"2025-12-31"))
        self.assertEqual(pb(fin,balance,"EUR","SEK",{},"2026-12-05"),(None,None))
        self.assertEqual(pb(fin,balance,"EUR","SEK",verified,"2027-12-05"),(None,None))
        self.assertEqual(pb(fin,balance.rename(index={"Common Stock Equity":"Stockholders Equity"}),"EUR","SEK",verified,"2026-12-05"),(None,None))
        self.assertEqual(pb(fin,balance,None,"SEK",verified,"2026-12-05"),(None,None))
        # Observed P/B is valid without earnings or the opening equity balance.
        self.assertEqual(pb(pd.DataFrame(),balance.iloc[:,:1],"EUR","SEK",verified,"2026-12-05"),(2.0,"2025-12-31"))
        self.assertEqual(pb(fin,balance,"EUR","SEK",dict(verified,_common_cap=None),"2026-12-05"),(None,None))
        self.assertEqual(pb(fin,balance,"EUR","SEK",dict(verified,_capital_structure_verified=False),"2026-12-05"),(None,None))
        self.assertEqual(pb(fin,balance.rename(columns={dates[0]:pd.Timestamp("2026-12-31")}),"EUR","SEK",verified,"2026-12-05"),(None,None))
        self.assertIn("pb,pb_period=bank_overview_pb(fin,balance,report_ccy,quote_ccy,info)",SOURCE)
        self.assertIn("replacements.get(bank_overview_label(label),(label,value))",SOURCE)

    def test_overview_leverage_prefers_dated_primary_report_and_rejects_undated_kpi(self):
        ns={"pd":pd,"math":math,"re":re}
        for name in ("numeric","bd_field","overview_current_report"):
            load_function(name,ns)
        calc=load_function("overview_r12_leverage",ns)
        record={"currency":"SEK","report_End_Date":"2026-09-30","net_Debt":120,"ebitda":40}
        today="2026-12-05"
        self.assertEqual(calc(record,"SEK",today),(3.0,"2026-09-30"))
        self.assertEqual(calc({**record,"net_Debt":-10},"SEK",today),(-0.25,"2026-09-30"))
        self.assertEqual(calc({**record,"net_Debt":0},"SEK",today),(0.0,"2026-09-30"))
        self.assertIsNone(calc(record,"EUR",today))
        self.assertIsNone(calc(record,None,today))
        for bad in (None,"invalid","2026-03-31","2026-12-31"):
            self.assertIsNone(calc({**record,"report_End_Date":bad},"SEK",today))
        for bad in (0,-1,None,float("inf"),True):
            self.assertIsNone(calc({**record,"ebitda":bad},"SEK",today))
        self.assertIsNone(calc({**record,"reportEndDate":"2026-06-30"},"SEK",today))
        self.assertIsNone(calc({**record,"netDebt":121},"SEK",today))
        self.assertIsNone(calc({**record,"net_Debt":None},"SEK",today))
        self.assertIn("leverage=overview_r12_leverage(bd_overview[0],report_ccy)",SOURCE)
        self.assertNotIn("bd_kpis,bd_kpi_error=borsapi_debt_ebitda_map",SOURCE)
        self.assertIn("elif not valuation_result.get('r12_integrity_block') and bd_overview:",SOURCE)
        self.assertIn("leverage_period='R12 '+period",SOURCE)
        self.assertIn("netdebt_ebitda=leverage_period=None",SOURCE)

    def test_overview_pe_respects_verified_loss_zero_and_capital_event_blocks(self):
        ns={"math":math,"show":lambda value,suffix:f"{value:g}{suffix}"}
        load_function("numeric",ns)
        display=load_function("overview_pe_display",ns)
        self.assertEqual(display(12.5,False,False,"Börsdata R12"),"12.5×")
        self.assertEqual(display(None,True,True,"Värderingsmotor"),"Ej definierat (nollvinst)")
        self.assertEqual(display(None,False,True,"Börsdata års-EPS"),"Ej meningsfullt (förlust)")
        self.assertEqual(display(-12,False,True,"Värderingsmotor"),"Ej meningsfullt (förlust)")
        self.assertEqual(display(None,False,False,"Värderingsmotor"),"Saknas")
        self.assertEqual(display(12,False,False,"Saknas"),"Saknas")
        self.assertEqual(display(None,True,True,"Saknas"),"Saknas")
        self.assertEqual(display(float("inf"),False,False,"Börsdata R12"),"Saknas")
        self.assertNotIn("price/(-1.00)",SOURCE)
        self.assertNotIn("valuation_price/(-1.00)",SOURCE)
        self.assertIn("elif pe is None and ticker not in ('WBGR-B.ST','SLEEP.ST')",SOURCE)
        self.assertIn("r12_eps=None if valuation_result.get('r12_integrity_block') or ticker=='SLEEP.ST'",SOURCE)
        self.assertIn("valuation_result['pe_nonpositive']=annual_eps<=0",SOURCE)

    def test_annual_ebita_conflict_is_not_resurrected_by_overview_or_legacy_fallback(self):
        ns={"math":math}
        load_function("numeric",ns)
        load_function("primary_ebita_components_conflict",ns)
        reason=load_function("overview_ebita_block_reason",ns)
        self.assertIsNotNone(reason("OTHER.ST",{"annual_ebita_conflict":True}))
        self.assertIsNone(reason("OTHER.ST",{"annual_ebita_conflict":False}))
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        guard=next(n for n in ast.walk(engine) if isinstance(n,ast.If) and
                   isinstance(n.test,ast.Name) and n.test.id=="annual_ebita_conflict")
        selection=compile(ast.Module(body=[guard],type_ignores=[]),"app.py","exec")
        for ebit,earnings,amort,expected,label in (
            (100e6,140e6,20e6,100e6,"EBIT"),
            (100e6,120e6,20e6,120e6,"EBITA"),
            (100e6,None,-20e6,120e6,"EBITA (beräknad)"),
            (100e6,None,None,100e6,"EBIT"),
        ):
            scope={**ns,"ebit":ebit,"earnings":earnings,"amort":amort,
                   "earnings_label":"EBITA",
                   "annual_ebita_conflict":ns["primary_ebita_components_conflict"](ebit,earnings,amort)}
            exec(selection,scope)
            self.assertEqual(scope["earnings"],expected)
            self.assertEqual(scope["earnings_label"],label)
        self.assertIn("if annual_ebita_conflict and not r12_used:",SOURCE)
        self.assertIn("allow_report_fallback=(not out.get('annual_ebita_conflict')",SOURCE)
        self.assertIn("if annual_conflict: ea=None",SOURCE)
        self.assertIn("ea is not None and period==latest_income",SOURCE)
        self.assertIn("latest_income=matched_current_annual_period((fin,),report_ccy)",SOURCE)
        self.assertIn("for period in ([latest_income] if latest_income is not None else []):",SOURCE)
        self.assertIn("da is not None and da>=0: ed=e+da",SOURCE)

    def test_primary_ebita_components_reject_unexplained_definition_conflict(self):
        ns={"math":math}
        load_function("numeric",ns)
        conflict=load_function("primary_ebita_components_conflict",ns)
        for amort in (20e6,-20e6):
            self.assertFalse(conflict(100e6,120e6,amort))
            self.assertFalse(conflict(100e6,121e6,amort))
            self.assertTrue(conflict(100e6,140e6,amort))
            self.assertTrue(conflict(100e6,95e6,amort))
        self.assertFalse(conflict(-100e6,-80e6,20e6))
        self.assertFalse(conflict(100e6,100e6,0))
        self.assertFalse(conflict(100e6,None,20e6))
        self.assertFalse(conflict(100e6,140e6,None))
        self.assertIn("if not filing and not ebita_conflict and primary_ebita_components_conflict(",SOURCE)
        self.assertLess(SOURCE.index("if not filing and not ebita_conflict and primary_ebita_components_conflict("),
                        SOURCE.index("if rebita is None and rebit is not None and not ebita_conflict:"))

    def test_borsdata_read_retry_is_bounded_and_respects_cooldown(self):
        import requests
        import time
        from unittest.mock import patch
        ns={"math":math,"requests":requests}
        load_function("numeric",ns)
        read=load_function("request_borsdata",ns)
        def response(status,headers=None):
            return Mock(status_code=status,headers=headers or {})
        ok=response(200)
        for failures,delays in (
            ([response(503),response(502)],[1,3]),
            ([requests.Timeout(),requests.ConnectionError()],[1,3]),
            ([response(429,{"Retry-After":"2"}),response(429,{"Retry-After":"4"})],[2,4]),
            ([response(429)],[10]),
        ):
            with patch.object(requests,"get",side_effect=failures+[ok]) as get, patch.object(time,"sleep") as sleep:
                self.assertIs(read("https://example.invalid",params={"authKey":"test"},timeout=5),ok)
                self.assertEqual(get.call_count,len(failures)+1)
                self.assertEqual([c.args[0] for c in sleep.call_args_list],delays)
        for terminal in (response(401),response(403),response(404),
                         response(429,{"Retry-After":"60"}),response(429,{"Retry-After":"invalid"})):
            with patch.object(requests,"get",return_value=terminal) as get, patch.object(time,"sleep") as sleep:
                self.assertIs(read("https://example.invalid",params={},timeout=5),terminal)
                get.assert_called_once()
                sleep.assert_not_called()
        terminal=response(503)
        with patch.object(requests,"get",side_effect=[terminal,terminal,terminal]) as get, patch.object(time,"sleep") as sleep:
            self.assertIs(read("https://example.invalid",params={},timeout=5),terminal)
            self.assertEqual(get.call_count,3)
            self.assertEqual(sleep.call_count,2)
        cooldown=response(429,{"Retry-After":"15"})
        with patch.object(requests,"get",side_effect=[cooldown,cooldown]) as get, patch.object(time,"sleep") as sleep:
            self.assertIs(read("https://example.invalid",params={},timeout=5),cooldown)
            self.assertEqual(get.call_count,2)
            sleep.assert_called_once_with(15)
        with patch.object(requests,"get",side_effect=requests.Timeout()) as get, patch.object(time,"sleep"):
            with self.assertRaises(requests.Timeout):
                read("https://example.invalid",params={},timeout=5)
            self.assertEqual(get.call_count,3)


    def test_dcf_rejects_nonfinite_or_economically_invalid_assumptions(self):
        ns={"math":math}
        load_function("numeric",ns)
        calc=load_function("finite_dcf_enterprise",ns)
        self.assertAlmostEqual(calc(100,.10,0,.0),1000.0)
        expected=sum(100*1.03**t/1.10**t for t in range(1,6))+100*1.03**5*1.02/(.10-.02)/1.10**5
        self.assertAlmostEqual(calc(100,.10,.03),expected)
        for args in ((100,.02,.03),(100,.01,.03),(100,0,.03,0),
                     (100,.1,-1),(100,.1,0,-1),(0,.1,.03),(-1,.1,.03),
                     (1e308,.1,1e308),(1e308,.1,.03),(100,True,.03),
                     (100,.1,float("nan"))):
            self.assertIsNone(calc(*args),args)
        self.assertIn("return finite_dcf_enterprise(fcff,rate,growth)",SOURCE)
        self.assertIn("if dcf is not None and dcf>0:",SOURCE)

    def test_numeric_fields_reject_flags_overflow_and_invalid_supplied_nci(self):
        import numpy as np
        ns={"math":math}
        calc=load_function("numeric",ns)
        for value in (True,False,np.bool_(True),np.bool_(False),10**400,
                      float("inf"),float("nan"),None,"not reported"):
            self.assertIsNone(calc(value))
        self.assertEqual(calc("12.5"),12.5)
        self.assertEqual(calc(np.int64(12)),12)
        self.assertEqual(calc(0),0)
        market=load_function("verified_market_ev_ebita",ns)
        target=load_function("comparable_ev_ebita",ns)
        self.assertEqual(market("ABC.ST",100,1,20,10),12)
        self.assertEqual(market("ABC.ST",100,1,20,10,5),12.5)
        for invalid in (True,np.bool_(True),"unknown",float("nan"),float("inf"),10**400):
            self.assertIsNone(market("ABC.ST",100,1,20,10,invalid))
            self.assertIsNone(market("ABC.ST",100,1,invalid,10))
            self.assertIsNone(target(10,invalid,10,12,1))
        self.assertIsNone(market("ABC.ST",100,True,20,10))
        self.assertIsNone(target(10,20,True,12,1))


    def test_nibe_cash_reference_requires_unadjusted_ebit_and_matched_r12(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("nibe_r12_cash_reference",ns)
        official=load_function("official_r12_fcff",ns)
        rec={"currency":"SEK","revenues":42731,"net_Sales":42731,
             "operating_Income":4884,"cash_Flow_From_Operating_Activities":6426}
        end="2026-09-30"
        result=calc(rec,end)
        self.assertEqual(result["cash_reference"],4908e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("value",result)
        self.assertIn("Inte FCFF",result["note"])
        self.assertIsNone(official("NIBE-B.ST",rec,end))
        self.assertEqual(calc(dict(rec,revenues=43230),end)["cash_reference"],4908e6)
        self.assertIsNone(calc(dict(rec,revenues=43230,net_Sales=None),end))
        for key,value in (("currency","EUR"),("revenues",40000),
                          ("net_Sales",40000),("operating_Income",5062),
                          ("cash_Flow_From_Operating_Activities",4908)):
            self.assertIsNone(calc(dict(rec,**{key:value}),end))
        self.assertIsNone(calc(rec,"2026-06-30"))
        self.assertIsNone(calc(dict(rec,revenues=None,net_Sales=None),end))
        self.assertIn("if symbol=='NIBE-B.ST' and rfcff is None:",SOURCE)

    def test_yubico_r12_cash_reference_is_not_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yubico_r12_cash_reference",ns)
        official=load_function("official_r12_fcff",ns)
        rec={"currency":"SEK","revenues":2279.5,"net_Sales":2279.5,
             "operating_Income":279.1,"cash_Flow_From_Operating_Activities":416.3}
        end="2026-09-30"
        result=calc(rec,end)
        self.assertAlmostEqual(result["cash_reference"],339.9e6,places=3)
        self.assertNotIn("fcff",result)
        self.assertNotIn("value",result)
        self.assertIn("Inte FCFF",result["note"])
        self.assertIsNone(official("YUBICO.ST",rec,end))
        for key,value in (("currency","USD"),("revenues",1731.2),
                          ("net_Sales",2218.0),("operating_Income",272.7),
                          ("cash_Flow_From_Operating_Activities",365.7)):
            self.assertIsNone(calc(dict(rec,**{key:value}),end))
        self.assertIsNone(calc(rec,"2026-06-30"))
        self.assertIsNone(calc(dict(rec,revenues=None,net_Sales=None),end))
        self.assertIn("if symbol=='YUBICO.ST' and rfcff is None:",SOURCE)
        self.assertIn("cash_reference=(yubico_cash['cash_reference']",SOURCE)

    def test_sectra_october_r12_fcff_matches_official_fiscal_period(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        rec={"currency":"SEK","revenues":4106.882,"net_Sales":4106.882,
             "operating_Income":857.408,"cash_Flow_From_Operating_Activities":1078.570}
        result=calc("SECT-B.ST",rec,"2026-10-31")
        self.assertAlmostEqual(result["fcff"],842630952,places=3)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("ebita",result)
        self.assertAlmostEqual(calc("SECT-B.ST",dict(rec,revenues=4226.940),"2026-10-31")["fcff"],842630952)
        for key,value in (("currency","EUR"),("revenues",3541.661),
                          ("net_Sales",3541.661),("operating_Income",710.635),
                          ("cash_Flow_From_Operating_Activities",1097.318)):
            self.assertIsNone(calc("SECT-B.ST",dict(rec,**{key:value}),"2026-10-31"))
        self.assertIsNone(calc("SECT-B.ST",rec,"2026-09-30"))
        self.assertIsNone(calc("SECT-B.ST",dict(rec,revenues=None,net_Sales=None),"2026-10-31"))
        self.assertIsNone(market_ev("SECT-B.ST",10e9,1,-1e9,857.408e6))
        self.assertIn("adjusted_debt=None  # Sectra NCI, leases and nonoperating investments not reconciled.",SOURCE)

    def test_studsvik_negative_historical_r12_fcff_excludes_acquisitions(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        rec={"currency":"SEK","revenues":923.7,"net_Sales":923.7,
             "operating_Income":47.2,"cash_Flow_From_Operating_Activities":7.3}
        result=calc("SVIK.ST",rec,"2026-09-30")
        self.assertAlmostEqual(result["fcff"],-10.6232e6,places=3)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("value",result)
        self.assertNotIn("ebita",result)
        self.assertIn("Ingen separat kontant immateriell investering",result["fcff_note"])
        for key,value in (("currency","EUR"),("revenues",700.8),
                          ("net_Sales",700.8),("operating_Income",28.8),
                          ("cash_Flow_From_Operating_Activities",-46.9),
                          ("cash_Flow_From_Operating_Activities",-64.6)):
            self.assertIsNone(calc("SVIK.ST",dict(rec,**{key:value}),"2026-09-30"))
        self.assertIsNone(calc("SVIK.ST",rec,"2026-06-30"))
        self.assertIsNone(calc("SVIK.ST",dict(rec,revenues=None,net_Sales=None),"2026-09-30"))
        self.assertIsNone(market_ev("SVIK.ST",1e9,1,176.8e6,47.2e6))
        self.assertIn("adjusted_debt=None  # Studsvik acquisition, decommissioning obligations and lease bridge not reconciled.",SOURCE)

    def test_granges_negative_r12_fcff_is_not_adjusted_operating_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        rec={"currency":"SEK","revenues":34625,"net_Sales":34625,
             "operating_Income":1943,"cash_Flow_From_Operating_Activities":294}
        result=calc("GRNG.ST",rec,"2026-09-30")
        self.assertAlmostEqual(result["fcff"],-436.258e6,places=3)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("ebita",result)
        self.assertLess(result["fcff"],0)
        self.assertIn("Räntor redovisas under finansiering",result["fcff_note"])
        for key,value in (("currency","EUR"),("revenues",27403),
                          ("net_Sales",27323),("operating_Income",2008),
                          ("cash_Flow_From_Operating_Activities",-35)):
            self.assertIsNone(calc("GRNG.ST",dict(rec,**{key:value}),"2026-09-30"))
        self.assertIsNone(calc("GRNG.ST",rec,"2026-06-30"))
        self.assertIsNone(calc("GRNG.ST",dict(rec,revenues=None,net_Sales=None),"2026-09-30"))
        self.assertIsNone(market_ev("GRNG.ST",10e9,1,4987e6,1943e6))
        self.assertIn("adjusted_debt=None  # Granges NCI, leases and nonoperating investments not reconciled.",SOURCE)

    def test_garo_cash_reference_is_not_fcff_or_turnaround_target(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("garo_r12_cash_reference",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        rec={"currency":"SEK","revenues":1045.4,"net_Sales":1045.4,
             "operating_Income":-147.5,"cash_Flow_From_Operating_Activities":32.0}
        result=calc(rec,"2026-09-30")
        self.assertAlmostEqual(result["reported_fcf"],10.8e6)
        self.assertNotIn("fcff",result)
        self.assertIn("Inte FCFF",result["note"])
        for revenue in (1047.2,1048.2):
            alias=dict(rec,revenues=revenue)
            self.assertAlmostEqual(calc(alias,"2026-09-30")["reported_fcf"],10.8e6)
            self.assertIsNone(calc(dict(alias,net_Sales=None),"2026-09-30"))
            self.assertIsNone(calc(dict(alias,net_Sales=1043.5),"2026-09-30"))
            self.assertIsNone(calc(dict(alias,cash_Flow_From_Operating_Activities=57.9),"2026-09-30"))
        for key,value in (("currency","EUR"),("revenues",1043.5),
                          ("net_Sales",784.4),("operating_Income",-25.4),
                          ("cash_Flow_From_Operating_Activities",57.9)):
            self.assertIsNone(calc(dict(rec,**{key:value}),"2026-09-30"))
        self.assertIsNone(calc(rec,"2026-06-30"))
        self.assertIsNone(calc(dict(rec,revenues=None,net_Sales=None),"2026-09-30"))
        self.assertIsNone(market_ev("GARO.ST",100e6,1,271.1e6,50e6))
        self.assertIn("adjusted_debt=None  # Entity wind-down and normalized cash-flow basis unresolved.",SOURCE)
        self.assertIn("garo_cash=garo_r12_cash_reference(rec,rdate)",SOURCE)
        self.assertIn("Historical annual profits do not represent the post-Entity turnaround.",SOURCE)

    def test_nelly_r12_only_intangible_amortisation_and_unreconciled_debt(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        rec={"currency":"SEK","revenues":1273.1,"net_Sales":1273.1,
             "operating_Income":130.5}
        result=calc("NELLY.ST",rec,"2026-09-30")
        self.assertAlmostEqual(result["value"],144.3e6)
        self.assertEqual(result["verified_net_sales"],1273.1e6)
        self.assertEqual(len(result["sources"]),2)
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",1263.6),
                          ("net_Sales",902.6),("operating_Income",82.7)):
            self.assertIsNone(calc("NELLY.ST",dict(rec,**{key:value}),"2026-09-30"))
        self.assertIsNone(calc("NELLY.ST",rec,"2026-06-30"))
        self.assertIsNone(calc("NELLY.ST",dict(rec,revenues=None,net_Sales=None),"2026-09-30"))
        self.assertIsNone(market_ev("NELLY.ST",1000e6,1,100e6,144.3e6))
        self.assertIn("adjusted_debt=None  # Tax payment deferrals and lease reinvestment not reconciled.",SOURCE)


    def test_primary_fcff_validates_cash_flow_components_without_inventing_values(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        calc=load_function("primary_model_tax_fcff",ns)
        self.assertAlmostEqual(calc(100,30,-20,-10),79.4)
        self.assertAlmostEqual(calc(100,30,20,-10),79.4)
        self.assertEqual(calc(0,0,0,0),0)
        self.assertAlmostEqual(calc(100,30,20,10),99.4)
        self.assertAlmostEqual(calc(10,0,20,0),-12.06)
        for args in ((100,-30,20,10),(100,None,20,10),(100,30,None,10),
                     (100,30,20,None),(None,30,20,10),(100,True,20,10),
                     (100,float("inf"),20,10),(100,30,20,float("nan"))):
            self.assertIsNone(calc(*args),args)
        self.assertIn("fcff=primary_model_tax_fcff(ebit,da,cap,wc)",SOURCE)
        self.assertIn("rfcff=primary_model_tax_fcff(rebit,rda,rcapex,rwc)",SOURCE)
        self.assertIn("primary_model_tax_fcff(rebit,ramount('depreciation_And_Amortization')",SOURCE)


    def test_avanza_retries_transient_reads_without_relaxing_identity(self):
        import requests
        import time
        import urllib.parse
        from tempfile import TemporaryDirectory
        from unittest.mock import patch
        isin="SE0011337708"
        with TemporaryDirectory() as tmp:
            session=Mock()
            manager=Mock()
            manager.__enter__=Mock(return_value=session)
            manager.__exit__=Mock(return_value=False)
            ns={"re":re,"math":math,"pd":pd,"requests":requests,"urllib":urllib,
                "__file__":str(Path(tmp)/"app.py"),"borsapi_key":lambda:"test",
                "borsapi_instrument":lambda *_:({"isin":isin,"stockPriceCurrency":"SEK"},"")}
            load_function("numeric",ns)
            calc=load_function("avanza_market_snapshot",ns)
            def response(status,body=None,headers=None):
                r=Mock(status_code=status,headers=headers or {})
                r.json.return_value=body or {}
                if status>=400:
                    r.raise_for_status.side_effect=requests.exceptions.HTTPError(response=r)
                return r
            discovery=response(200,{"hits":[{"type":"STOCK","id":"123"}]})
            payload={"orderbookId":"123","isin":isin,
                     "listing":{"tickerSymbol":"ABC B","currency":"SEK","marketPlaceCode":"XSTO"},
                     "quote":{"last":100,"updated":int((time.time()-30)*1000)}}
            with patch.object(requests,"Session",return_value=manager),patch.object(time,"sleep") as sleep:
                session.post.side_effect=[response(503),discovery]
                session.get.side_effect=[requests.exceptions.Timeout(),response(200,payload)]
                result,error=calc("ABC-B.ST")
                self.assertEqual(error,"")
                self.assertTrue(result["verified"])
                self.assertEqual(result["id"],"123")
                self.assertEqual(result["price"],100)
                self.assertEqual(session.post.call_count,2)
                self.assertEqual(session.get.call_count,2)
                self.assertEqual(sleep.call_count,2)
                for status,headers in ((401,{}),(403,{}),(429,{}),(429,{"Retry-After":"60"})):
                    session.post.reset_mock(side_effect=True)
                    session.get.reset_mock(side_effect=True)
                    sleep.reset_mock()
                    session.post.return_value=response(status,headers=headers)
                    result,error=calc("ABC-B.ST")
                    self.assertEqual(result,{})
                    self.assertEqual(error,"Avanza: HTTP "+str(status))
                    self.assertEqual(session.post.call_count,1)
                    session.get.assert_not_called()
                    sleep.assert_not_called()
                session.post.return_value=discovery
                session.get.return_value=response(200,{**payload,"listing":{**payload["listing"],"tickerSymbol":"ABC A"}})
                result,error=calc("ABC-B.ST")
                self.assertEqual(result,{})
                self.assertIn("fyrfältsmatch",error)
                self.assertEqual(session.get.call_count,1)
                sleep.assert_not_called()
                # A verified identity with an incomplete quote is retried once.
                for incomplete in ({}, {"last":100}, {"updated":payload["quote"]["updated"]}):
                    session.get.reset_mock(side_effect=True)
                    sleep.reset_mock()
                    session.get.side_effect=[response(200,{**payload,"quote":incomplete}),response(200,payload)]
                    result,error=calc("ABC-B.ST")
                    self.assertEqual(error,"")
                    self.assertEqual(result["price"],100)
                    self.assertEqual(session.get.call_count,2)
                    sleep.assert_called_once_with(1)
                for bad in ({**payload,"listing":{**payload["listing"],"tickerSymbol":"ABC A"}},
                            {**payload,"quote":{"last":100}},
                            {**payload,"quote":{"last":100,"updated":1}}):
                    session.get.reset_mock(side_effect=True)
                    session.get.side_effect=[response(200,{**payload,"quote":{}}),response(200,bad)]
                    result,error=calc("ABC-B.ST")
                    self.assertEqual(error,"")
                    self.assertTrue(result["verified"])
                    self.assertIsNone(result["price"])
                    self.assertEqual(session.get.call_count,2)

    def test_normalised_profit_reserve_requires_consecutive_current_annual_common_profit(self):
        ns={"pd":pd,"math":math,"re":re}
        load_function("numeric",ns)
        calc=load_function("matched_annual_common_profit",ns)
        p,q,r=pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31"),pd.Timestamp("2023-12-31")
        label="Net Income Common Stockholders"
        alternate="Net Income Applicable To Common Shares"
        frame=pd.DataFrame({p:[120.0],q:[90.0],r:[60.0]},index=[label])
        result=calc(frame,"2026-12-02")
        self.assertEqual(result["profit"],90.0)
        self.assertEqual(result["period"],"2025-12-31")
        self.assertEqual(result["years"],3)
        self.assertEqual(calc(frame.drop(columns=[r]),"2026-12-02")["profit"],105.0)
        self.assertEqual(calc(frame[[r,p,q]],"2026-12-02"),result)
        self.assertIsNone(calc(frame.drop(columns=[q]),"2026-12-02"))
        self.assertIsNone(calc(frame,"2027-12-02"))
        self.assertIsNone(calc(frame,"2025-12-01"))
        for bad in (None,0.0,-20.0):
            changed=frame.copy()
            changed.loc[label,p]=bad
            self.assertIsNone(calc(changed,"2026-12-02"))
        changed=frame.copy()
        changed.loc[label,r]=-1
        self.assertIsNone(calc(changed,"2026-12-02"))
        mixed=pd.DataFrame({p:[120.0,None],q:[None,90.0]},index=[label,alternate])
        self.assertIsNone(calc(mixed,"2026-12-02"))
        self.assertIsNone(calc(pd.concat([frame,frame[[p]]],axis=1),"2026-12-02"))
        self.assertIsNone(calc(frame.rename(columns={p:"invalid-date"}),"2026-12-02"))
        both=pd.concat([frame,frame.rename(index={label:alternate})])
        self.assertEqual(calc(both,"2026-12-02"),result)
        for period in (p,q,r):
            conflicting=both.copy()
            conflicting.loc[alternate,period]+=30.
            self.assertIsNone(calc(conflicting,"2026-12-02"))
        hidden_loss=both.copy()
        hidden_loss.loc[label,p]=None
        hidden_loss.loc[alternate,q]=-1.
        self.assertIsNone(calc(hidden_loss,"2026-12-02"))
        self.assertIn("profit_basis=matched_annual_common_profit(fin)",SOURCE)


    def test_reported_ev_ebit_reserve_uses_verified_ev_bridge(self):
        ns={"math":math,"pd":pd,"re":re}
        for name in ("numeric","bd_field","verified_market_ev_ebita","overview_verified_market_ev_ebita"):
            load_function(name,ns)
        ns["fx_rate"]=lambda src,dst: 2 if (src,dst)==("EUR","SEK") else 1
        metrics=load_function("reported_operating_metrics",ns)
        record={"currency":"EUR","operating_Income":100,"net_Debt":30,"free_Cash_Flow":50}
        for symbol,info in (("AAK.ST",{}),("AAK.ST",{"_cap_verified":True}),("BETS-B.ST",{"_cap_verified":True,"_capital_structure_verified":True}),("OEM-B.ST",{"_cap_verified":True,"_capital_structure_verified":True})):
            result=metrics(record,"EUR","SEK",400e6,info,symbol)
            self.assertIsNone(result["ev_ebit"])
            self.assertEqual(result["ebit"],100e6)
            self.assertEqual(result["free_cash_flow"],50e6)
        info={"_cap_verified":True,"_capital_structure_verified":True}
        for status in (None,"unavailable","not-assessed","unknown",True):
            self.assertIsNone(metrics(record,"EUR","SEK",400e6,dict(info,_operating_ev_bridge_status=status),"AAK.ST")["ev_ebit"])
        self.assertIsNone(metrics(record,"EUR","SEK",400e6,info,"AAK.ST")["ev_ebit"])
        info["_operating_ev_bridge_status"]="available"
        self.assertAlmostEqual(metrics(record,"EUR","SEK",400e6,info,"AAK.ST")["ev_ebit"],2.3)
        self.assertEqual(metrics(record,"SEK","SEK",400e6,info,"AAK.ST"),{})

    def test_property_leverage_never_mixes_balance_periods(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("_annual_balance_value",ns)
        ratio=load_function("matched_balance_ratio",ns)
        latest,older=pd.Timestamp("2026-09-30"),pd.Timestamp("2025-12-31")
        frame=pd.DataFrame({latest:[30.0,float("nan")],older:[20.0,100.0]},index=["Net Debt","Investment Properties"])
        self.assertIsNone(ratio(frame,["Net Debt"],["Investment Properties"]))
        frame.loc["Investment Properties",latest]=120.0
        self.assertAlmostEqual(ratio(frame,["Net Debt"],["Investment Properties"]),25.0)
        frame.loc["Net Debt",latest]=float("nan")
        self.assertIsNone(ratio(frame,["Net Debt"],["Investment Properties"]))


    def test_quarter_frames_match_currency_date_and_fiscal_period(self):
        ns={"pd":pd,"math":math,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        frames=load_function("verified_quarter_frames",ns)
        q={"period":3,"currency":"SEK","report_End_Date":"2026-09-30","revenues":100,"earnings_Per_Share":2,"net_Debt":30,"total_Debt":50,"total_Equity":40}
        old=dict(q,period=2,report_End_Date="2026-06-30",revenues=80)
        future=dict(q,period=4,report_End_Date="2026-12-31",revenues=999)
        annual=dict(q,period=5,revenues=999)
        for records in ([q,old,q,future,annual],[old,annual,q,future,q]):
            result=frames(records,"SEK","2026-11-30")
            income=result["quarterly_income"]
            self.assertEqual(income.loc["Total Revenue"].tolist(),[100e6,80e6])
            self.assertEqual(income.loc["Basic EPS"].tolist(),[2,2])
            self.assertEqual(income.attrs["fiscal_periods"][pd.Timestamp("2026-09-30")],3)
            self.assertEqual(result["quarterly_balance"].iloc[:,0]["Total Debt"],50e6)
            self.assertEqual(result["quarterly_balance"].iloc[:,0]["Total Equity Gross Minority Interest"],40e6)
            self.assertNotIn("Stockholders Equity",result["quarterly_balance"].index)
        for conflict in (dict(q,revenues=101),dict(q,period=2),dict(q,currency="EUR"),dict(q,reportEndDate="2026-10-01")):
            result=frames([old,q,conflict],"SEK","2026-11-30")
            self.assertTrue(result["quarterly_income"].empty)
        result=frames([old,dict(old,revenues=81),q],"SEK","2026-11-30")
        self.assertEqual(result["quarterly_income"].loc["Total Revenue"].tolist(),[100e6])
        self.assertTrue(frames([q],None,"2026-11-30")["quarterly_income"].empty)
        self.assertTrue(frames([q],"EUR","2026-11-30")["quarterly_income"].empty)


    def test_primary_daily_prices_reject_conflicts_and_future_rows(self):
        import datetime as dt
        ns={"pd":pd,"math":math,"dt":dt}
        load_function("numeric",ns)
        history=load_function("borsapi_history",ns)
        ns["borsapi_instrument"]=lambda *_: ({"instrument_id":"123"},"")
        today=pd.Timestamp.now(tz="UTC").normalize()
        day=lambda delta: (today+pd.Timedelta(days=delta)).isoformat()
        def run(rows):
            response=Mock(ok=True)
            response.json.return_value={"stockPricesList":rows}
            ns["request_borsdata"]=lambda *args,**kwargs: response
            return history("TEST.ST","test")
        valid={"d":day(-1),"c":105.0,"v":100}
        older={"d":day(-2),"c":100.0,"v":90}
        future={"d":day(2),"c":999.0,"v":100}
        for rows in ([older,valid,valid,future],[future,valid,older,valid]):
            frame,error=run(rows)
            self.assertFalse(error)
            self.assertEqual(frame["Close"].tolist(),[100.0,105.0])
        for bad in (106.0,None,True,float("inf"),-1):
            frame,error=run([older,valid,dict(valid,c=bad)])
            self.assertTrue(frame.empty)
            self.assertIn("motstridig eller ogiltig",error)
        frame,error=run([older,dict(older,c=101.0),valid])
        self.assertFalse(error)
        self.assertEqual(frame["Close"].tolist(),[105.0])
        frame,error=run([future])
        self.assertTrue(frame.empty)
        self.assertTrue(error)


    def test_capitalization_never_uses_older_share_count_when_latest_missing(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        load_function("numeric",ns)
        load_function("val",ns)
        load_function("bd_field",ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        today=pd.Timestamp.now().normalize()
        latest={"report_End_Date":str((today-pd.Timedelta(days=30)).date()),"number_Of_Shares":None}
        prior={"report_End_Date":str((today-pd.Timedelta(days=120)).date()),"number_Of_Shares":10}
        info={"currentPrice":50,"currency":"SEK","sharesOutstanding":10000000}
        ns["borsapi_r12_response"]=lambda *_: ([latest,prior],"")
        result=calc("TEST.ST",info,{},pd.DataFrame(),pd.DataFrame())
        self.assertIsNone(result["shares"])
        self.assertFalse(result["verified"])
        ns["borsapi_r12_response"]=lambda *_: ([dict(latest,number_Of_Shares=12),prior],"")
        result=calc("TEST.ST",info,{},pd.DataFrame(),pd.DataFrame())
        self.assertEqual(result["shares"],12e6)
        self.assertEqual(result["market_cap"],600e6)
        self.assertTrue(result["verified"])
        ns["borsapi_r12_response"]=lambda *_: ([],"Inga verifierbara historiska R12-perioder.")
        result=calc("AAK.ST",info,{},pd.DataFrame(),pd.DataFrame())
        self.assertIsNone(result["shares"])
        self.assertFalse(result["verified"])

    def test_lundbergs_q3_uses_total_ordinary_shares_and_checks_basis(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":None,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":580,"currency":"SEK"}
        def run():
            return calc("LUND-B.ST",info,{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        for n in (None,248,152):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],248e6)
            self.assertEqual(result["market_cap"],580*248e6)
            self.assertEqual(result["preferred_cap"],0)
            self.assertTrue(any("proxy" in w for w in result["warnings"]))
        record["number_Of_Shares"]=240
        self.assertFalse(run()["verified"])
        self.assertIsNone(run()["shares"])
        record["number_Of_Shares"]=248
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])
        info["currency"]="SEK"
        ns["borsapi_instruments"]=lambda *_: ([],"HTTP 429")
        self.assertFalse(run()["verified"])

    def test_hms_latour_closing_share_counts(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        for symbol,expected,counts in (
            ("HMS.ST",50194016,(None,50.318868,50.194016,50.190,50.139)),
            ("LATO-B.ST",639318250,(None,639.84,639.318250,592.253640,591.731890,640.451250)),
        ):
            with self.subTest(symbol=symbol):
                record={"report_End_Date":"2026-09-30","number_Of_Shares":None,"currency":"SEK"}
                info={"currentPrice":200,"currency":"SEK"}
                ns["borsapi_r12_response"]=lambda *_: ([record],"")
                def run():
                    return calc(symbol,info,{},pd.DataFrame(),pd.DataFrame())
                if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
                    self.assertFalse(run()["verified"])
                    continue
                for n in counts:
                    record["number_Of_Shares"]=n
                    result=run()
                    self.assertTrue(result["verified"])
                    self.assertEqual(result["shares"],expected)
                    self.assertEqual(result["market_cap"],200*expected)
                    self.assertEqual(result["preferred_cap"],0)
                    if symbol=="LATO-B.ST":
                        self.assertTrue(any("proxy" in w for w in result["warnings"]))
                record["number_Of_Shares"]=1
                self.assertFalse(run()["verified"])
                self.assertIsNone(run()["shares"])
                record["number_Of_Shares"]=counts[1]
                for field,invalid in (("currency","EUR"),("report_End_Date","2026-06-30")):
                    old=record[field]
                    record[field]=invalid
                    self.assertFalse(run()["verified"])
                    record[field]=old
                info["currency"]="EUR"
                self.assertFalse(run()["verified"])
                info["currency"]="SEK"
                ns["borsapi_r12_response"]=lambda *_: ([record],"Inga verifierbara historiska R12-perioder.")
                self.assertFalse(run()["verified"])

    def test_hms_independent_exchange_count_requires_live_identity_and_r12_anchors(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":50.4,"currency":"SEK",
                "net_Sales":3937,"revenues":3956,"operating_Income":964,
                "cash_Flow_From_Operating_Activities":1148}
        live={"verified":True,"quote_status":"fresh","isin":"SE0009997018",
              "ticker":"HMS","market":"XSTO","currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        ns["avanza_market_snapshot"]=lambda *_: (live,"")
        def run():
            return calc("HMS.ST",{"currentPrice":200,"currency":"SEK"},{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        result=run()
        self.assertTrue(result["verified"])
        self.assertEqual(result["shares"],50194016)
        self.assertIn("Nasdaq",result["source"])
        self.assertTrue(any("avviker och används inte" in w for w in result["warnings"]))
        for key,bad in (("verified",False),("quote_status","stale_timestamp"),("isin","SE0000000000"),
                        ("ticker","HMS B"),("market","FNSE"),("currency","EUR")):
            old=live[key]
            live[key]=bad
            self.assertFalse(run()["verified"])
            live[key]=old
        for key,bad in (("number_Of_Shares",1),("revenues",4000),("net_Sales",3800),
                        ("operating_Income",900),("cash_Flow_From_Operating_Activities",None),
                        ("report_End_Date","2026-06-30"),("currency","EUR")):
            old=record[key]
            record[key]=bad
            self.assertFalse(run()["verified"])
            record[key]=old

    def test_bure_capitalization_excludes_treasury_c_shares(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":74.646317,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":308,"currency":"SEK"}
        def run():
            return calc("BURE.ST",info,{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        for n in (74.195294,74.20,74.646317,74.65,74.501755,None):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],74195294)
            self.assertEqual(result["market_cap"],308*74195294)
            self.assertEqual(result["preferred_cap"],0)
        record["number_Of_Shares"]=75
        self.assertFalse(run()["verified"])
        self.assertIsNone(run()["shares"])
        record["number_Of_Shares"]=74.646317
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])

    def test_mips_capitalization_uses_november_warrant_notice(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":26.497986,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":458,"currency":"SEK"}
        def run():
            return calc("MIPS.ST",info,{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-11-30")).days<=31:
            self.assertFalse(run()["verified"])
            return
        for n in (26.497986,26.498,26.52383,26.50,26.52,None):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],26523830)
            self.assertEqual(result["market_cap"],458*26523830)
        # Published EPS averages and derived R12 averages may explain a
        # discrepancy, but the current share denominator must remain exact.
        for n in (26.49,26.492,26.494,
                  (26.491*365-26.491*273+26.492*273)/365,
                  (26.497*365-26.503*273+26.492*273)/365):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],26523830)
            self.assertEqual(result["market_cap"],458*26523830)
        for n in (26.48,26.501,26.51,26.6):
            record["number_Of_Shares"]=n
            self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=26.497986
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])
        self.assertIsNone(run()["shares"])

    def test_sleep_cycle_post_acquisition_capital_and_valuation_guard(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        market_multiple=load_function("verified_market_ev_ebita",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":20.277563,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":25,"currency":"SEK"}
        def run():
            return calc("SLEEP.ST",info,{},pd.DataFrame(),pd.DataFrame())
        self.assertIsNone(market_multiple("SLEEP.ST",112319775*25,1,100e6,50e6))
        self.assertIn("Sleep Cycle: omvänt förvärv av Audiowell; konsoliderat pro forma-resultat",SOURCE)
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-11-30")).days<=31:
            self.assertFalse(run()["verified"])
            return
        for n in (20.277563,112.319775,None):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],112319775)
            self.assertEqual(result["market_cap"],25*112319775)
        record["number_Of_Shares"]=60
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=20.277563
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-12-01"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])

    def test_elanders_q3_uses_total_outstanding_shares_and_checks_basis(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":None,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":50,"currency":"SEK"}
        def run():
            return calc("ELAN-B.ST",info,{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        for n in (None,35.357751,35.358,33.542938):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],35357751)
            self.assertEqual(result["market_cap"],50*35357751)
            self.assertTrue(any("proxy" in w for w in result["warnings"]))
        record["number_Of_Shares"]=30
        self.assertFalse(run()["verified"])
        self.assertIsNone(run()["shares"])
        record["number_Of_Shares"]=35.358
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])
        info["currency"]="SEK"
        ns["borsapi_instruments"]=lambda *_: ([],"HTTP 429")
        self.assertFalse(run()["verified"])

    def test_bactiguard_q3_excludes_treasury_c_and_rejects_mismatched_counts(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        record={"report_End_Date":"2026-09-30","number_Of_Shares":None,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        info={"currentPrice":15.7,"currency":"SEK"}
        def run():
            return calc("BACTI-B.ST",info,{},pd.DataFrame(),pd.DataFrame())
        if not 0<=(pd.Timestamp.now().normalize()-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        for n in (None,35.043885,35.758885,31.043885):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],35043885)
            self.assertAlmostEqual(result["market_cap"],35043885*15.7,delta=0.01)
            self.assertEqual(result["preferred_cap"],0)
            self.assertTrue(any("LTIP" in w for w in result["warnings"]))
        record["number_Of_Shares"]=50
        self.assertFalse(run()["verified"])
        self.assertIsNone(run()["shares"])
        record["number_Of_Shares"]=35.043885
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        info["currency"]="EUR"
        self.assertFalse(run()["verified"])
        info["currency"]="SEK"
        ns["borsapi_instruments"]=lambda *_: ([],"HTTP 429")
        self.assertFalse(run()["verified"])

    def test_np3_capitalization_separates_preference_shares(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        ns["borsapi_instruments"]=lambda *_: ([],"")
        ns["borsapi_instrument"]=lambda *_: ({"isin":"SE0010820514","stockPriceCurrency":"SEK"},"")
        today=pd.Timestamp.now().normalize()
        record={"report_End_Date":"2026-09-30","number_Of_Shares":131.634607,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        common=pd.DataFrame({"Close":[250.]},index=[today])
        preferred=pd.DataFrame({"Close":[30.]},index=[today])
        ns["borsapi_history"]=lambda *_: (preferred,"")
        info={"currentPrice":250,"currency":"SEK"}
        def run():
            return calc("NP3.ST",info,{},pd.DataFrame(),common)
        if not 0<=(today-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        result=run()
        self.assertTrue(result["verified"])
        self.assertEqual(result["shares"],61634607)
        self.assertEqual(result["preferred_cap"],2100000000)
        self.assertEqual(result["market_cap"],61634607*250+2100000000)
        record["number_Of_Shares"]=61.634607
        self.assertTrue(run()["verified"])
        record["number_Of_Shares"]=100
        failed=run()
        self.assertFalse(failed["verified"])
        self.assertIn("NP3 kontroll: provider count reconciled",failed["warnings"])
        record["number_Of_Shares"]=None
        failed=run()
        self.assertFalse(failed["verified"])
        self.assertIn("NP3 kontroll: provider count present",failed["warnings"])
        record["number_Of_Shares"]=131.634607
        ns["borsapi_history"]=lambda *_: (preferred.set_axis([today-pd.Timedelta(days=1)]),"")
        self.assertFalse(run()["verified"])
        ns["borsapi_history"]=lambda *_: (preferred.set_axis([today+pd.Timedelta(days=1)]),"")
        self.assertFalse(run()["verified"])
        ns["borsapi_history"]=lambda *_: (preferred,"")
        ns["borsapi_instrument"]=lambda *_: ({"isin":"SE0010820514","stockPriceCurrency":"EUR"},"")
        self.assertFalse(run()["verified"])
        ns["borsapi_instrument"]=lambda *_: ({"isin":"SE0010820514","stockPriceCurrency":"SEK"},"")
        ns["borsapi_instruments"]=lambda *_: ([],"HTTP 429")
        self.assertFalse(run()["verified"])

    def test_atlas_copco_separate_class_counts_and_verified_quotes(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        record={"report_End_Date":"2026-09-30","number_Of_Shares":4880.446125,
                "currency":"SEK","revenues":176216,"operating_Income":35930}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        today=pd.Timestamp.now().normalize()
        isins={"ATCO-A.ST":"SE0017486889","ATCO-B.ST":"SE0017486897"}
        identities={k:{"isin":v,"stockPriceCurrency":"SEK"} for k,v in isins.items()}
        ns["borsapi_instrument"]=lambda sym,*_: (identities[sym],"")
        frames={k:pd.DataFrame({"Close":[p]},index=[today]) for k,p in zip(isins,(180.,160.))}
        ns["borsapi_history"]=lambda sym,*_: (frames[sym],"")
        quotes={k:{"verified":True,"isin":v,"ticker":k[:-3].replace("-"," "),
                   "market":"XSTO","currency":"SEK","quote_status":"fresh","price":frames[k].Close.iloc[-1]}
                for k,v in isins.items()}
        ns["avanza_market_snapshot"]=lambda sym: (quotes[sym],"")
        def run(sym="ATCO-B.ST"):
            return calc(sym,{"currentPrice":float(frames[sym].Close.iloc[-1]),"currency":"SEK"},
                        {},pd.DataFrame(),frames[sym])
        if not 0<=(today-pd.Timestamp("2026-09-30")).days<=120:
            self.assertFalse(run()["verified"])
            return
        expected=(3357576384-38006291)*180+1560876032*160
        for n in (4880.446125,4918.452416,1560.876032,4877.5,(4877.5*273+4869.7*92)/365,None):
            record["number_Of_Shares"]=n
            result=run()
            self.assertTrue(result["verified"])
            self.assertEqual(result["shares"],4880446125)
            self.assertEqual(result["common_cap"],expected)
            self.assertEqual(result["preferred_cap"],0)
        record["number_Of_Shares"]=3357.576384
        self.assertTrue(run("ATCO-A.ST")["verified"])
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=100
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=None
        record["operating_Income"]=36000
        self.assertFalse(run()["verified"])
        record["operating_Income"]=35930
        record["currency"]="EUR"
        self.assertFalse(run()["verified"])
        record["currency"]="SEK"
        record["report_End_Date"]="2026-06-30"
        self.assertFalse(run()["verified"])
        record["report_End_Date"]="2026-09-30"
        quotes["ATCO-A.ST"]["isin"]=isins["ATCO-B.ST"]
        self.assertFalse(run()["verified"])
        quotes["ATCO-A.ST"]["isin"]=isins["ATCO-A.ST"]
        quotes["ATCO-A.ST"]["price"]=200
        self.assertFalse(run()["verified"])
        quotes["ATCO-A.ST"]["price"]=180
        frames["ATCO-A.ST"]=frames["ATCO-A.ST"].set_axis([today-pd.Timedelta(days=1)])
        self.assertFalse(run()["verified"])

    def test_sagax_class_counts_and_synchronous_prices(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        record={"report_End_Date":"2026-09-30","number_Of_Shares":494.708926,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        today=pd.Timestamp.now().normalize()
        isins={"SAGA-A.ST":"SE0004635878","SAGA-B.ST":"SE0005127818","SAGA-D.ST":"SE0009161052"}
        identities={k:{"isin":v,"stockPriceCurrency":"SEK"} for k,v in isins.items()}
        ns["borsapi_instrument"]=lambda sym,*_: (identities[sym],"")
        frames={k:pd.DataFrame({"Close":[p]},index=[today])
                for k,p in zip(isins,(192.,194.,33.))}
        ns["borsapi_history"]=lambda sym,*_: (frames[sym],"")
        info={"currentPrice":195.,"currency":"SEK"}
        def run():
            return calc("SAGA-B.ST",info,{},pd.DataFrame(),frames["SAGA-B.ST"])
        if not 0<=(today-pd.Timestamp("2026-11-30")).days<=31:
            self.assertFalse(run()["verified"])
            return
        result=run()
        self.assertTrue(result["verified"])
        self.assertEqual(result["shares"],338447597)
        self.assertEqual(result["common_cap"],26075263*192+312372334*194)
        self.assertEqual(result["preferred_cap"],156261329*33)
        self.assertEqual(result["market_cap"],result["common_cap"]+result["preferred_cap"])
        record["number_Of_Shares"]=496.708926
        self.assertTrue(run()["verified"])
        # The provider may report only the listed B class at the Q3 date.
        for q3_count in (314.338334,312.338334,338.447597):
            record["number_Of_Shares"]=q3_count
            self.assertTrue(run()["verified"])
            self.assertEqual(run()["shares"],338447597)
            self.assertEqual(run()["common_cap"],26075263*192+312372334*194)
        # Q3 p. 23 explicitly reports the R12 weighted averages; they
        # reconcile provider evidence, but must never become closing shares.
        for weighted in (338.4,473.5):
            record['number_Of_Shares']=weighted
            self.assertTrue(run()['verified'])
            self.assertEqual(run()['shares'],338447597)
            self.assertEqual(run()['market_cap'],26075263*192+312372334*194+156261329*33)
        record['number_Of_Shares']=473.7
        self.assertFalse(run()['verified'])
        # November B count must not reconcile a September record.
        record["number_Of_Shares"]=314.372334
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=100
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=494.708926
        identities["SAGA-D.ST"]["isin"]="SE0005127818"
        self.assertFalse(run()["verified"])
        identities["SAGA-D.ST"]["isin"]=isins["SAGA-D.ST"]
        identities["SAGA-A.ST"]["stockPriceCurrency"]="EUR"
        self.assertFalse(run()["verified"])
        identities["SAGA-A.ST"]["stockPriceCurrency"]="SEK"
        frames["SAGA-D.ST"]=frames["SAGA-D.ST"].set_axis([today-pd.Timedelta(days=1)])
        self.assertFalse(run()["verified"])
        frames["SAGA-D.ST"]=frames["SAGA-D.ST"].set_axis([today+pd.Timedelta(days=1)])
        self.assertFalse(run()["verified"])

    def test_corem_four_classes_exclude_treasury_and_require_same_close(self):
        ns={"pd":pd,"math":math,"re":re,"VOLATI_Q3_2026":{"ordinary_shares":100}}
        for name in ("numeric","val","bd_field"):
            load_function(name,ns)
        calc=load_function("verified_capitalization",ns)
        ns["borsapi_key"]=lambda: "test"
        record={"report_End_Date":"2026-09-30","number_Of_Shares":1273.568990,"currency":"SEK"}
        ns["borsapi_r12_response"]=lambda *_: ([record],"")
        today=pd.Timestamp.now().normalize()
        isins={"CORE-A.ST":"SE0010714279","CORE-B.ST":"SE0010714287",
               "CORE-D.ST":"SE0015961594","CORE-PREF.ST":"SE0010714311"}
        identities={k:{"isin":v,"stockPriceCurrency":"SEK"} for k,v in isins.items()}
        ns["borsapi_instrument"]=lambda sym,*_: (identities[sym],"")
        frames={k:pd.DataFrame({"Close":[p]},index=[today])
                for k,p in zip(isins,(3.19,2.05,211.,223.))}
        ns["borsapi_history"]=lambda sym,*_: (frames[sym],"")
        def run():
            return calc("CORE-B.ST",{"currentPrice":2.05,"currency":"SEK"},{},pd.DataFrame(),frames["CORE-B.ST"])
        if not 0<=(today-pd.Timestamp("2026-09-30")).days<=90:
            self.assertFalse(run()["verified"])
            return
        result=run()
        self.assertTrue(result["verified"])
        self.assertEqual(result["shares"],90210440+1163750254-25000007)
        self.assertAlmostEqual(result["common_cap"],90210440*3.19+(1163750254-25000007)*2.05,places=3)
        self.assertAlmostEqual(result["preferred_cap"],(7358622-43533)*211+(12249674-43762)*223,places=3)
        self.assertAlmostEqual(result["market_cap"],result["common_cap"]+result["preferred_cap"],places=3)
        record["number_Of_Shares"]=100
        self.assertIn("Corem kontroll: provider-count-reconciled",run()["warnings"])
        self.assertFalse(run()["verified"])
        record["number_Of_Shares"]=1273.568990
        identities["CORE-PREF.ST"]["isin"]=isins["CORE-D.ST"]
        self.assertFalse(run()["verified"])
        identities["CORE-PREF.ST"]["isin"]=isins["CORE-PREF.ST"]
        frames["CORE-D.ST"]=frames["CORE-D.ST"].set_axis([today-pd.Timedelta(days=1)])
        self.assertFalse(run()["verified"])

    def test_reverse_dcf_uses_verified_common_cap_and_full_debt_bridge(self):
        ns={"math":math}
        load_function("numeric",ns)
        calc=load_function("reverse_dcf_market_ev",ns)
        # 100 common shares in two classes priced at 10 and 20.
        # Common cap 1500, preferred cap 300 already in adjusted debt.
        info={"_capital_structure_verified":True,"_common_cap":1500,
              "_preferred_cap":300,"sharesOutstanding":100,"currentPrice":20,
              "marketCap":1800}
        self.assertEqual(calc(info,2,350),1100)
        self.assertEqual(calc(dict(info,currentPrice=10),2,350),1100)
        self.assertIsNone(calc(dict(info,_capital_structure_verified=False),2,350))
        self.assertIsNone(calc(dict(info,_common_cap=None),2,350))
        self.assertIsNone(calc(info,0,350))
        self.assertIsNone(calc(info,2,None))
        self.assertIsNone(calc(info,2,-800))
        self.assertIn("market_ev=reverse_dcf_market_ev(info,fx,adjusted_debt)",SOURCE)

    def test_unverified_capital_structure_does_not_expose_partial_denominator(self):
        self.assertIn("info['sharesOutstanding']=capitalization['shares'] if capital_structure_verified else None",SOURCE)
        self.assertIn("quick['shares']=info['sharesOutstanding']",SOURCE)
        self.assertIn("info['_common_cap']=capitalization.get('common_cap') if capital_structure_verified else None",SOURCE)

    def test_provider_normalized_field_aliases_are_order_independent(self):
        ns={"re":re,"math":math}
        load_function("numeric",ns)
        read=load_function("bd_field",ns)
        self.assertEqual(read({"operating_Income":10},"operatingIncome"),10)
        self.assertEqual(read({"operating_Income":10,"operatingIncome":"10"},"operatingIncome"),10)
        self.assertEqual(read({"operating_Income":0},"operatingIncome"),0)
        for value in (11,None,"invalid",True,float("nan")):
            self.assertIsNone(read({"operating_Income":10,"operatingIncome":value},"operatingIncome"))
            self.assertIsNone(read({"operatingIncome":value,"operating_Income":10},"operatingIncome"))
        self.assertIsNone(read({"ebita":True},"ebita"))
        self.assertIsNone(read({"operating_Income":10},"ebita"))

    def test_r12_primary_rejects_conflicting_latest_snapshots(self):
        ns={"pd":pd,"re":re,"math":math}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("verified_r12_periods",ns)
        latest={"report_End_Date":"2026-09-30","currency":"SEK",
                "revenues":100,"operating_Income":10,"number_Of_Shares":5}
        prior=dict(latest,report_End_Date="2026-06-30")
        as_of="2026-11-29"
        self.assertEqual(calc("TEST.ST",[prior,latest,dict(latest)],as_of),[latest,prior])
        for conflict in (dict(latest,currency="EUR"),dict(latest,revenues=101),
                         dict(latest,number_Of_Shares=6)):
            self.assertEqual(calc("TEST.ST",[prior,latest,conflict],as_of),[])
            self.assertEqual(calc("TEST.ST",[conflict,latest,prior],as_of),[])
        self.assertEqual(calc("TEST.ST",[prior,latest,dict(prior,revenues=99)],as_of),[latest])

    def test_primary_conflicting_end_date_aliases_block_current_snapshot(self):
        ns={"pd":pd,"re":re,"math":math}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("verified_r12_periods",ns)
        current={"report_End_Date":"2026-09-30","currency":"SEK","revenues":100}
        prior=dict(current,report_End_Date="2026-06-30")
        for other in ("2026-06-30","2099-09-30","invalid"):
            conflict=dict(current,reportEndDate=other)
            self.assertEqual(calc("TEST.ST",[prior,conflict],"2026-11-30"),[])
            self.assertEqual(calc("TEST.ST",[current,prior,conflict],"2026-11-30"),[])
            self.assertEqual(calc("TEST.ST",[conflict,prior,current],"2026-11-30"),[])
        identical=dict(current,reportEndDate="2026-09-30T00:00:00Z")
        self.assertEqual(calc("TEST.ST",[prior,identical],"2026-11-30"),[identical,prior])
        old=dict(prior,reportEndDate="2026-03-31")
        self.assertEqual(calc("TEST.ST",[old,current],"2026-11-30"),[current])

        annual=load_function("borsapi_annual_frames",ns)
        latest={"period":5,"currency":"SEK","report_End_Date":"2025-12-31",
                "revenues":100,"operating_Income":10,"total_Equity":40}
        previous=dict(latest,report_End_Date="2024-12-31")
        for other in ("2024-12-31","2099-12-31","invalid"):
            conflict=dict(latest,reportEndDate=other)
            ns["borsapi_reports"]=lambda *_, c=conflict: ({"periods":[previous,c]},"")
            self.assertIsNone(annual("TEST.ST","test")[0])
            ns["borsapi_reports"]=lambda *_, c=conflict: ({"periods":[latest,previous,c]},"")
            self.assertIsNone(annual("TEST.ST","test")[0])
        ns["borsapi_reports"]=lambda *_: ({"periods":[dict(latest,reportEndDate="2025-12-31T00:00:00Z"),previous]},"")
        self.assertEqual(annual("TEST.ST","test")[0][0],"SEK")

    def test_annual_primary_rejects_future_and_ambiguous_snapshots(self):
        ns={"pd":pd,"re":re,"math":math}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        annual=load_function("borsapi_annual_frames",ns)
        valid={"period":5,"currency":"SEK","report_End_Date":"2025-12-31",
               "revenues":100,"operating_Income":10,"total_Equity":40,
               "cash_Flow_From_Operating_Activities":12}
        prior=dict(valid,report_End_Date="2024-12-31",revenues=80)
        future=dict(valid,report_End_Date="2099-12-31",currency="USD",revenues=900)
        ns["borsapi_reports"]=lambda *_: ({"periods":[future,valid,prior,dict(valid)]},"")
        result,error=annual("TEST.ST","test")
        self.assertEqual(error,"")
        self.assertEqual(result[0],"SEK")
        self.assertEqual(list(result[1].columns),[pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")])
        self.assertEqual(result[1].at["Total Revenue",pd.Timestamp("2025-12-31")],100e6)
        self.assertEqual(result[2].at["Total Equity Gross Minority Interest",pd.Timestamp("2025-12-31")],40e6)
        self.assertNotIn("Stockholders Equity",result[2].index)
        self.assertNotIn("Common Stock Equity",result[2].index)
        for rows in ([valid,dict(valid,revenues=999),prior],[dict(valid,currency="USD"),valid,prior]):
            ns["borsapi_reports"]=lambda *_, rows=rows: ({"periods":rows},"")
            self.assertIsNone(annual("TEST.ST","test")[0])
        ns["borsapi_reports"]=lambda *_: ({"periods":[future]},"")
        self.assertIsNone(annual("TEST.ST","test")[0])

    def test_group_equity_never_used_as_common_equity_roe(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        calc=load_function("matched_annual_bank_roe",ns)
        dates=[pd.Timestamp("2025-12-31"),pd.Timestamp("2024-12-31")]
        income=pd.DataFrame([[30e6,20e6]],index=["Net Income Common Stockholders"],columns=dates)
        balance=pd.DataFrame([[150e6,120e6]],index=["Total Equity Gross Minority Interest"],columns=dates)
        self.assertIsNone(calc(income,balance,"2026-12-06"))
        balance.loc["Common Stock Equity"]=[100e6,80e6]
        self.assertAlmostEqual(calc(income,balance,"2026-12-06")["roe"],1/3)
        self.assertNotIn("'Stockholders Equity':'total_Equity'",SOURCE)
        self.assertNotIn("roe_overview=100*bd_profit",SOURCE)
        self.assertIn("roe_overview_period='Helår '+roe_basis['period']",SOURCE)

    def test_overview_operating_basis_preserves_partial_r12_after_pe_reserve(self):
        basis=load_function("overview_operating_basis",{})
        operating={"EBITA":123e6,"FCFF":45e6,"Nettoskuld":50e6,"Valutakurs":1.0}
        reserve={"Normaliserad stamaktievinst":12e6,"Antal aktier":5e6}
        snapshot={"inputs":reserve,"period":"2025-12-31",
                  "operating_inputs":operating,"operating_period":"2026-09-30",
                  "target":None}
        self.assertEqual(basis(snapshot),(operating,"2026-09-30"))
        self.assertEqual(basis({"inputs":reserve,"period":"2025-12-31"}),(reserve,"2025-12-31"))
        # Verified emission adjustments to the actual model remain authoritative.
        updated=dict(operating, Nettoskuld=30e6)
        self.assertEqual(basis(dict(snapshot,inputs=updated,period="2026-09-30")),
                         (updated,"2026-09-30"))
        self.assertEqual(basis({}),({},None))


    def test_primary_exact_quarter_components_no_currency_period_or_scope_mixing(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("matched_primary_quarter_components",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":400,"net_Sales":396,
                "operating_Income":40,"cash_Flow_From_Operating_Activities":48}
        dates=["2026-09-30","2026-06-30","2026-03-31","2025-12-31"]
        quarters=[{"currency":"SEK","report_End_Date":d,"period":p,"revenues":100,
                   "net_Sales":99,"operating_Income":10,"cash_Flow_From_Operating_Activities":12,
                   "ebita":12,"amortization_Of_Intangibles":2,"depreciation_And_Amortization":3,
                   "capital_Expenditure":-4,"change_In_Working_Capital":-1}
                  for d,p in zip(dates,[3,2,1,4])]
        self.assertEqual(calc(record,quarters,end),{"ebita":48,"amortization_Of_Intangibles":8,
                "depreciation_And_Amortization":12,"capital_Expenditure":-16,"change_In_Working_Capital":-4})
        self.assertNotIn("ebita",calc(dict(record,ebita=48),quarters,end))
        self.assertEqual(calc(dict(record,ebita=99),quarters,end),{})
        for key,value in (("currency","EUR"),("period",5),("period",2),("revenues",150),
                          ("net_Sales",80),("operating_Income",15),("cash_Flow_From_Operating_Activities",19),
                          ("report_End_Date","2026-08-31")):
            self.assertEqual(calc(record,[dict(quarters[0],**{key:value}),*quarters[1:]],end),{})
        self.assertEqual(calc(record,quarters[:3],end),{})
        self.assertEqual(calc(record,quarters+[quarters[0]],end),{})
        # A conflicting alias cannot be repaired by overwriting the canonical
        # value with an otherwise correctly reconciled four-quarter sum.
        for conflicting in (dict(record,ebita=48,EBITA=99),
                            dict(record,revenues=400,Revenues=999),
                            dict(record,capital_Expenditure=-16,capitalExpenditure=16)):
            self.assertEqual(calc(conflicting,quarters,end),{})
        for conflicting in (dict(quarters[0],EBITA=99),
                            dict(quarters[0],reportEndDate="2026-06-30")):
            self.assertEqual(calc(record,[conflicting,*quarters[1:]],end),{})
        self.assertEqual(calc(dict(record,ebita=48,EBITA="48"),quarters,end)["capital_Expenditure"],-16)
        # A record with a hidden in-window alias must not be ignored, regardless
        # of which date field appears first or where the row is in the response.
        for outside in ("2025-09-30","2027-03-31","invalid"):
            extra=dict(quarters[0],report_End_Date=outside,reportEndDate=end)
            reverse=dict(quarters[0],reportEndDate=outside)
            for suspect in (extra,reverse):
                self.assertEqual(calc(record,quarters+[suspect],end),{})
                self.assertEqual(calc(record,[suspect]+quarters,end),{})
        for wrong in ("2026-06-30","invalid"):
            self.assertEqual(calc(dict(record,report_End_Date=wrong),quarters,end),{})
            self.assertEqual(calc(dict(record,report_End_Date=end,reportEndDate=wrong),quarters,end),{})
        same=dict(record,report_End_Date=end,reportEndDate=end+"T00:00:00Z")
        self.assertEqual(calc(same,quarters,end)["ebita"],48)
        unrelated=dict(quarters[0],report_End_Date="2025-09-30",reportEndDate="2025-06-30")
        self.assertEqual(calc(record,quarters+[unrelated],end)["ebita"],48)

        self.assertEqual(calc(record,quarters,"2026-06-30"),{})
        incomplete=[dict(quarters[0],capital_Expenditure=None),*quarters[1:]]
        self.assertNotIn("capital_Expenditure",calc(record,incomplete,end))
        self.assertNotIn("capital_Expenditure",calc(record,[dict(quarters[0],capital_Expenditure=4),*quarters[1:]],end))
        self.assertNotIn("depreciation_And_Amortization",calc(record,[dict(quarters[0],depreciation_And_Amortization=-3),*quarters[1:]],end))


    def test_unresolved_official_ebita_conflict_is_not_replaced_by_secondary_value(self):
        # Assert the live valuation engine's conflict branch and both fallback
        # guards; the test suite extracts functions without importing Streamlit.
        self.assertIn("ebita_conflict=True\n                                rebita=None",SOURCE)
        self.assertIn("if rebita is None and rebit is not None and not ebita_conflict:",SOURCE)
        self.assertIn("if rebita is None and not ebita_conflict:\n                            if bridge.get('_ebita_conflict'):",SOURCE)
        self.assertIn("else:\n                                rebita=bridge.get('ebita')",SOURCE)
        self.assertIn("EBITA i Börsdata och avstämd bolagsrapport motsäger varandra",SOURCE)


    def test_r12_ebita_provenance_tracks_selected_value_not_unused_bridge(self):
        # Exercise the actual selection and evidence-source expressions from
        # valuation_engine, without importing Streamlit or calling providers.
        tree=ast.parse(SOURCE)
        engine=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        guard=next(n for n in ast.walk(engine) if isinstance(n,ast.If) and
                   isinstance(n.test,ast.BoolOp) and
                   ast.unparse(n.test)=="rebita is None and (not ebita_conflict)" and
                   any(isinstance(x,ast.Assign) and any(isinstance(t,ast.Name) and t.id=="yahoo_ebita_used" for t in x.targets) for x in ast.walk(n)))
        evidence=next(n for n in ast.walk(engine) if isinstance(n,ast.Dict) and
                      any(isinstance(k,ast.Constant) and k.value=="source" for k in n.keys) and
                      any(isinstance(k,ast.Constant) and k.value=="minority_book_value" for k in n.keys))
        source_expr=next(v for k,v in zip(evidence.keys,evidence.values) if isinstance(k,ast.Constant) and k.value=="source")
        selection=compile(ast.Module(body=[guard],type_ignores=[]),"<selection>","exec")
        provenance=compile(ast.Expression(body=source_expr),"<source>","eval")
        for primary,secondary,conflict,secondary_conflict,expected,used,label in (
            (120,130,False,False,120,False,"Börsdata Pro+"),
            (120,120,False,False,120,False,"Börsdata Pro+"),
            (None,130,False,False,130,True,"Yahoo Finance (avstämd R12)"),
            (None,130,True,False,None,False,"Börsdata Pro+"),
            (None,None,False,False,None,False,"Börsdata Pro+"),
            (None,130,False,True,None,False,"Börsdata Pro+"),
            (120,130,False,True,120,False,"Börsdata Pro+"),
        ):
            ns={"rebita":primary,"bridge":{"ebita":secondary,"_ebita_conflict":secondary_conflict},"ebita_conflict":conflict,
                "yahoo_ebita_used":False,"filing":None,"restated_scope":False}
            exec(selection,ns)
            self.assertEqual(ns["rebita"],expected)
            self.assertEqual(ns["yahoo_ebita_used"],used)
            self.assertEqual(ns["ebita_conflict"],conflict or (primary is None and secondary_conflict))
            if expected is not None:
                self.assertEqual(eval(provenance,ns),label)
        self.assertIn("if yahoo_fcff_used or (yahoo_ebita_used and rebita is not None):",SOURCE)


    def test_market_ev_ebita_includes_matched_minority_and_converts_equity(self):
        ns={"math":math,"pd":pd}
        load_function("numeric",ns)
        calc=load_function("verified_market_ev_ebita",ns)
        self.assertAlmostEqual(calc("OEM-B.ST",10000e6,1,-135e6,940e6,143e6),10008/940)
        self.assertIsNone(calc("OEM-B.ST",10000e6,1,-135e6,940e6))
        self.assertIsNone(calc("OEM-B.ST",10000e6,1,-135e6,940e6,-143e6))
        self.assertAlmostEqual(calc("OTHER.ST",10000e6,10,100e6,200e6),5.5)
        for bad in (None,0,-1,float("nan"),float("inf")):
            self.assertIsNone(calc("OTHER.ST",10000e6,bad,100e6,200e6))
        self.assertIsNone(calc("OTHER.ST",None,10,100e6,200e6))
        self.assertIsNone(calc("OTHER.ST",10000e6,10,None,200e6))
        self.assertIsNone(calc("OTHER.ST",10000e6,10,100e6,0))


    def test_ev_multiples_reject_nonpositive_ev_and_nonfinite_results(self):
        ns={"math":math,"pd":pd}
        load_function("numeric",ns)
        market=load_function("verified_market_ev_ebita",ns)
        target=load_function("comparable_ev_ebita",ns)
        self.assertAlmostEqual(market("OTHER.ST",100,1,-50,10),5)
        for debt in (-100,-101):
            self.assertIsNone(market("OTHER.ST",100,1,debt,10))
        self.assertIsNone(market("OTHER.ST",1e308,1e-308,0,1))
        self.assertIsNone(market("OTHER.ST",1e308,1,0,1e-308))
        self.assertIsNone(target(1e308,0,1,12,1))
        self.assertIsNone(target(1e308,0,1e-308,1,1))
        self.assertAlmostEqual(target(100,-50,10,12,1),125)


    def test_sinch_ebita_excludes_adjustments_and_requires_matching_report(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        period="2026-09-30"
        record={"currency":"SEK","net_Sales":27199,"revenues":27554,
                "operating_Income":1133}
        result=calc("SINCH.ST",record,period)
        self.assertEqual(result["value"],2780e6)
        self.assertNotEqual(result["value"],2987e6)
        self.assertNotIn("fcff",result)
        self.assertIn("Operational EBITA",result["ebita_note"])
        for revenue in (27199,27554,28026):
            self.assertEqual(calc("SINCH.ST",{**record,"revenues":revenue},period)["value"],2780e6)
        for key,value in (("currency","EUR"),("net_Sales",27000),
                          ("revenues",29000),("operating_Income",2987),
                          ("operating_Income",None)):
            self.assertIsNone(calc("SINCH.ST",{**record,key:value},period))
        self.assertIsNone(calc("SINCH.ST",{"currency":"SEK","operating_Income":1133},period))
        self.assertIsNone(calc("SINCH.ST",record,"2026-06-30"))


    def test_bank_pb_roe_requires_consecutive_matched_annual_balance_dates(self):
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        calc=load_function("matched_annual_bank_roe",ns)
        p,q,r=map(pd.Timestamp,("2025-12-31","2024-12-31","2023-12-31"))
        income=pd.DataFrame({p:[15.],q:[12.],r:[10.]},index=["Net Income Common Stockholders"])
        balance=pd.DataFrame({p:[110.],q:[90.],r:[80.]},index=["Common Stock Equity"])
        actual=calc(income,balance,"2026-11-28")
        self.assertEqual(actual,{"period":"2025-12-31","equity":110.,"roe":0.15,"equity_label":"Common Stock Equity"})
        self.assertIsNone(calc(income,balance.drop(columns=q),"2026-11-28"))
        self.assertIsNone(calc(income,balance,"2025-12-30"))
        self.assertIsNone(calc(income,balance.drop(columns=[q,r]),"2026-11-28"))
        mixed=pd.DataFrame({p:[110.,None],q:[None,90.]},index=["Common Stock Equity","Stockholders Equity"])
        self.assertIsNone(calc(income,mixed,"2026-11-28"))
        self.assertIsNone(calc(income,balance.rename(index={"Common Stock Equity":"Total Assets"}),"2026-11-28"))
        total=calc(income,balance.rename(index={"Common Stock Equity":"Stockholders Equity"}),"2026-11-28")
        self.assertIsNone(total)
        no_common=pd.concat([balance*float("nan"),balance.rename(index={"Common Stock Equity":"Stockholders Equity"})])
        self.assertIsNone(calc(income,no_common,"2026-11-28"))
        self.assertIsNone(calc(income.rename(index={"Net Income Common Stockholders":"Operating Income"}),balance,"2026-11-28"))
        # Opening balance is required, not the opening year's income statement.
        self.assertEqual(calc(income[[p]],balance,"2026-11-28"),actual)
        self.assertIsNone(calc(income,balance,"2027-04-02"))
        self.assertIsNone(calc(income.drop(columns=p),balance,"2026-11-28"))
        self.assertIsNone(calc(income,balance.drop(columns=p),"2026-11-28"))
        self.assertIsNone(calc(income,pd.concat([balance,balance[[p]]],axis=1),"2026-11-28"))
        duplicate_date=balance.rename(columns={q:"2025-12-31"})
        self.assertIsNone(calc(income,duplicate_date,"2026-11-28"))
        self.assertIsNone(calc(income,balance.rename(columns={p:2025}),"2026-11-28"))
        self.assertIsNone(calc(income,pd.concat([balance,balance]),"2026-11-28"))
        both_profit=pd.concat([income,income.rename(index={"Net Income Common Stockholders":"Net Income Applicable To Common Shares"})])
        self.assertEqual(calc(both_profit,balance,"2026-11-28"),actual)
        both_profit.loc["Net Income Applicable To Common Shares",p]=30.
        self.assertIsNone(calc(both_profit,balance,"2026-11-28"))
        both_equity=pd.concat([balance,balance.rename(index={"Common Stock Equity":"Stockholders Equity"})])
        for bad in (None,0.,-50.):
            incomplete=both_equity.copy()
            incomplete.loc["Common Stock Equity",q]=bad
            self.assertIsNone(calc(income,incomplete,"2026-11-28"))


    def test_dometic_reported_ebita_and_cash_flow_exclude_double_interest_and_impairment_addback(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        period="2026-09-30"
        record={"currency":"SEK","net_Sales":20382,"revenues":20382,
                "operating_Income":-2874,"cash_Flow_From_Operating_Activities":1945,
                "net_Debt":9428}
        result=calc("DOM.ST",record,period)
        self.assertEqual(result["value"],1859e6)
        self.assertEqual(result["net_debt"],11574e6)
        self.assertAlmostEqual(result["fcff"],(1602-739*0.206)*1e6)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertIn("4 229",result["ebita_note"])
        for key,value in (("currency","EUR"),("revenues",21000),("net_Sales",21000),
                          ("operating_Income",1859)):
            self.assertIsNone(calc("DOM.ST",{**record,key:value},period))
        for key,value in (("net_Debt",None),("net_Debt",8000),
                          ("cash_Flow_From_Operating_Activities",None),
                          ("cash_Flow_From_Operating_Activities",545)):
            self.assertNotIn("fcff",calc("DOM.ST",{**record,key:value},period))
        self.assertIsNone(calc("DOM.ST",record,"2025-12-31"))

    def test_holmen_r12_fcff_reverses_biological_gain_and_deducts_new_lease_investment(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","net_Sales":21232,"revenues":23240,
                "operating_Income":2805,"cash_Flow_From_Operating_Activities":3683,
                "net_Debt":5810}
        period="2026-09-30"
        result=calc("HOLM-B.ST",record,period)
        self.assertAlmostEqual(result["fcff"],1769.17e6)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertNotIn("value",result)
        self.assertEqual(result["sources"],("https://mb.cision.com/Main/308/4413424/4331006.pdf",))
        self.assertAlmostEqual(calc("HOLM-B.ST",{**record,"revenues":21232},period)["fcff"],result["fcff"])
        for key,value in (("currency","EUR"),("net_Sales",21000),("revenues",25000),
                          ("operating_Income",3000),("cash_Flow_From_Operating_Activities",3901),
                          ("net_Debt",6000),("net_Debt",None)):
            self.assertIsNone(calc("HOLM-B.ST",{**record,key:value},period))
        self.assertIsNone(calc("HOLM-B.ST",record,"2025-12-31"))
        self.assertIsNone(calc("SCA-B.ST",record,period))

    def test_rusta_and_securitas_r12_reported_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        fixtures=[
            ("RUSTA.ST","2026-07-31",12913,13165,1002,1002),
            ("SECU-B.ST","2026-09-30",151042,151122,10938,11484),
        ]
        for symbol,period,sales,revenue,ebit,ebita in fixtures:
            with self.subTest(symbol=symbol):
                record={"currency":"SEK","net_Sales":sales,"revenues":revenue,
                        "operating_Income":ebit}
                result=calc(symbol,record,period)
                self.assertEqual(result["value"],ebita*1e6)
                self.assertTrue(result["sources"][0].startswith("https://"))
                self.assertNotIn("fcff",result)
                for key,value in (("currency","EUR"),("net_Sales",sales+20),
                                  ("revenues",revenue+1000),("operating_Income",ebit+100)):
                    self.assertIsNone(calc(symbol,{**record,key:value},period))
                self.assertIsNone(calc(symbol,record,"2025-12-31"))
                self.assertIsNone(calc(symbol,{"currency":"SEK","operating_Income":ebit},period))

    def test_r12_fiscal_year_alias_requires_full_public_filing_reconciliation(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        load_function("abb_r12_ebita",ns)
        calc=load_function("verified_r12_periods",ns)
        record={"report_End_Date":"2027-07-31","currency":"SEK",
                "net_Sales":12913,"revenues":13165,"operating_Income":1002,
                "cash_Flow_From_Operating_Activities":1949,"net_Debt":4819}
        as_of="2026-11-28"
        prior={"report_End_Date":"2026-04-30","currency":"SEK"}
        actual=calc("RUSTA.ST",[prior,record],as_of)
        self.assertEqual([r["report_End_Date"] for r in actual],["2026-07-31","2026-04-30"])
        self.assertEqual(actual[0]["_provider_report_end_date"],"2027-07-31")
        self.assertTrue(actual[0]["_period_verification_source"].startswith("https://"))
        self.assertEqual(record["report_End_Date"],"2027-07-31")
        self.assertEqual(calc("RUSTA.ST",[record],"2026-09-08"),[])
        self.assertEqual(calc("OTHER.ST",[record],as_of),[])
        for key,value in (("currency","EUR"),("net_Sales",None),("revenues",None),
                          ("operating_Income",1004),("cash_Flow_From_Operating_Activities",None),
                          ("net_Debt",4000),("report_End_Date","2027-10-31"),
                          ("report_End_Date","not-a-date")):
            self.assertEqual(calc("RUSTA.ST",[{**record,key:value}],as_of),[])
        confirmed={**record,"report_End_Date":"2026-07-31"}
        self.assertEqual(calc("RUSTA.ST",[record,confirmed],as_of),[confirmed])
        alternate={**record,"reportEndDate":"2027-07-31"}
        del alternate["report_End_Date"]
        corrected=calc("RUSTA.ST",[alternate],as_of)[0]
        self.assertEqual(corrected["reportEndDate"],"2026-07-31")

    def test_rusta_r12_fcff_requires_ifrs_cash_and_debt(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        record={"currency":"SEK","net_Sales":12913,"revenues":13165,
                "operating_Income":1002,"cash_Flow_From_Operating_Activities":1949,
                "net_Debt":4819}
        date="2026-07-31"
        result=calc("RUSTA.ST",record,date)
        self.assertEqual(result["value"],1002e6)
        self.assertAlmostEqual(result["fcff"],(1002*(1-177/767)+1036+19+9+270-500)*1e6)
        self.assertAlmostEqual(result["fcff_tax_rate"],177/767)
        for revenue in (12913,13165,12939):
            variant=calc("RUSTA.ST",{**record,"revenues":revenue},date)
            self.assertEqual(variant["value"],1002e6)
            self.assertAlmostEqual(variant["fcff"],result["fcff"])
        self.assertIsNone(calc("RUSTA.ST",{**record,"revenues":13000},date))
        self.assertIsNone(calc("RUSTA.ST",{**record,"net_Sales":12939},date))
        for key,value in (("net_Debt",-587),("cash_Flow_From_Operating_Activities",1663),
                          ("net_Debt",None),("cash_Flow_From_Operating_Activities",None)):
            self.assertNotIn("fcff",calc("RUSTA.ST",{**record,key:value},date))
        self.assertIsNone(calc("RUSTA.ST",record,"2026-04-30"))

    def test_sinch_r12_fcff_unlevers_reported_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","net_Sales":27199,"revenues":28026,
                "operating_Income":1133,"cash_Flow_From_Operating_Activities":3320,
                "net_Debt":6813}
        date="2026-09-30"
        result=calc("SINCH.ST",record,date)
        self.assertAlmostEqual(result["fcff"],(2698+255*(1-.206))*1e6)
        self.assertNotIn("ebita",result)
        self.assertTrue(result["sources"][0].startswith("https://www.group.sinch.com/"))
        for key,value in (("currency","USD"),("revenues",26000),("net_Sales",26000),
                          ("operating_Income",2000),("cash_Flow_From_Operating_Activities",3000),
                          ("net_Debt",6144)):
            self.assertIsNone(calc("SINCH.ST",{**record,key:value},date))
        self.assertIsNone(calc("SINCH.ST",record,"2026-06-30"))

    def test_reported_nav_is_current_currency_matched_and_sourced(self):
        ns={"math":math,"pd":pd}
        load_function("numeric",ns)
        node=next(n for n in TREE.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=="REPORTED_NAV" for t in n.targets))
        ns["REPORTED_NAV"]=ast.literal_eval(node.value)
        calc=load_function("current_reported_nav",ns)
        for symbol,amount in (("BALD-B.ST",97.03),("CATE.ST",468.87),("WALL-B.ST",65.0)):
            result=calc(symbol,"SEK","2026-11-27")
            self.assertEqual(result["nav"],amount)
            self.assertEqual(result["date"],"2026-09-30")
            self.assertTrue(result["source"].startswith("https://"))
            self.assertIsNone(calc(symbol,"EUR","2026-11-27"))
            self.assertIsNone(calc(symbol,"SEK","2026-09-29"))
            self.assertIsNone(calc(symbol,"SEK","2027-04-01"))
        self.assertIsNone(calc("BALD-A.ST","SEK","2026-11-27"))
        ns["REPORTED_NAV"]["BAD.ST"]={"nav":10,"date":"2026-09-30","kind":"NAV"}
        self.assertIsNone(calc("BAD.ST","SEK","2026-11-27"))
        self.assertIn("nav=current_reported_nav(symbol,currency)",SOURCE)

    def test_screener_does_not_bypass_primary_r12_on_missing_target(self):
        calls=[]
        def engine(*args,**kwargs):
            calls.append(kwargs)
            if kwargs.get("use_roic") is False:
                return {"target":100,"category":"Rörelsedrivande bolag","missing":[]}
            return {"target":None,"category":"Rörelsedrivande bolag","missing":["FCFF <= 0"]}
        ns={"fetch":lambda symbol: ({},None,None,None,None,{},{}),
            "valuation_engine":engine,"roic_key":lambda:"configured",
            "growth_stability":lambda fin:None,"val":lambda *args:None,
            "valuation_category":lambda symbol:"Rörelsedrivande bolag"}
        calc=load_function("screener_snapshot",ns)
        result=calc("ABC.ST")
        self.assertIsNone(result["target"])
        self.assertEqual(calls,[{}])
        self.assertIn("FCFF <= 0",result["missing"])
        def failing(*args,**kwargs):
            calls.append(kwargs)
            raise RuntimeError("primary unavailable")
        ns["valuation_engine"]=failing
        self.assertIsNone(calc("ABC.ST")["target"])
        self.assertEqual(calls,[{},{}])

    def test_roko_r12_filing_includes_all_debt_and_unadjusted_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        record={"currency":"SEK","net_Sales":7754,"operating_Income":1326,
                "cash_Flow_From_Operating_Activities":1329,"net_Debt":2811}
        period="2026-09-30"
        result=calc("ROKO-B.ST",record,period)
        self.assertEqual(result["value"],1602e6)
        self.assertEqual(result["net_debt"],5609e6)
        self.assertAlmostEqual(result["fcff"],(1326*(1-333/1196)+482+15-86)*1e6)
        for debt in (2044,4842,5609):
            self.assertEqual(calc("ROKO-B.ST",{**record,"net_Debt":debt},period)["net_debt"],5609e6)
        self.assertNotIn("net_debt",calc("ROKO-B.ST",{**record,"net_Debt":123},period))
        self.assertNotIn("fcff",calc("ROKO-B.ST",{**record,"net_Debt":123},period))
        self.assertNotIn("fcff",calc("ROKO-B.ST",{**record,"cash_Flow_From_Operating_Activities":1000},period))
        self.assertIsNone(calc("ROKO-B.ST",{**record,"currency":"EUR"},period))
        self.assertIsNone(calc("ROKO-B.ST",record,"2026-06-30"))
        self.assertIsNone(calc("ROKO-B.ST",{**record,"operating_Income":1000},period))

    def test_numeric(self):
        numeric = load_function("numeric", {"math": math, "pd": pd})
        for x in (None, float("nan"), float("inf"), -float("inf"), "bad"):
            self.assertIsNone(numeric(x))
        self.assertEqual(numeric("0.97"), 0.97)

    def test_dividend_yield(self):
        records=[{'currency':'SEK','dividend':0.11,'report_End_Date':'2026-09-30'}]
        ns={"pd":pd,"math":math,"borsapi_key":lambda:'fixture',"borsapi_r12_records":lambda *args:records,"bd_field":lambda r,k:r.get(k),"fx_rate":lambda source,dest:1 if source==dest else 11 if source=="EUR" and dest=="SEK" else None}
        load_function("numeric",ns)
        load_function("overview_current_report",ns)
        calc=load_function("trailing_dividend_yield",ns)
        def run(report="SEK",trade="SEK",price=11.10,ticker="STOR-B.ST"):
            return calc(ticker,price,report,trade,"2026-12-05")
        self.assertAlmostEqual(run()[0],0.11/11.10*100)
        self.assertEqual(run()[1],"2026-09-30")
        records[0]['currency']='EUR'
        self.assertAlmostEqual(run("EUR")[0],0.11*11/11.10*100)
        self.assertEqual(run(),(None,None))
        self.assertEqual(run("EUR","DKK"),(None,None))
        self.assertEqual(run("EUR",price=0),(None,None))
        self.assertEqual(run("EUR",price=-1),(None,None))
        self.assertEqual(run("EUR",price=float("nan")),(None,None))
        for date in (None,"2025-12-31","2027-01-01","bad-date"):
            records[0]['report_End_Date']=date
            self.assertEqual(run("EUR"),(None,None))
        records[0]['report_End_Date']="2026-09-30"
        records[0]['reportEndDate']="2026-06-30"
        self.assertEqual(run("EUR"),(None,None))
        records[0].pop('reportEndDate')
        records[0]['dividend']=0
        self.assertEqual(run("EUR"),(0.0,"2026-09-30"))
        records[0]['dividend']=-1
        self.assertEqual(run("EUR"),(None,None))
        records[0]['dividend']=0.11
        records[0]['currency']='XXX'
        self.assertEqual(run("XXX"),(None,None))
        self.assertIn("dividend_yield,dividend_period=trailing_dividend_yield(ticker,valuation_price,report_ccy,quote_ccy)",SOURCE)
        self.assertIn("dy,dy_period=dividend_yield,dividend_period",SOURCE)
        self.assertNotIn("bd_div*rate/valuation_price",SOURCE)

    def test_no_ambiguous_yield_field(self):
        self.assertNotIn("dividend_yield = val(info,'dividendYield')", SOURCE)

    def test_ev_ebita(self):
        ns = {"math": math, "pd": pd}
        load_function("numeric", ns)
        calc = load_function("comparable_ev_ebita", ns)
        self.assertAlmostEqual(calc(100, 200, 10, 12, 1), 100)
        self.assertAlmostEqual(calc(100, 200, 10, 12, 2), 200)
        for args in [(0,200,10,12,1),(100,None,10,12,1),(100,200,0,12,1),(100,200,10,12,0)]:
            self.assertIsNone(calc(*args))

    def test_instrument_resolver_preserves_exchange_and_share_class(self):
        instruments=[
            {"insId":1,"ticker":"ABC A","yahoo":"ABC-A.ST"},
            {"insId":2,"ticker":"ABC B","yahoo":"ABC-B.ST"},
            {"insId":3,"ticker":"ABC B","yahoo":"ABC-B.CO"},
            {"insId":4,"ticker":"ABCB","yahoo":"ABCB.ST"},
        ]
        resolver=load_function("borsapi_instrument", {
            "re":re,"borsapi_instruments":lambda key:(instruments,""),
        })
        self.assertEqual(resolver("ABC-B.ST","test")[0]["instrument_id"],"2")
        self.assertEqual(resolver("ABC-B.CO","test")[0]["instrument_id"],"3")
        self.assertFalse(resolver("ABC-B.OL","test")[0])
        instruments.append({"insId":5,"ticker":"ABC B","yahoo":"ABC-B.ST"})
        self.assertFalse(resolver("ABC-B.ST","test")[0])

    def test_fx_cross_rate_and_missing_currency(self):
        calc=load_function("fx_rate", {"ecb_exchange_rates":lambda:{"EUR":1,"SEK":11,"DKK":7.5}})
        self.assertAlmostEqual(calc("SEK","DKK"),7.5/11)
        self.assertEqual(calc("SEK","SEK"),1)
        self.assertIsNone(calc("SEK","USD"))

    def test_historical_pe_uses_report_publication_date(self):
        ns={"math":math,"pd":pd}
        load_function("numeric",ns)
        calc=load_function("reconstructed_pe_history",ns)
        period=pd.Timestamp("2025-06-30")
        prices=pd.DataFrame({"Close":[100,200]},index=pd.to_datetime(["2025-07-01","2025-08-21"]))
        income=pd.DataFrame({period:[10]},index=["Basic EPS"])
        self.assertEqual(calc(income,prices,"SEK","SEK",{period:pd.Timestamp("2025-08-20")}),[20])
        self.assertEqual(calc(income,prices,"SEK","SEK",{}),[])

    def test_overview_money_displays_stockholm_amounts_in_sek(self):
        ns={"math":math}
        load_function("numeric",ns)
        load_function("show",ns)
        metric=load_function("overview_money_metric",ns)
        self.assertEqual(metric("Omsättning",36_962e6,"USD","SEK",10),("Omsättning (MSEK)","369 620"))
        self.assertEqual(metric("EBITA",6_911e6,"USD","SEK",None),("EBITA (MUSD)","6 911"))
        self.assertEqual(metric("Kassa",0,"SEK","SEK",1),("Kassa (MSEK)","0"))

    def test_yahoo_r12_bridge_reconciles_all_four_quarters(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        income=pd.DataFrame([[250e6]*4,[25e6]*4,[2e6]*4],index=["Total Revenue","Operating Income","Amortization Of Intangibles"],columns=periods)
        cash=pd.DataFrame([[30e6]*4,[5e6]*4,[-6e6]*4,[-1e6]*4],index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"],columns=periods)
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        result=calc(income,cash,record,periods[0])
        self.assertAlmostEqual(result["ebita"],108e6)
        self.assertAlmostEqual(result["fcff"],71.4e6)
        self.assertEqual(calc(income.iloc[:,:3],cash,record,periods[0]),{})
        self.assertEqual(calc(income,cash,{**record,"revenues":1500},periods[0]),{})
        self.assertNotIn("fcff",calc(income,cash,{**record,"cash_Flow_From_Operating_Activities":200},periods[0]))
        self.assertNotIn("ebita",calc(income.drop(index="Amortization Of Intangibles"),cash,record,periods[0]))
        self.assertNotIn("fcff",calc(income,cash.drop(index="Change In Working Capital"),record,periods[0]))

    def test_yahoo_r12_rejects_conflicting_ebita_without_erasing_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        income=pd.DataFrame([[250e6]*4,[25e6]*4,[2e6]*4,[27e6]*4],index=["Total Revenue","Operating Income","Amortization Of Intangibles","EBITA"],columns=periods)
        cash=pd.DataFrame([[30e6]*4,[5e6]*4,[-6e6]*4,[-1e6]*4],index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"],columns=periods)
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertAlmostEqual(calc(income,cash,record,periods[0])["ebita"],108e6)
        bad=income.copy()
        bad.loc["EBITA"]=[35e6]*4
        wrong_cash=cash.copy()
        wrong_cash.loc["Amortization Of Intangibles"]=[4e6]*4
        for inc,cf,rec in ((bad,cash,record),(income,wrong_cash,record),(income,cash,{**record,"amortization_Of_Intangibles":20})):
            result=calc(inc,cf,rec,periods[0])
            self.assertTrue(result["_ebita_conflict"])
            self.assertNotIn("ebita",result)
            self.assertAlmostEqual(result["fcff"],71.4e6)
        self.assertIn("if key=='ebita' and result.get('_ebita_conflict'): continue",SOURCE)

    def test_model_primary_alias_conflicts_are_distinct_from_missing_values(self):
        ns={"math":math,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        conflict=load_function("bd_alias_conflict",ns)
        for key,alias in (("ebita","EBITA"),("amortization_Of_Intangibles","amortizationOfIntangibles"),
                          ("net_Debt","netDebt"),("capital_Expenditure","capitalExpenditure"),
                          ("operating_Income","operatingIncome"),("net_Sales","netSales")):
            self.assertFalse(conflict({},key))
            self.assertFalse(conflict({key:None},key))
            self.assertFalse(conflict({key:12,alias:"12"},key))
            self.assertTrue(conflict({key:12,alias:13},key))
            self.assertTrue(conflict({key:12,alias:None},key))
            self.assertFalse(conflict({key:12,alias:13},"unrelated"))
        engine=ast.get_source_segment(SOURCE,next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine"))
        self.assertIn("ebita_conflict=bd_alias_conflict(rec,'ebita','amortization_Of_Intangibles')",engine)
        self.assertIn("if ebita_conflict: rebita=None",engine)
        self.assertIn("filing=None if primary_anchor_conflict or ebita_conflict else",engine)
        self.assertIn("if debt_alias_conflict: rdebt=None",engine)
        self.assertIn("current_r12=(not primary_anchor_conflict",engine)
        self.assertIn("if not primary_anchor_conflict and current_date",engine)
        self.assertIn("if cash_component_conflict:\n",engine)
        self.assertIn("rfcff=None\n                        cash_filing=None\n                        yahoo_fcff_used=False",engine)

    def test_yahoo_r12_cannot_replace_conflicting_primary_aliases(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        income=pd.DataFrame([[250e6]*4,[25e6]*4,[2e6]*4],index=["Total Revenue","Operating Income","Amortization Of Intangibles"],columns=periods)
        cash=pd.DataFrame([[30e6]*4,[5e6]*4,[-6e6]*4,[-1e6]*4],index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"],columns=periods)
        record={"revenues":1000,"net_Sales":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        for fields in ({"revenues":1000,"Revenues":900},{"net_Sales":1000,"netSales":900},{"operating_Income":100,"operatingIncome":80}):
            self.assertEqual(calc(income,cash,{**record,**fields},periods[0]),{})
        for fields in ({"ebita":108,"EBITA":112},{"amortization_Of_Intangibles":8,"amortizationOfIntangibles":9}):
            result=calc(income,cash,{**record,**fields},periods[0])
            self.assertTrue(result["_ebita_conflict"])
            self.assertNotIn("ebita",result)
            self.assertAlmostEqual(result["fcff"],71.4e6)
        for fields in ({"capital_Expenditure":-24,"capitalExpenditure":-20},{"depreciation_And_Amortization":20,"depreciationAndAmortization":21},{"change_In_Working_Capital":-4,"changeInWorkingCapital":4}):
            result=calc(income,cash,{**record,**fields},periods[0])
            self.assertEqual(result["ebita"],108e6)
            self.assertNotIn("fcff",result)
        agreed=calc(income,cash,{**record,"capital_Expenditure":-24,"capitalExpenditure":"-24"},periods[0])
        self.assertAlmostEqual(agreed["fcff"],71.4e6)
        # A reconciled cash D&A split must agree with primary intangible amortization.
        split=cash.copy()
        split.loc["Depreciation"]=[3e6]*4
        no_amort=income.drop(index="Amortization Of Intangibles")
        self.assertEqual(calc(no_amort,split,record,periods[0])["ebita"],108e6)
        bad=calc(no_amort,split,{**record,"amortization_Of_Intangibles":20},periods[0])
        self.assertTrue(bad["_ebita_conflict"])
        self.assertNotIn("ebita",bad)
        self.assertAlmostEqual(bad["fcff"],71.4e6)

    def test_yahoo_cash_bridge_rejects_mixed_signs_without_erasing_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        income=pd.DataFrame([[250e6]*4,[25e6]*4,[2e6]*4],index=["Total Revenue","Operating Income","Amortization Of Intangibles"],columns=periods)
        cash=pd.DataFrame([[30e6]*4,[5e6]*4,[-6e6]*4,[-1e6]*4],index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"],columns=periods)
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertAlmostEqual(calc(income,cash,record,periods[0])["fcff"],71.4e6)
        for label in ("Capital Expenditure","Capital Expenditure Reported","Depreciation And Amortization"):
            bad=cash.copy()
            if label=="Capital Expenditure Reported":
                bad=bad.rename(index={"Capital Expenditure":label})
                bad.loc["Free Cash Flow"]=[24e6]*4
            bad.loc[label,periods[0]]= -2e6 if label=="Depreciation And Amortization" else 6e6
            # Even a primary component cannot mask an inconsistent observed quarterly bridge.
            result=calc(income,bad,{**record,"capital_Expenditure":24,"depreciation_And_Amortization":20},periods[0])
            self.assertNotIn("fcff",result)
            self.assertEqual(result["ebita"],108e6)
        positive=cash.copy()
        positive.loc["Capital Expenditure"]=[6e6]*4
        self.assertAlmostEqual(calc(income,positive,record,periods[0])["fcff"],71.4e6)

    def test_yahoo_trailing_bridge_requires_dated_and_reconciled_flows(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        end=pd.Timestamp("2026-09-30")
        income=pd.DataFrame({end:[1010e6,1000e6,100e6,8e6]},index=["Total Revenue","Operating Revenue","Operating Income","Amortization Of Intangibles Income Statement"])
        cash=pd.DataFrame({end:[120e6,20e6,-24e6,-4e6]},index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"])
        record={"revenues":1100,"net_Sales":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertEqual(calc(income,cash,record,end),{})
        result=calc(income,cash,record,end,trailing=True)
        self.assertAlmostEqual(result["ebita"],108e6)
        self.assertAlmostEqual(result["fcff"],71.4e6)
        self.assertEqual(calc(income,cash,record,end-pd.offsets.MonthEnd(3),trailing=True),{})
        self.assertEqual(calc(income,cash,{**record,"net_Sales":900},end,trailing=True),{})
        self.assertNotIn("fcff",calc(income,cash,{**record,"cash_Flow_From_Operating_Activities":200},end,trailing=True))
        self.assertNotIn("ebita",calc(income.rename(index={"Amortization Of Intangibles Income Statement":"Amortization Cash Flow"}),cash,record,end,trailing=True))

    def test_reported_capex_alias_requires_each_exact_cash_flow_identity(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        income=pd.DataFrame([[250e6]*4,[25e6]*4,[2e6]*4],index=["Total Revenue","Operating Income","Amortization Of Intangibles"],columns=periods)
        cash=pd.DataFrame([[30e6]*4,[5e6]*4,[-6e6]*4,[-1e6]*4,[24e6]*4],index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure Reported","Change In Working Capital","Free Cash Flow"],columns=periods)
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertAlmostEqual(calc(income,cash,record,periods[0])["fcff"],71.4e6)
        bad=cash.copy()
        bad.loc["Free Cash Flow",periods[0]]=22e6
        bad.loc["Free Cash Flow",periods[1]]=26e6
        self.assertNotIn("fcff",calc(income,bad,record,periods[0]))
        self.assertNotIn("fcff",calc(income,cash.drop(index="Free Cash Flow"),record,periods[0]))
        self.assertNotIn("fcff",calc(income,cash,{**record,"cash_Flow_From_Operating_Activities":200},periods[0]))
        ttm_income=income.sum(axis=1).to_frame(periods[0])
        ttm_cash=cash.sum(axis=1).to_frame(periods[0])
        self.assertAlmostEqual(calc(ttm_income,ttm_cash,record,periods[0],trailing=True)["fcff"],71.4e6)
        self.assertNotIn("fcff",calc(ttm_income,ttm_cash,record,periods[1],trailing=True))

    def test_yahoo_reconciles_net_sales_without_overwriting_revenue(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        annual=load_function("comparable_yahoo_periods",ns)
        fill=load_function("fill_matching_statement_periods",ns)
        trailing=load_function("yahoo_r12_bridge",ns)
        end=pd.Timestamp("2026-09-30")
        primary=pd.DataFrame({end:[1100e6,1000e6,100e6]},index=["Total Revenue","Net Sales","Operating Income"])
        income=pd.DataFrame({end:[1000e6,100e6,8e6]},index=["Total Revenue","Operating Income","Amortization Of Intangibles"])
        cash=pd.DataFrame({end:[120e6,20e6,-24e6,-4e6]},index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"])
        record={"revenues":1100,"net_Sales":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertEqual(list(annual(primary,income)),[end])
        merged=fill(primary,income,annual(primary,income))
        self.assertEqual(merged.at["Total Revenue",end],1100e6)
        self.assertEqual(merged.at["Amortization Of Intangibles",end],8e6)
        self.assertAlmostEqual(trailing(income,cash,record,end,trailing=True)["ebita"],108e6)
        wrong=income.copy()
        wrong.at["Operating Income",end]=90e6
        self.assertTrue(annual(primary,wrong).empty)
        self.assertEqual(trailing(wrong,cash,record,end,trailing=True),{})
        self.assertEqual(trailing(income,cash,{**record,"net_Sales":900},end,trailing=True),{})

    def test_yahoo_balance_anchor_matches_group_equity_not_owner_equity(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        match=load_function("comparable_yahoo_balance_periods",ns)
        fill=load_function("fill_matching_statement_periods",ns)
        end=pd.Timestamp("2025-12-31")
        dates=pd.DatetimeIndex([end])
        primary=pd.DataFrame({end:[1000e6,150e6]},index=["Total Assets","Total Equity Gross Minority Interest"])
        secondary=pd.DataFrame({end:[1000e6,150e6,130e6,110e6]},index=["Total Assets","Total Equity Gross Minority Interest","Stockholders Equity","Common Stock Equity"])
        self.assertEqual(list(match(primary,secondary,dates)),[end])
        merged=fill(primary,secondary,match(primary,secondary,dates))
        self.assertEqual(merged.at["Total Equity Gross Minority Interest",end],150e6)
        self.assertEqual(merged.at["Common Stock Equity",end],110e6)
        wrong=secondary.copy()
        wrong.at["Total Equity Gross Minority Interest",end]=130e6
        wrong.at["Stockholders Equity",end]=150e6
        self.assertTrue(match(primary,wrong,dates).empty)
        self.assertTrue(match(primary,secondary.drop(index="Total Equity Gross Minority Interest"),dates).empty)
        self.assertTrue(match(primary,secondary,pd.DatetimeIndex([])).empty)
        self.assertTrue(match(primary,pd.concat([secondary,secondary]),dates).empty)

    def test_yahoo_matches_reported_ebit_not_adjusted_ebit(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        annual=load_function("comparable_yahoo_periods",ns)
        fill=load_function("fill_matching_statement_periods",ns)
        trailing=load_function("yahoo_r12_bridge",ns)
        end=pd.Timestamp("2026-09-30")
        primary=pd.DataFrame({end:[1000e6,100e6]},index=["Total Revenue","Operating Income"])
        income=pd.DataFrame({end:[1000e6,90e6,100e6,8e6]},index=["Total Revenue","Operating Income","Total Operating Income As Reported","Amortization Of Intangibles"])
        cash=pd.DataFrame({end:[120e6,20e6,-24e6,-4e6]},index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"])
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertEqual(list(annual(primary,income)),[end])
        self.assertEqual(fill(primary,income,annual(primary,income)).at["Operating Income",end],100e6)
        result=trailing(income,cash,record,end,trailing=True)
        self.assertAlmostEqual(result["ebita"],108e6)
        self.assertAlmostEqual(result["fcff"],71.4e6)
        income.at["Total Operating Income As Reported",end]=80e6
        self.assertTrue(annual(primary,income).empty)
        self.assertEqual(trailing(income,cash,record,end,trailing=True),{})

    def test_yahoo_reported_ebit_conflict_cannot_be_hidden_by_standardized_ebit(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        annual=load_function("comparable_yahoo_periods",ns)
        trailing=load_function("yahoo_r12_bridge",ns)
        end=pd.Timestamp("2026-09-30")
        primary=pd.DataFrame({end:[1000e6,100e6]},index=["Total Revenue","Operating Income"])
        income=pd.DataFrame({end:[1000e6,100e6,80e6,8e6]},index=["Total Revenue","Operating Income","Total Operating Income As Reported","Amortization Of Intangibles"])
        cash=pd.DataFrame({end:[120e6,20e6,-24e6,-4e6]},index=["Operating Cash Flow","Depreciation And Amortization","Capital Expenditure","Change In Working Capital"])
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120}
        self.assertTrue(annual(primary,income).empty)
        self.assertEqual(trailing(income,cash,record,end,trailing=True),{})
        income.loc["Total Operating Income As Reported",end]=100e6
        self.assertEqual(list(annual(primary,income)),[end])
        self.assertAlmostEqual(trailing(income,cash,record,end,trailing=True)["ebita"],108e6)
        duplicated=pd.concat([income,income],axis=1)
        self.assertTrue(annual(primary,duplicated).empty)
        self.assertEqual(trailing(duplicated,cash,record,end,trailing=True),{})
        self.assertEqual(trailing(income,cash,record,"invalid",trailing=True),{})
        duplicated_cash=pd.concat([cash,cash],axis=0)
        self.assertEqual(trailing(income,duplicated_cash,record,end,trailing=True),{"ebita":108e6})
        periods=pd.to_datetime(["2026-09-30","2026-06-30","2026-03-31","2025-12-31"])
        quarters=pd.DataFrame([[250e6]*4,[25e6]*4,[25e6,25e6,float("nan"),25e6],[2e6]*4],index=income.index,columns=periods)
        self.assertEqual(trailing(quarters,cash,record,end),{})
        quarters.loc["Total Operating Income As Reported"]=float("nan")
        self.assertAlmostEqual(trailing(quarters,cash,record,end)["ebita"],108e6)

    def test_afry_r12_fcff_requires_reconciled_lease_inclusive_debt(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        record={"currency":"SEK","revenues":25295,"net_Sales":25276,
                "operating_Income":1448,"cash_Flow_From_Operating_Activities":2153,
                "net_Debt":6285}
        date="2026-09-30"
        result=calc("AFRY.ST",record,date)
        self.assertEqual(result["value"],1613e6)
        self.assertAlmostEqual(result["fcff"],(1448*(1-323/1182)+815+69+512-80)*1e6)
        self.assertIn("nettoinvesteringar",result["fcff_note"])
        self.assertNotIn("fcff",calc("AFRY.ST",{**record,"net_Debt":4843},date))
        self.assertNotIn("fcff",calc("AFRY.ST",{**record,"cash_Flow_From_Operating_Activities":2220},date))
        self.assertIsNone(calc("AFRY.ST",{**record,"currency":"EUR"},date))
        self.assertIsNone(calc("AFRY.ST",{**record,"operating_Income":1387},date))
        self.assertIsNone(calc("AFRY.ST",record,"2026-06-30"))

    def test_aak_r12_fcff_matches_original_sek_filing(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":46318,"net_Sales":45976,
                "operating_Income":4777,"cash_Flow_From_Operating_Activities":4260}
        end="2026-09-30"
        result=calc("AAK.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(4777*(1-1068/4624)+849-114-283-1434)*1e6)
        self.assertNotIn("ebita",result)
        self.assertIsNotNone(calc("AAK.ST",{**record,"revenues":45976},end))
        for key,value in (("currency","EUR"),("net_Sales",45000),("revenues",47000),
                          ("operating_Income",4675),("cash_Flow_From_Operating_Activities",3972)):
            self.assertIsNone(calc("AAK.ST",{**record,key:value},end))
        self.assertIsNone(calc("AAK.ST",record,"2025-12-31"))
        self.assertIsNone(calc("AAK.ST",{**record,"cash_Flow_From_Operating_Activities":None},end))

    def test_thule_r12_fcff_matches_cash_and_income_without_inventing_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":10431,"net_Sales":10431,
                "operating_Income":1784,"cash_Flow_From_Operating_Activities":1695}
        end="2026-09-30"
        result=calc("THULE.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(1784*(1-389/1634)+362-30-399)*1e6)
        self.assertEqual(len(result["sources"]),2)
        self.assertNotIn("ebita",result)
        self.assertIsNone(calc("THULE.ST",record,"2026-06-30"))
        for field,value in (("currency","EUR"),("net_Sales",10000),
                            ("operating_Income",1806),("cash_Flow_From_Operating_Activities",1641)):
            self.assertIsNone(calc("THULE.ST",{**record,field:value},end))

    def test_loomis_r12_fcff_uses_ifrs_cash_flows(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":31253,"net_Sales":31253,
                "operating_Income":3651,"cash_Flow_From_Operating_Activities":5243}
        end="2026-09-30"
        result=calc("LOOMIS.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(3651*(1-987/3009)+3241+871-645-1425)*1e6)
        self.assertIn("Hermes",result["fcff_note"])
        self.assertNotIn("ebita",result)
        self.assertIsNone(calc("LOOMIS.ST",{**record,"currency":"USD"},end))
        self.assertIsNone(calc("LOOMIS.ST",record,"2026-06-30"))
        self.assertIsNone(calc("LOOMIS.ST",{**record,"cash_Flow_From_Operating_Activities":3613},end))
        self.assertIsNone(calc("LOOMIS.ST",{**record,"operating_Income":4291},end))
        self.assertIsNone(calc("LOOMIS.ST",{**record,"net_Sales":30000},end))

    def test_yahoo_isin_reverse_requires_unambiguous_exchange_and_live_identity(self):
        isin="SE0016074256"
        other="SE0020050417"
        quote={"symbol":"ABC-B.ST","quoteType":"EQUITY","exchange":"STO","isYahooFinance":True}
        search=Mock()
        search.return_value.quotes=[quote]
        yf=Mock(Search=search)
        av=Mock(return_value=({"verified":True,"isin":isin,"currency":"SEK","market":"XSTO"},""))
        ns={"re":re,"yf":yf,"avanza_market_snapshot":av}
        reverse=load_function("yahoo_isin_reverse_match",ns)
        matches=load_function("yahoo_identity_matches",ns)
        identity={"isin":isin,"stockPriceCurrency":"SEK"}
        profile={"symbol":"ABC-B.ST","currency":"SEK","exchange":"STO","financialCurrency":"SEK"}
        listing=Mock()
        listing.get_isin.return_value="-"
        self.assertTrue(matches(listing,profile,"ABC-B.ST",identity,"SEK","SEK"))
        self.assertEqual(search.call_args.args,(isin,))
        self.assertFalse(search.call_args.kwargs["enable_fuzzy_query"])
        search.return_value.quotes=[quote,{**quote,"symbol":"ABC-A.ST"}]
        self.assertFalse(matches(listing,profile,"ABC-B.ST",identity,"SEK","SEK"))
        search.return_value.quotes=[{**quote,"exchange":"NYQ"}]
        self.assertFalse(reverse(isin,"ABC-B.ST",("STO",)))
        search.return_value.quotes=[{**quote,"isin":other}]
        self.assertFalse(reverse(isin,"ABC-B.ST",("STO",)))
        search.return_value.quotes=[quote]
        listing.get_isin.return_value=other
        self.assertFalse(matches(listing,profile,"ABC-B.ST",identity,"SEK","SEK"))
        listing.get_isin.return_value=isin
        self.assertTrue(matches(listing,profile,"ABC-B.ST",identity,"SEK","SEK"))
        self.assertFalse(matches(listing,{**profile,"isin":other},"ABC-B.ST",identity,"SEK","SEK"))
        self.assertFalse(matches(listing,{**profile,"currency":"EUR"},"ABC-B.ST",identity,"SEK","SEK"))
        self.assertFalse(matches(listing,{**profile,"financialCurrency":"USD"},"ABC-B.ST",identity,"SEK","SEK"))
        listing.get_isin.return_value="-"
        av.return_value=({"verified":False,"isin":isin,"currency":"SEK","market":"XSTO"},"")
        self.assertFalse(matches(listing,profile,"ABC-B.ST",identity,"SEK","SEK"))

    def test_arjo_fcff_reconciles_reported_operating_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":11135,"net_Sales":11119,
                "operating_Income":783,"cash_Flow_From_Operating_Activities":1579,
                "net_Debt":4240}
        end="2026-09-30"
        result=calc("ARJO-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(783*(1-166/528)+1132+13-11+8-628)*1e6)
        self.assertNotIn("ebita",result)
        self.assertIsNotNone(calc("ARJO-B.ST",{**record,"revenues":11119},end))
        for field,value in (("currency","EUR"),("net_Sales",11000),
                            ("operating_Income",897),("cash_Flow_From_Operating_Activities",979),
                            ("net_Debt",2946),("net_Debt",None)):
            self.assertIsNone(calc("ARJO-B.ST",{**record,field:value},end))
        self.assertIsNone(calc("ARJO-B.ST",record,"2025-12-31"))

    def test_r12_complementary_primary_cash_components_require_reconciliation(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("yahoo_r12_bridge",ns)
        end=pd.Timestamp("2026-09-30")
        income=pd.DataFrame({end:[1000e6,100e6,8e6]},index=["Total Revenue","Operating Income","Amortization Of Intangibles"])
        cash=pd.DataFrame({end:[120e6,-24e6,-4e6]},index=["Operating Cash Flow","Capital Expenditure","Change In Working Capital"])
        record={"revenues":1000,"operating_Income":100,"cash_Flow_From_Operating_Activities":120,
                "depreciation_And_Amortization":20}
        self.assertAlmostEqual(calc(income,cash,record,end,trailing=True)["fcff"],71.4e6)
        self.assertNotIn("fcff",calc(income,cash,{**record,"depreciation_And_Amortization":None},end,trailing=True))
        self.assertNotIn("fcff",calc(income,cash,{**record,"depreciation_And_Amortization":-20},end,trailing=True))
        self.assertNotIn("fcff",calc(income,cash,{**record,"capital_Expenditure":40},end,trailing=True))
        self.assertNotIn("fcff",calc(income,cash,{**record,"change_In_Working_Capital":4},end,trailing=True))
        self.assertNotIn("fcff",calc(income,cash,{**record,"cash_Flow_From_Operating_Activities":100},end,trailing=True))
        self.assertEqual(calc(income,cash,record,end-pd.offsets.MonthEnd(3),trailing=True),{})
        self.assertAlmostEqual(calc(income,cash.drop(index="Capital Expenditure"),{**record,"capital_Expenditure":24},end,trailing=True)["fcff"],71.4e6)
        self.assertAlmostEqual(calc(income,cash,{**record,"capital_Expenditure":-24},end,trailing=True)["fcff"],71.4e6)

    def test_securitas_fcff_reconciles_ifrs_not_apm_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":151122,"net_Sales":151042,
                "operating_Income":10938,"cash_Flow_From_Operating_Activities":10237,
                "net_Debt":31511}
        end="2026-09-30"
        result=calc("SECU-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(6926+1286*(1-0.206)-628)*1e6)
        self.assertNotIn("ebita",result)
        self.assertIsNotNone(calc("SECU-B.ST",{**record,"revenues":151042},end))
        for key,value in (("currency","EUR"),("operating_Income",11507),
                          ("net_Sales",150000),("cash_Flow_From_Operating_Activities",9939),
                          ("net_Debt",None),("net_Debt",30000)):
            self.assertIsNone(calc("SECU-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("SECU-B.ST",record,"2026-06-30"))

    def test_vitec_r12_excludes_acquisition_expenses_from_ebita_addbacks(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":3827.318,"net_Sales":3642.199,
                "operating_Income":790.037,"cash_Flow_From_Operating_Activities":1170.604,
                "net_Debt":3005.680+181.623}
        result=calc("VIT-B.ST",record,end)
        self.assertEqual(result["value"],1040849000)
        self.assertNotEqual(result["value"],1054857000)
        self.assertEqual(result["provider_ebita_variants"],(1054857000,))
        for net_debt in (3005.680-48.641,3005.680-48.641+181.623):
            alternate=calc("VIT-B.ST",{**record,"net_Debt":net_debt},end)
            self.assertAlmostEqual(alternate["net_debt"],result["net_debt"])
            self.assertAlmostEqual(alternate["fcff"],result["fcff"])
        self.assertAlmostEqual(result["net_debt"],3841004000,places=4)
        self.assertAlmostEqual(result["fcff"],(1170604+(126754-6948)*(1-151657/622531)-458678-19329)*1000)
        for ocf in (1170.604+126.754,1170.604-6.948,1170.604+126.754-6.948):
            alternate=calc("VIT-B.ST",{**record,"cash_Flow_From_Operating_Activities":ocf},end)
            self.assertAlmostEqual(alternate["fcff"],result["fcff"])
        tax_exclusive={**record,"cash_Flow_From_Operating_Activities":1170.604+174.590,
                       "change_In_Working_Capital":7.196,"capital_Expenditure":-478.007}
        self.assertAlmostEqual(calc("VIT-B.ST",tax_exclusive,end)["fcff"],result["fcff"])
        for key,value in (("change_In_Working_Capital",None),("change_In_Working_Capital",-7.196),
                          ("capital_Expenditure",None),("capital_Expenditure",-19.329),
                          ("cash_Flow_From_Operating_Activities",1170.604+174.590+1)):
            self.assertNotIn("fcff",calc("VIT-B.ST",{**tax_exclusive,key:value},end))
        for subtotal in (1163.408,1163.4,1163.5,1163.0,1164.0,1457.804,1059.910):
            self.assertNotIn("fcff",calc("VIT-B.ST",{**record,"cash_Flow_From_Operating_Activities":subtotal},end))
        for sales in (3642.199,3827.318,4098.219,4283.338):
            self.assertEqual(calc("VIT-B.ST",{**record,"revenues":sales},end)["value"],1040849000)
        for key,value in (("currency","EUR"),("revenues",4200),("net_Sales",3700),("operating_Income",750)):
            self.assertIsNone(calc("VIT-B.ST",{**record,key:value},end))
        for key,value in (("cash_Flow_From_Operating_Activities",1000),("net_Debt",None),("net_Debt",1800)):
            self.assertNotIn("fcff",calc("VIT-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("VIT-B.ST",record,"2026-06-30"))

    def test_oem_r12_filing_and_minority_interest(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":5946,"net_Sales":5941,
                "operating_Income":879,"cash_Flow_From_Operating_Activities":646,
                "net_Debt":-179}
        result=calc("OEM-B.ST",record,end)
        self.assertEqual(result["value"],940e6)
        self.assertEqual(result["provider_ebita_variants"],(941e6,))
        self.assertEqual(result["net_debt"],-135e6)
        self.assertEqual(result["minority_book_value"],143e6)
        self.assertAlmostEqual(result["fcff"],(879*(1-185/901)+156-350-243)*1e6)
        for debt in (-310,-266,-135,-134,-178):
            self.assertEqual(calc("OEM-B.ST",{**record,"net_Debt":debt},end)["net_debt"],-135e6)
        for key,value in (("currency","EUR"),("revenues",5317),("net_Sales",4614),("operating_Income",687)):
            self.assertIsNone(calc("OEM-B.ST",{**record,key:value},end))
        for ocf in (390,889,763):
            self.assertNotIn("fcff",calc("OEM-B.ST",{**record,"cash_Flow_From_Operating_Activities":ocf},end))
        for debt in (None,-500):
            incomplete=calc("OEM-B.ST",{**record,"net_Debt":debt},end)
            self.assertNotIn("net_debt",incomplete)
            self.assertNotIn("minority_book_value",incomplete)
            self.assertNotIn("fcff",incomplete)
        self.assertIsNone(calc("OEM-B.ST",record,"2026-06-30"))

    def test_hms_reported_r12_ebita_debt_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":3956,"net_Sales":3937,
                "operating_Income":964,"cash_Flow_From_Operating_Activities":1148,
                "net_Debt":1907}
        result=calc("HMS.ST",record,end)
        self.assertEqual(result["value"],1074000000)
        self.assertEqual(result["net_debt"],2031000000)
        self.assertAlmostEqual(result["fcff"],((964-6)*(1-(271-104)/825)+273+92-222)*1e6)
        self.assertIsNotNone(calc("HMS.ST",{**record,"revenues":3937},end))
        for key,value in (("currency","EUR"),("revenues",3500),("net_Sales",3900),("operating_Income",985)):
            self.assertIsNone(calc("HMS.ST",{**record,key:value},end))
        for key,value in (("cash_Flow_From_Operating_Activities",900),("net_Debt",None),("net_Debt",1805)):
            self.assertNotIn("fcff",calc("HMS.ST",{**record,key:value},end))
        self.assertIsNone(calc("HMS.ST",record,"2026-06-30"))

    def test_trelleborg_reported_r12_ebita_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":35379,"net_Sales":35379,
                "operating_Income":5747,"cash_Flow_From_Operating_Activities":5380,
                "net_Debt":7296}
        result=calc("TREL-B.ST",record,end)
        self.assertEqual(result["value"],6318000000)
        self.assertEqual(result["net_debt"],9418000000)
        self.assertAlmostEqual(result["fcff"],(5747*(1-1326/5316)+995+392+654+16+5-100-643-588+544-1280-89)*1e6)
        self.assertIsNotNone(calc("TREL-B.ST",{**record,"revenues":35791},end))
        for key,value in (("currency","USD"),("net_Sales",34329),("revenues",26999),("operating_Income",6099)):
            self.assertIsNone(calc("TREL-B.ST",{**record,key:value},end))
        for key,value in (("cash_Flow_From_Operating_Activities",3999),("net_Debt",None),("net_Debt",7216)):
            self.assertNotIn("fcff",calc("TREL-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("TREL-B.ST",record,"2025-12-31"))

    def test_lime_r12_reported_ebita_and_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":800.028,"net_Sales":792.817,
                "operating_Income":167.320,"cash_Flow_From_Operating_Activities":197.767,
                "net_Debt":104.614}
        result=calc("LIME.ST",record,end)
        self.assertEqual(result["value"],202086000)
        self.assertEqual(result["net_debt"],134969000)
        self.assertAlmostEqual(result["fcff"],(167320*(1-31080/153881)+85563-7420-60177)*1000)
        self.assertIsNotNone(calc("LIME.ST",{**record,"revenues":855.537},end))
        for key,value in (("currency","EUR"),("net_Sales",739.8),
                          ("revenues",850),("operating_Income",146)):
            self.assertIsNone(calc("LIME.ST",{**record,key:value},end))
        for key,value in (("cash_Flow_From_Operating_Activities",187),("net_Debt",None),
                          ("net_Debt",159.9)):
            self.assertNotIn("fcff",calc("LIME.ST",{**record,key:value},end))
        self.assertIsNone(calc("LIME.ST",record,"2025-12-31"))

    def test_beijer_alma_r12_filing_and_incomplete_ev_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":8131,"net_Sales":8131,
                "operating_Income":1249,"net_Debt":2302,
                "cash_Flow_From_Operating_Activities":1174}
        end="2026-09-30"
        result=calc("BEIA-B.ST",record,end)
        self.assertEqual(result["value"],1341e6)
        self.assertEqual(result["provider_ebita_variants"],(1304e6,))
        self.assertEqual(result["net_debt"],2641e6)
        self.assertEqual(result["minority_book_value"],135e6)
        self.assertAlmostEqual(result["fcff"],(1204*(1-272/1113)+398-285-1)*1e6)
        self.assertIsNone(market_ev("BEIA-B.ST",10000e6,1,2641e6,1341e6,135e6))
        self.assertEqual(calc("BEIA-B.ST",{**record,"net_Debt":2641},end)["net_debt"],2641e6)
        self.assertNotIn("net_debt",calc("BEIA-B.ST",{**record,"net_Debt":2390},end))
        self.assertNotIn("fcff",calc("BEIA-B.ST",{**record,"cash_Flow_From_Operating_Activities":1058},end))
        for key,value in (("currency","USD"),("revenues",6250),("net_Sales",6250),
                          ("operating_Income",1212)):
            self.assertIsNone(calc("BEIA-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("BEIA-B.ST",record,"2025-12-31"))

    def test_bergman_filing_r12_and_incomplete_ev_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":5133,"net_Sales":5071,
                "operating_Income":460,"cash_Flow_From_Operating_Activities":519,
                "net_Debt":1610}
        result=calc("BERG-B.ST",record,end)
        self.assertEqual(result["value"],592e6)
        self.assertEqual(result["provider_ebita_variants"],(561e6,))
        self.assertEqual(result["net_debt"],2412e6)
        self.assertEqual(result["minority_book_value"],109e6)
        self.assertAlmostEqual(result["fcff"],(429*.78+343-6-71)*1e6)
        self.assertIsNone(market_ev("BERG-B.ST",7000e6,1,2412e6,592e6,109e6))
        for debt in (1610,1968,2054,2412):
            self.assertEqual(calc("BERG-B.ST",{**record,"net_Debt":debt},end)["net_debt"],2412e6)
        for key,value in (("currency","EUR"),("revenues",4972),
                          ("net_Sales",4972),("operating_Income",429)):
            self.assertIsNone(calc("BERG-B.ST",{**record,key:value},end))
        for key,value in (("net_Debt",1700),("net_Debt",None),
                          ("cash_Flow_From_Operating_Activities",525)):
            self.assertNotIn("fcff",calc("BERG-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("BERG-B.ST",record,"2026-03-31"))
        self.assertIn("adjusted_debt=None  # Do not publish an incomplete EV-to-equity bridge.",SOURCE)

    def test_rvrc_historical_r12_cash_flow_after_icaniwill(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        period="2026-09-30"
        record={"currency":"SEK","revenues":2176,"net_Sales":2176,
                "operating_Income":365,"cash_Flow_From_Operating_Activities":303}
        result=calc("RVRC.ST",record,period)
        self.assertAlmostEqual(result["fcff"],297.794e6,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertEqual(len(result["sources"]),2)
        self.assertNotIn("ebita",result)
        for key,value in (("currency","EUR"),("revenues",2018),
                          ("net_Sales",2018),("operating_Income",443),
                          ("cash_Flow_From_Operating_Activities",435)):
            self.assertIsNone(calc("RVRC.ST",dict(record,**{key:value}),period))
        self.assertIsNone(calc("RVRC.ST",record,"2026-06-30"))
        self.assertIn("adjusted_debt=None  # ICANIWILL partial-period consolidation and acquisition obligations unverified.",SOURCE)

    def test_sdiptech_reported_r12_group_ebita_cash_and_debt(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":5312,"net_Sales":5182,
                "operating_Income":900,"cash_Flow_From_Operating_Activities":773,"net_Debt":3089}
        result=calc("SDIP-B.ST",record,end)
        self.assertEqual(result["value"],1058e6)
        self.assertIn(1053e6,result["provider_ebita_variants"])
        self.assertAlmostEqual(result["fcff"],883.6e6,delta=0.01)
        self.assertEqual(result["net_debt"],3810e6)
        self.assertEqual(result["minority_book_value"],8e6)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        for key,value in (("currency","EUR"),("revenues",4877),
                          ("net_Sales",4877),("operating_Income",454)):
            self.assertIsNone(calc("SDIP-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("SDIP-B.ST",record,"2025-12-31"))
        self.assertNotIn("fcff",calc("SDIP-B.ST",dict(record,cash_Flow_From_Operating_Activities=886),end))
        self.assertNotIn("net_debt",calc("SDIP-B.ST",dict(record,net_Debt=3016),end))
        self.assertIn("('BERG-B.ST','BEIA-B.ST','ANOD-B.ST','KNOW.ST','SDIP-B.ST')",SOURCE)

    def test_hemnet_official_r12_ebita_cash_and_debt(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":1270.3,"net_Sales":1268.5,
                "operating_Income":464.0,"cash_Flow_From_Operating_Activities":415.3,"net_Debt":704.3}
        result=calc("HEM.ST",record,end)
        self.assertAlmostEqual(result["value"],544.6e6,delta=0.01)
        self.assertAlmostEqual(result["fcff"],461.716e6,delta=0.01)
        self.assertEqual(result["net_debt"],717.5e6)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertEqual(len(result["sources"]),2)
        for key,value in (("currency","EUR"),("net_Sales",1526.8),
                          ("revenues",1526.8),("operating_Income",673.8)):
            self.assertIsNone(calc("HEM.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("HEM.ST",record,"2025-12-31"))
        self.assertNotIn("fcff",calc("HEM.ST",dict(record,cash_Flow_From_Operating_Activities=598.1),end))
        self.assertNotIn("net_debt",calc("HEM.ST",dict(record,net_Debt=516.4),end))
        self.assertIn("adjusted_debt=None  # Hemnet lease investment and post-buyback capital structure unverified.",SOURCE)

    def test_electrolux_reported_r12_ebita_and_cash_flow_after_rights_issue(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        period="2026-09-30"
        record={"currency":"SEK","revenues":130143,"net_Sales":130143,
                "operating_Income":852,"cash_Flow_From_Operating_Activities":4719}
        result=calc("ELUX-B.ST",record,period)
        self.assertEqual(result["value"],2233e6)
        self.assertIn(2232e6,result["provider_ebita_variants"])
        self.assertAlmostEqual(result["fcff"],5313488000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertNotIn("fcff",calc("ELUX-B.ST",dict(record,cash_Flow_From_Operating_Activities=8430),period))
        for key,value in (("currency","EUR"),("net_Sales",131282),
                          ("revenues",131282),("operating_Income",3828)):
            self.assertIsNone(calc("ELUX-B.ST",dict(record,**{key:value}),period))
        self.assertIsNone(calc("ELUX-B.ST",record,"2026-06-30"))
        self.assertIn("adjusted_debt=None  # New JV minority and post-rights-issue capital structure not fully reconciled.",SOURCE)

    def test_engcon_r12_historical_cash_flow_reconciles_and_blocks_dcf(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":2065,"net_Sales":2065,
                "operating_Income":345,"cash_Flow_From_Operating_Activities":341}
        end="2026-09-30"
        result=calc("ENGCON-B.ST",record,end)
        # Same fiscal R12, now including reported right-of-use additions.
        self.assertAlmostEqual(result["fcff"],(341+9*(1-0.206)-(63+88-52))*1e6,delta=0.01)
        self.assertEqual(len(result["sources"]),2)
        self.assertIn("99 Mkr",result["fcff_note"])
        self.assertNotIn("value",result)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        for key,value in (("currency","EUR"),("revenues",1889),
                          ("net_Sales",1889),("operating_Income",347),
                          ("cash_Flow_From_Operating_Activities",95)):
            self.assertIsNone(calc("ENGCON-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("ENGCON-B.ST",record,"2025-12-31"))
        market_ev=load_function("verified_market_ev_ebita",ns)
        self.assertIsNone(market_ev("ENGCON-B.ST",10000e6,1,88e6,345e6))
        self.assertIn("if symbol=='ENGCON-B.ST':\n                adjusted_debt=None  # Engcon post-period financing",SOURCE)
        self.assertIn("Nya låneavtal om 37 Mkr den 22 oktober är inte automatiskt en ökning av nettoskulden.",SOURCE)

    def test_hm_fiscal_r12_official_cash_flow_and_lease_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":220845,"net_Sales":220845,
                "operating_Income":19826,"cash_Flow_From_Operating_Activities":34930}
        end="2026-08-31"
        result=calc("HM-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(19826*(1-4416/17513)+19928-246-8934)*1e6,delta=0.01)
        self.assertNotIn("value",result)
        self.assertEqual(len(result["sources"]),2)
        for key,value in (("currency","EUR"),("net_Sales",228285),
                          ("revenues",228285),("operating_Income",18395),
                          ("cash_Flow_From_Operating_Activities",31120)):
            self.assertIsNone(calc("HM-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("HM-B.ST",record,"2026-09-30"))
        self.assertIn("adjusted_debt=None  # Historical FCFF excludes new right-of-use investment.",SOURCE)

    def test_aq_group_r12_fcff_requires_matched_cash_and_scope(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":9969,"net_Sales":9823,
                "operating_Income":955,"cash_Flow_From_Operating_Activities":753}
        end="2026-09-30"
        result=calc("AQ.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(955*(1-193/948)+350-450-254)*1e6)
        self.assertNotIn("value",result)
        self.assertEqual(len(result["sources"]),1)
        self.assertEqual(calc("AQ.ST",dict(record,revenues=9823),end),result)
        for key,value in (("currency","EUR"),("net_Sales",9969),
                          ("revenues",9600),("operating_Income",900),
                          ("cash_Flow_From_Operating_Activities",631)):
            self.assertIsNone(calc("AQ.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("AQ.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("AQ.ST",10000e6,1,1000e6,1000e6))
        self.assertIn("adjusted_debt=None  # AQ Group",SOURCE)

    def test_duni_r12_fcff_requires_ifrs_period_and_cash_anchor(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":7633,"net_Sales":7586,
                "operating_Income":318,"cash_Flow_From_Operating_Activities":104}
        end="2026-09-30"
        result=calc("DUNI.ST",record,end)
        self.assertAlmostEqual(result["fcff"],(318*(1-71/209)+249-205-249)*1e6)
        self.assertNotIn("value",result)
        self.assertEqual(len(result["sources"]),2)
        self.assertIsNotNone(calc("DUNI.ST",{**record,"revenues":7586},end))
        for key,value in (("currency","EUR"),("net_Sales",7685),
                          ("revenues",7685),("operating_Income",459),
                          ("cash_Flow_From_Operating_Activities",437)):
            self.assertIsNone(calc("DUNI.ST",{**record,key:value},end))
        self.assertIsNone(calc("DUNI.ST",record,"2025-12-31"))

    def test_addnode_filing_r12_and_incomplete_ev_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":6198,"net_Sales":5983,
                "operating_Income":617,"net_Debt":2642,
                "cash_Flow_From_Operating_Activities":758}
        result=calc("ANOD-B.ST",record,end)
        self.assertEqual(result["value"],970e6)
        self.assertEqual(result["net_debt"],3211e6)
        self.assertEqual(result["minority_book_value"],0.0)
        self.assertAlmostEqual(result["fcff"],(617*(1-126/505)+473-89-234)*1e6)
        self.assertIsNone(market_ev("ANOD-B.ST",10000e6,1,3211e6,970e6,0.0))
        self.assertEqual(calc("ANOD-B.ST",{**record,"revenues":5983},end)["value"],970e6)
        self.assertNotIn("net_debt",calc("ANOD-B.ST",{**record,"net_Debt":2000},end))
        self.assertNotIn("fcff",calc("ANOD-B.ST",{**record,"cash_Flow_From_Operating_Activities":430},end))
        for key,value in (("currency","EUR"),("revenues",5793),("net_Sales",5793),("operating_Income",607)):
            self.assertIsNone(calc("ANOD-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("ANOD-B.ST",record,"2025-12-31"))

    def test_knowit_r12_impairment_cashflow_and_minority_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":5594.7,"net_Sales":5594.5,
                "operating_Income":-264.1,"net_Debt":519.2,
                "cash_Flow_From_Operating_Activities":398.1}
        end="2026-09-30"
        result=calc("KNOW.ST",record,end)
        self.assertEqual(result["value"],296.9e6)
        self.assertEqual(result["net_debt"],557e6)
        self.assertEqual(result["minority_book_value"],-5e6)
        self.assertAlmostEqual(result["fcff"],(134.9*(1-0.206)+325.8+12.6-32.7)*1e6,delta=0.01)
        self.assertIsNone(market_ev("KNOW.ST",4000e6,1,557e6,296.9e6,-5e6))
        self.assertIsNone(market_ev("KNOW.ST",4000e6,1,557e6,296.9e6))
        self.assertNotIn("fcff",calc("KNOW.ST",{**record,"cash_Flow_From_Operating_Activities":321.5},end))
        self.assertNotIn("net_debt",calc("KNOW.ST",{**record,"net_Debt":400},end))
        for key,value in (("currency","EUR"),("revenues",5798),("net_Sales",5798),("operating_Income",134.9)):
            self.assertIsNone(calc("KNOW.ST",{**record,key:value},end))
        self.assertIsNone(calc("KNOW.ST",record,"2025-12-31"))

    def test_scandi_standard_r12_filing_and_post_acquisition_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":14937,"net_Sales":14855,
                "operating_Income":707,"net_Debt":2063,
                "cash_Flow_From_Operating_Activities":897}
        result=calc("SCST.ST",record,end)
        self.assertEqual(result["value"],737e6)
        self.assertEqual(result["net_debt"],2063e6)
        self.assertAlmostEqual(result["fcff"],281976000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertIsNotNone(calc("SCST.ST",dict(record,revenues=14855),end))
        gross=calc("SCST.ST",dict(record,revenues=15216),end)
        self.assertEqual(gross["value"],737e6)
        self.assertAlmostEqual(gross["fcff"],281976000.0,delta=0.01)
        self.assertIsNone(calc("SCST.ST",dict(record,revenues=15216,net_Sales=None),end))
        self.assertIsNone(calc("SCST.ST",dict(record,revenues=15216,net_Sales=14083),end))
        # Synthetic unmapped standardized revenue: not a claimed live value.
        # The four independent public statement anchors must all agree.
        unknown=dict(record,revenues=15300)
        independent=calc("SCST.ST",unknown,end)
        self.assertEqual(independent["verified_net_sales"],14855e6)
        self.assertTrue(independent["unreconciled_provider_revenues"])
        self.assertEqual(independent["value"],737e6)
        self.assertAlmostEqual(independent["fcff"],281976000.0,delta=0.01)
        for key,value in (("net_Sales",None),("net_Sales",14083),("operating_Income",603),
                          ("net_Debt",2500),("net_Debt",None),
                          ("cash_Flow_From_Operating_Activities",363),("cash_Flow_From_Operating_Activities",None),
                          ("currency","EUR")):
            self.assertIsNone(calc("SCST.ST",dict(unknown,**{key:value}),end))
        for key,value in (("currency","EUR"),("net_Sales",14083),("operating_Income",603)):
            self.assertIsNone(calc("SCST.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("SCST.ST",record,"2025-12-31"))
        self.assertNotIn("fcff",calc("SCST.ST",dict(record,cash_Flow_From_Operating_Activities=363),end))
        self.assertNotIn("net_debt",calc("SCST.ST",dict(record,net_Debt=2500),end))
        self.assertIsNone(market_ev("SCST.ST",9000e6,1,2063e6,737e6))
        self.assertIn("adjusted_debt=None  # Glenhaven acquired after Q3; pro forma EV bridge not reconciled.",SOURCE)

    def test_academedia_r12_ifrs_ebita_and_historical_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":20939,"net_Sales":20939,
                "operating_Income":1998,"net_Debt":14605,
                "cash_Flow_From_Operating_Activities":4379}
        end="2026-09-30"
        result=calc("ACAD.ST",record,end)
        self.assertEqual(result["value"],2028e6)
        self.assertEqual(result["net_debt"],14605e6)
        self.assertAlmostEqual(result["fcff"],3854412000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        for key,value in (("currency","EUR"),("revenues",20360),("net_Sales",20360),
                          ("operating_Income",1550)):
            self.assertIsNone(calc("ACAD.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("ACAD.ST",record,"2026-06-30"))
        self.assertNotIn("fcff",calc("ACAD.ST",dict(record,cash_Flow_From_Operating_Activities=1918),end))
        self.assertNotIn("net_debt",calc("ACAD.ST",dict(record,net_Debt=2102),end))
        self.assertIsNone(market_ev("ACAD.ST",10000e6,1,14605e6,2028e6))
        self.assertIn("adjusted_debt=None  # AcadeMedia lease investment and acquisition-adjusted cash flow not reconciled.",SOURCE)

    def test_scandic_dalata_post_period_blocks_current_ev_and_reserve(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        overview=load_function("overview_verified_market_ev_ebita",ns)
        self.assertIsNone(market_ev("SHOT.ST",10000e6,1,2500e6,1000e6))
        self.assertIsNone(overview({"_cap_verified":True,"_capital_structure_verified":True},"SHOT.ST",10000e6,1,2500e6,1000e6))
        self.assertIsNone(market_ev("SHOT.ST",10000e6,1,2500e6,1000e6,80e6))
        self.assertIn("adjusted_debt=None  # Dalata post-period acquisition and IFRS 16 bridge not reconciled.",SOURCE)
        self.assertIn("Scandic: Dalata förvärvades 2 november 2026 för 500 MEUR.",SOURCE)
        self.assertIn("scandic-publishes-pro-forma-following-the-acquisition-of-dalatas-hotel-operations/",SOURCE)
        self.assertIn("if symbol=='SHOT.ST':\n        # Also prevent the annual normalized-profit reserve",SOURCE)

    def test_market_ev_rejects_unreconciled_capital_bridges(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        for symbol in ("SDIP-B.ST","ELUX-B.ST","RVRC.ST","DUNI.ST"):
            with self.subTest(symbol=symbol):
                self.assertIsNone(market_ev(symbol,10000e6,1,2500e6,1000e6))
                self.assertIsNone(market_ev(symbol,10000e6,1,2500e6,1000e6,100e6))
        self.assertAlmostEqual(market_ev("AAK.ST",10000e6,1,2500e6,1000e6),12.5)
        self.assertIn("adjusted_debt=None  # Duni: minority interests and new lease commitments not reconciled.",SOURCE)

    def test_overview_ev_gate_matches_audit_for_all_fallbacks(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("verified_market_ev_ebita",ns)
        overview=load_function("overview_verified_market_ev_ebita",ns)
        info={"_cap_verified":True,"_capital_structure_verified":True,"_operating_ev_bridge_status":"available"}
        self.assertIsNone(overview({},"AAK.ST",10000e6,1,2500e6,1000e6))
        self.assertIsNone(overview({"_cap_verified":True,"_capital_structure_verified":True},"AAK.ST",10000e6,1,2500e6,1000e6))
        for status in (None,"unavailable","not-assessed","unknown",True):
            self.assertIsNone(overview(dict(info,_operating_ev_bridge_status=status),"AAK.ST",10000e6,1,2500e6,1000e6))
        for key in info:
            for invalid in (None,False,1,"true"):
                self.assertIsNone(overview(dict(info,**{key:invalid}),"AAK.ST",10000e6,1,2500e6,1000e6))
        self.assertAlmostEqual(overview(info,"AAK.ST",10000e6,1,2500e6,1000e6),12.5)
        self.assertAlmostEqual(overview(info,"AAK.ST",10000e6,2,2500e6,1000e6),7.5)
        self.assertIsNone(overview(dict(info,_price_cross_source_conflict=True),"AAK.ST",10000e6,1,2500e6,1000e6))
        self.assertAlmostEqual(overview(dict(info,_price_cross_source_conflict=False),"AAK.ST",10000e6,1,2500e6,1000e6),12.5)
        # A verified quoted equity value is not proof of a reconciled enterprise-value bridge.
        for symbol in ("AAK.ST","HEM.ST","HM-B.ST"):
            blocked=dict(info,_operating_ev_bridge_status="unavailable")
            self.assertIsNone(overview(blocked,symbol,10000e6,1,2500e6,1000e6))
            self.assertIsNone(overview(blocked,symbol,10000e6,1,2500e6,1000e6,100e6))
        self.assertAlmostEqual(overview(dict(info,_operating_ev_bridge_status="available"),"AAK.ST",10000e6,1,2500e6,1000e6),12.5)
        self.assertIn("info=dict(info,_operating_ev_bridge_status=valuation_result.get(\'operating_ev_bridge_status\'))",SOURCE)
        for symbol in ("SDIP-B.ST","ELUX-B.ST","RVRC.ST","DUNI.ST","SCST.ST","OEM-B.ST"):
            self.assertIsNone(overview(info,symbol,10000e6,1,2500e6,1000e6))
        self.assertAlmostEqual(overview(info,"OEM-B.ST",10000e6,1,2500e6,1000e6,100e6),12.6)
        section=SOURCE.split("# EV/EBITA: Börsdata/avstämd värderingsmodell först",1)[1].split("def reported_operating_metrics",1)[0]
        assignments=[line.strip() for line in section.splitlines() if re.match(r"^\s*ev_ebita\s*=",line)]
        self.assertGreater(len(assignments),3)
        for line in assignments:
            self.assertTrue("overview_verified_market_ev_ebita(" in line or re.match(r"^ev_ebita\s*=\s*None(?:\s|$)",line),line)
        self.assertIn("ebita=ev_ebita=None",section)
        self.assertIn("ebita = None  # Only the shared dated model",SOURCE)
        self.assertNotIn("ebita = statement_value(fin, ['EBITA'])",SOURCE)
        self.assertNotIn("debt_annual-cash_annual,ebita_annual",section)
        self.assertNotIn("ebita=latest['ebita']",section)
        self.assertNotIn("ebita=_record_number(latest,('is_ebita','ebita'))",section)
        self.assertNotIn("elif not ebita_block_reason and ebita is None and fin is not None",section)
        self.assertNotIn("Independent annual-report fallback",section)
        self.assertIn("annual_ebita_selected=not ebita_block_reason",section)
        self.assertIn("period==latest_income",section)
        self.assertIn("latest_income=matched_current_annual_period((fin,),report_ccy)",section)
        self.assertIn("matched_balance=matched_current_annual_period((fin,balance),report_ccy)",section)
        self.assertIn("matched_cash=matched_current_annual_period((fin,cash),report_ccy)",section)
        self.assertIn("for period in ([latest_income] if latest_income is not None else []):",section)

    def test_hexpol_r12_reported_ebita_and_historical_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        end="2026-09-30"
        record={"currency":"SEK","revenues":19602,"net_Sales":19602,
                "operating_Income":2588,"net_Debt":3263,
                "cash_Flow_From_Operating_Activities":2595}
        result=calc("HPOL-B.ST",record,end)
        self.assertEqual(result["value"],2755e6)
        self.assertEqual(result["net_debt"],3263e6)
        self.assertAlmostEqual(result["fcff"],2085872000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        for key,value in (("currency","EUR"),("revenues",19324),("net_Sales",19324),
                          ("operating_Income",2704)):
            self.assertIsNone(calc("HPOL-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("HPOL-B.ST",record,"2025-12-31"))
        self.assertNotIn("fcff",calc("HPOL-B.ST",dict(record,cash_Flow_From_Operating_Activities=2619),end))
        self.assertNotIn("net_debt",calc("HPOL-B.ST",dict(record,net_Debt=-3263),end))
        self.assertIsNone(market_ev("HPOL-B.ST",30000e6,1,3263e6,2755e6))
        self.assertIn("adjusted_debt=None  # HEXPOL acquisition and pension bridge not fully reconciled.",SOURCE)

    def test_mips_historical_fcff_requires_same_period_and_no_ebita_proxy(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":744,"net_Sales":744,
                "operating_Income":245,"cash_Flow_From_Operating_Activities":180}
        end="2026-09-30"
        result=calc("MIPS.ST",record,end)
        self.assertAlmostEqual(result["fcff"],117530000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertNotIn("value",result)
        for key,value in (("currency","EUR"),("revenues",533),("net_Sales",533),
                          ("operating_Income",156),("cash_Flow_From_Operating_Activities",148)):
            self.assertIsNone(calc("MIPS.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("MIPS.ST",record,"2025-12-31"))
        self.assertIsNone(market_ev("MIPS.ST",10000e6,1,104e6,250e6))
        self.assertIn("adjusted_debt=None  # Mips contingent consideration",SOURCE)

    def test_attendo_r12_ifrs_ebita_and_cash_flow_not_lease_adjusted(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":19151,"net_Sales":19119,
                "operating_Income":2082,"net_Debt":15696,
                "cash_Flow_From_Operating_Activities":3081}
        end="2026-09-30"
        result=calc("ATT.ST",record,end)
        self.assertEqual(result["value"],2187e6)
        self.assertEqual(result["net_debt"],15696e6)
        self.assertAlmostEqual(result["fcff"],3435108000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertIn(2140e6,result["provider_ebita_variants"])
        self.assertEqual(calc("ATT.ST",dict(record,revenues=19119),end)["value"],2187e6)
        for key,value in (("currency","EUR"),("revenues",18991),("net_Sales",18991),
                          ("operating_Income",2036)):
            self.assertIsNone(calc("ATT.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("ATT.ST",record,"2025-12-31"))
        self.assertNotIn("fcff",calc("ATT.ST",dict(record,cash_Flow_From_Operating_Activities=1554),end))
        self.assertNotIn("net_debt",calc("ATT.ST",dict(record,net_Debt=2222),end))
        self.assertIsNone(market_ev("ATT.ST",20000e6,1,15696e6,2187e6))
        self.assertIn("adjusted_debt=None  # Attendo lease investment",SOURCE)

    def test_troax_original_eur_r12_ebita_not_adjusted_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"EUR","revenues":314.1,"net_Sales":314.1,
                "operating_Income":25.1,"net_Debt":183.5,
                "cash_Flow_From_Operating_Activities":30.6}
        end="2026-09-30"
        result=calc("TROAX.ST",record,end)
        self.assertEqual(result["value"],28.4e6)
        self.assertEqual(result["net_debt"],183.5e6)
        self.assertEqual(result["provider_ebita_variants"],(39.7e6,))
        self.assertNotIn("fcff",result)
        for key,value in (("currency","SEK"),("revenues",3141),
                          ("net_Sales",300),("operating_Income",39.7)):
            self.assertIsNone(calc("TROAX.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("TROAX.ST",record,"2025-12-31"))
        self.assertNotIn("net_debt",calc("TROAX.ST",dict(record,net_Debt=154),end))
        self.assertIsNone(market_ev("TROAX.ST",5000e6,11,183.5e6,28.4e6))
        self.assertIn("adjusted_debt=None  # Troax pro forma",SOURCE)

    def test_sobi_r12_ebita_retains_impairment_and_fcff_includes_product_rights(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":31971,"net_Sales":31971,
                "operating_Income":9078,"cash_Flow_From_Operating_Activities":7889,
                "net_Debt":14781}
        end="2026-09-30"
        result=calc("SOBI.ST",record,end)
        self.assertEqual(result["value"],12067e6)
        self.assertEqual(result["provider_ebita_variants"],(12519e6,12801e6))
        self.assertAlmostEqual(result["fcff"],6958932000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",32000),
                          ("net_Sales",32000),("operating_Income",9000)):
            self.assertIsNone(calc("SOBI.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("SOBI.ST",record,"2026-06-30"))
        self.assertNotIn("fcff",calc("SOBI.ST",dict(record,cash_Flow_From_Operating_Activities=7800),end))
        self.assertIsNone(market_ev("SOBI.ST",100000e6,1,14781e6,12067e6))
        self.assertIn("adjusted_debt=None  # Sobi acquisition",SOURCE)

    def test_xano_cash_flow_indication_uses_r12_not_total_da_as_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("xano_r12_cash_reference",ns)
        official=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":3299,"net_Sales":3299,
                "operating_Income":206,"cash_Flow_From_Operating_Activities":201}
        end="2026-09-30"
        result=calc(record,end)
        self.assertAlmostEqual(result["reported_fcf"],107000000.0,delta=0.01)
        self.assertNotIn("fcff",result)
        self.assertNotIn("value",result)
        self.assertIn("Inte FCFF",result["note"])
        self.assertIsNone(official("XANO-B.ST",record,end))
        self.assertIn("xano_cash=xano_r12_cash_reference(rec,rdate)",SOURCE)
        for key,value in (("currency","EUR"),("revenues",3402),("net_Sales",2455),
                          ("operating_Income",216),("cash_Flow_From_Operating_Activities",66)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(record,"2026-06-30"))
        self.assertIsNone(market_ev("XANO-B.ST",3000e6,1,746e6,300e6))
        self.assertIn("adjusted_debt=None  # XANO convertible debt",SOURCE)

    def test_asker_r12_ebita_excludes_adjustments_and_fcff_is_historical(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":18639,"net_Sales":18639,
                "operating_Income":1252,"cash_Flow_From_Operating_Activities":1439}
        end="2026-09-30"
        result=calc("ASKER.ST",record,end)
        self.assertEqual(result["value"],1756e6)
        self.assertEqual(result["provider_ebita_variants"],(1855e6,))
        self.assertEqual(result["verified_net_sales"],18639e6)
        self.assertAlmostEqual(result["fcff"],1152088000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("net_debt",result)
        self.assertEqual(calc("ASKER.ST",dict(record,revenues=18718),end)["value"],1756e6)
        for key,value in (("currency","EUR"),("revenues",18000),
                          ("net_Sales",18718),("operating_Income",1200)):
            self.assertIsNone(calc("ASKER.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("ASKER.ST",record,"2026-06-30"))
        self.assertNotIn("fcff",calc("ASKER.ST",dict(record,cash_Flow_From_Operating_Activities=1738),end))
        self.assertIsNone(market_ev("ASKER.ST",30000e6,1,4637e6,1756e6))
        self.assertIn("adjusted_debt=None  # Asker full acquisition",SOURCE)

    def test_nolato_reported_ebita_not_adjusted_or_net_capex(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":9583,"net_Sales":9583,
                "operating_Income":954,"cash_Flow_From_Operating_Activities":1154}
        end="2026-09-30"
        result=calc("NOLA-B.ST",record,end)
        self.assertEqual(result["value"],997e6)
        self.assertEqual(result["provider_ebita_variants"],(1005e6,))
        self.assertEqual(result["verified_net_sales"],9583e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",9600),
                          ("net_Sales",9462),("operating_Income",1024)):
            self.assertIsNone(calc("NOLA-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("NOLA-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("NOLA-B.ST",15000e6,1,1980e6,997e6))
        self.assertIn("adjusted_debt=None  # Nolato acquisition scope",SOURCE)

    def test_saab_r12_fcff_reconciles_note_11_and_does_not_infer_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":92867,"net_Sales":92867,
                "operating_Income":9920,"cash_Flow_From_Operating_Activities":21226}
        end="2026-09-30"
        result=calc("SAAB-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],12724480000.0,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],.206)
        self.assertNotIn("value",result)
        self.assertIn("ingen separat EBITA",result["fcff_note"])
        for key,value in (("currency","USD"),("revenues",93000),
                          ("net_Sales",65170),("operating_Income",6659),
                          ("cash_Flow_From_Operating_Activities",12761)):
            self.assertIsNone(calc("SAAB-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("SAAB-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("SAAB-B.ST",300000e6,1,-8679e6,10000e6))
        self.assertIn("adjusted_debt=None  # Saab customer advances",SOURCE)

    def test_momentum_r12_fcff_gross_capex_and_period_guards(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":3225,"net_Sales":3219,
                "operating_Income":305,"cash_Flow_From_Operating_Activities":420}
        end="2026-09-30"
        result=calc("MMGR-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],436375000)
        self.assertAlmostEqual(result["fcff_tax_rate"],63/280)
        self.assertNotIn("value",result)
        self.assertNotIn("net_debt",result)
        self.assertEqual(calc("MMGR-B.ST",dict(record,revenues=3219),end),result)
        for key,value in (("currency","EUR"),("revenues",3097),
                          ("net_Sales",2427),("operating_Income",279),
                          ("cash_Flow_From_Operating_Activities",347),
                          ("cash_Flow_From_Operating_Activities",None)):
            self.assertIsNone(calc("MMGR-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("MMGR-B.ST",record,"2026-06-30"))
        self.assertIn("adjusted_debt=None  # Momentum acquisition options",SOURCE)

    def test_duni_r12_acquisition_ebita_matches_filing(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":7633,"net_Sales":7586,
                "operating_Income":318}
        end="2026-09-30"
        result=calc("DUNI.ST",record,end)
        self.assertEqual(result["value"],391e6)
        self.assertEqual(result["verified_net_sales"],7586e6)
        self.assertNotIn("net_debt",result)
        self.assertNotIn("fcff",result)
        self.assertEqual(calc("DUNI.ST",dict(record,revenues=7586),end),result)
        for key,value in (("currency","EUR"),("revenues",7700),("net_Sales",7633),("operating_Income",459)):
            self.assertIsNone(calc("DUNI.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("DUNI.ST",dict(record,revenues=None,net_Sales=None),end))
        self.assertIsNone(calc("DUNI.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("DUNI.ST",10000e6,1,1000e6,391e6))
        self.assertIn("adjusted_debt=None  # Duni: minority interests",SOURCE)

    def test_salix_r12_ebita_matches_issuer_and_blocks_unreconciled_ev(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":4575,"net_Sales":4575,
                "operating_Income":398}
        end="2026-09-30"
        result=calc("SALIX.ST",record,end)
        self.assertEqual(result["value"],466e6)
        self.assertEqual(result["verified_net_sales"],4575e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        self.assertEqual(calc("SALIX.ST",dict(record,revenues=None),end),result)
        for key,value in (("currency","EUR"),("revenues",4550),
                          ("net_Sales",3600),("operating_Income",466)):
            self.assertIsNone(calc("SALIX.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("SALIX.ST",dict(record,revenues=None,net_Sales=None),end))
        self.assertIsNone(calc("SALIX.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("SALIX.ST",10000e6,1,1000e6,466e6))
        self.assertIn("adjusted_debt=None  # Salix standalone capital structure",SOURCE)

    def test_momentum_r12_ebita_matches_issuer_and_blocks_unreconciled_ev(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":3219,"net_Sales":3219,
                "operating_Income":305}
        end="2026-09-30"
        result=calc("MMGR-B.ST",record,end)
        self.assertEqual(result["value"],366e6)
        self.assertEqual(result["verified_net_sales"],3219e6)
        self.assertEqual(calc("MMGR-B.ST",dict(record,revenues=3225),end),result)
        self.assertIsNone(calc("MMGR-B.ST",dict(record,revenues=3240),end))
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",3097),
                          ("net_Sales",2427),("operating_Income",279)):
            self.assertIsNone(calc("MMGR-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("MMGR-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("MMGR-B.ST",10000e6,1,678e6,366e6))
        self.assertIn("adjusted_debt=None  # Momentum acquisition options",SOURCE)

    def test_softronic_r12_filing_ebita_and_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":980.6,"net_Sales":978.3,
                "operating_Income":92.1,"cash_Flow_From_Operating_Activities":93.9}
        result=calc("SOF-B.ST",record,"2026-09-30")
        self.assertAlmostEqual(result["value"],97.7e6,delta=0.01)
        self.assertAlmostEqual(result["fcff"],84.0274e6,delta=0.01)
        self.assertNotIn("net_debt",result)
        self.assertIsNotNone(calc("SOF-B.ST",{**record,"revenues":978.3},"2026-09-30"))
        for key,value in (("currency","EUR"),("revenues",960),
                          ("net_Sales",915.8),("operating_Income",83.3),
                          ("operating_Income",None)):
            self.assertIsNone(calc("SOF-B.ST",{**record,key:value},"2026-09-30"))
        for ocf in (None,85.2):
            self.assertNotIn("fcff",calc("SOF-B.ST",{**record,"cash_Flow_From_Operating_Activities":ocf},"2026-09-30"))
        self.assertIsNone(calc("SOF-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("SOF-B.ST",1e9,1,-6.6e6,97.7e6))
        self.assertIn("adjusted_debt=None  # Softronic",SOURCE)

    def test_husqvarna_r12_fcff_matches_ifrs_cash_and_excludes_finance(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":44785,"net_Sales":44785,
                "operating_Income":2140,"cash_Flow_From_Operating_Activities":4046}
        result=calc("HUSQ-B.ST",record,"2026-09-30")
        self.assertAlmostEqual(result["fcff"],2736.16e6,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertNotEqual(result["fcff"],2888e6)
        self.assertNotIn("value",result)
        for key,value in (("currency","EUR"),("revenues",46613),
                          ("net_Sales",37356),("operating_Income",2580),
                          ("cash_Flow_From_Operating_Activities",5605),
                          ("cash_Flow_From_Operating_Activities",None)):
            self.assertIsNone(calc("HUSQ-B.ST",{**record,key:value},"2026-09-30"))
        self.assertIsNone(calc("HUSQ-B.ST",record,"2026-06-30"))

    def test_husqvarna_r12_ebita_excludes_impairment_and_tangible_depreciation(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":44785,"net_Sales":44785,
                "operating_Income":2140}
        result=calc("HUSQ-B.ST",record,"2026-09-30")
        self.assertEqual(result["value"],3217e6)
        self.assertNotIn("fcff",result)
        self.assertNotEqual(result["value"],(2140+1077+77)*1e6)
        for key,value in (("currency","EUR"),("revenues",46613),
                          ("net_Sales",37356),("operating_Income",2580),
                          ("operating_Income",None)):
            self.assertIsNone(calc("HUSQ-B.ST",{**record,key:value},"2026-09-30"))
        self.assertIsNone(calc("HUSQ-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("HUSQ-B.ST",25e9,1,9.4e9,3217e6))
        self.assertIn("adjusted_debt=None  # Class capitalization",SOURCE)

    def test_betsson_r12_eur_ebita_from_separate_amortisation(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"EUR","revenues":1226.0,"net_Sales":1226.0,
                "operating_Income":175.5}
        result=calc("BETS-B.ST",record,"2026-09-30")
        self.assertAlmostEqual(result["value"],229.7e6,delta=0.01)
        self.assertNotIn("fcff",result)
        for key,value in (("currency","SEK"),("revenues",12260),
                          ("net_Sales",1197),("operating_Income",253.1),
                          ("operating_Income",None)):
            self.assertIsNone(calc("BETS-B.ST",{**record,key:value},"2026-09-30"))
        self.assertIsNone(calc("BETS-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("BETS-B.ST",12e9,11,-98.3e6,229.7e6))
        self.assertIn("adjusted_debt=None  # Betsson",SOURCE)

    def test_betsson_independent_r12_cash_flow_eur(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        record={"currency":"EUR","revenues":1226.0,"net_Sales":1226.0,
                "operating_Income":175.5,"cash_Flow_From_Operating_Activities":196.3}
        result=calc("BETS-B.ST",record,"2026-09-30")
        self.assertAlmostEqual(result["fcff"],135898011.1870727,delta=0.01)
        self.assertAlmostEqual(result["fcff_tax_rate"],41.9/160.9)
        self.assertNotIn("value",result)
        self.assertIn("historisk",result["fcff_note"])
        for key,value in (("currency","SEK"),("revenues",12260),
                          ("net_Sales",1197),("operating_Income",253.1),
                          ("cash_Flow_From_Operating_Activities",215.6),
                          ("cash_Flow_From_Operating_Activities",None)):
            self.assertIsNone(calc("BETS-B.ST",{**record,key:value},"2026-09-30"))
        self.assertIsNone(calc("BETS-B.ST",record,"2026-06-30"))
        self.assertIn("adjusted_debt=None  # Betsson",SOURCE)

    def test_new_wave_r12_filing_cash_flow_not_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":10855,"net_Sales":10745,
                "operating_Income":1281,"cash_Flow_From_Operating_Activities":964}
        result=calc("NEWA-B.ST",record,"2026-09-30")
        self.assertAlmostEqual(result["fcff"],338.366e6,delta=0.01)
        self.assertNotIn("value",result)
        self.assertNotIn("ebita",result)
        for key,value in (("currency","EUR"),("revenues",10000),("net_Sales",10000),
                          ("operating_Income",1200),("cash_Flow_From_Operating_Activities",900),
                          ("cash_Flow_From_Operating_Activities",None)):
            self.assertIsNone(calc("NEWA-B.ST",{**record,key:value},"2026-09-30"))
        self.assertIsNone(calc("NEWA-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("NEWA-B.ST",10e9,1,3e9,1e9))
        self.assertIn("adjusted_debt=None  # New Wave",SOURCE)

    def test_clas_ohlson_july_r12_reported_ebita_and_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":12978.0,"net_Sales":12977.9,
                "operating_Income":1642.4,"cash_Flow_From_Operating_Activities":2313.4}
        end="2026-07-31"
        result=calc("CLAS-B.ST",record,end)
        self.assertEqual(result["value"],1662.5e6)
        self.assertAlmostEqual(result["fcff"],2031.5214e6,delta=0.01)
        self.assertNotIn("fcff",calc("CLAS-B.ST",{**record,"cash_Flow_From_Operating_Activities":2000},end))
        for key,value in (("currency","EUR"),("revenues",12514),
                          ("net_Sales",12514),("operating_Income",1527.1)):
            self.assertIsNone(calc("CLAS-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("CLAS-B.ST",record,"2026-10-31"))
        self.assertIsNone(market_ev("CLAS-B.ST",10000e6,1,-336.5e6,1662.5e6))
        self.assertIn("adjusted_debt=None  # Clas Ohlson:",SOURCE)

    def test_clas_ohlson_october_r12_reported_ebita_and_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":13496.2,"net_Sales":13496.2,
                "operating_Income":1748.2,"cash_Flow_From_Operating_Activities":2312.6}
        end="2026-10-31"
        result=calc("CLAS-B.ST",record,end)
        self.assertEqual(result["value"],1770.7e6)
        self.assertAlmostEqual(result["fcff"],1883.863e6,delta=0.01)
        self.assertTrue(result["fcff_independent_of_ebita"])
        self.assertIn("clas-ohlson-delarsrapport-q2-202627.pdf",result["sources"][0])
        self.assertNotIn("fcff",calc("CLAS-B.ST",{**record,"cash_Flow_From_Operating_Activities":2313.4},end))
        for key,value in (("currency","EUR"),("revenues",12977.9),
                          ("net_Sales",12977.9),("operating_Income",1642.4)):
            self.assertIsNone(calc("CLAS-B.ST",{**record,key:value},end))
        self.assertEqual(calc("CLAS-B.ST",{**record,"revenues":13495.5},end)["value"],1770.7e6)
        self.assertIsNone(calc("CLAS-B.ST",{**record,"revenues":13495.5,"net_Sales":None},end))
        self.assertIsNone(calc("CLAS-B.ST",record,"2026-07-31"))
        self.assertIsNone(market_ev("CLAS-B.ST",10000e6,1,430.7e6,1770.7e6))

    def test_elekta_fiscal_r12_separate_amortization_and_cash_flow(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":16898,"net_Sales":16898,
                "operating_Income":631,"cash_Flow_From_Operating_Activities":2239}
        end="2026-10-31"
        result=calc("EKTA-B.ST",record,end)
        self.assertEqual(result["value"],1498e6)
        self.assertAlmostEqual(result["fcff"],1444.096e6,delta=0.01)
        self.assertNotIn("fcff",calc("EKTA-B.ST",{**record,"cash_Flow_From_Operating_Activities":2000},end))
        for key,value in (("currency","EUR"),("revenues",16718),
                          ("net_Sales",16718),("operating_Income",2410)):
            self.assertIsNone(calc("EKTA-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("EKTA-B.ST",record,"2026-09-30"))
        self.assertIsNone(market_ev("EKTA-B.ST",10000e6,1,4938e6,1498e6))
        self.assertIn("adjusted_debt=None  # Elekta:",SOURCE)

    def test_elanders_r12_filing_and_incomplete_ev_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":11883,"net_Sales":11790,
                "operating_Income":658,"cash_Flow_From_Operating_Activities":1254}
        end="2026-09-30"
        result=calc("ELAN-B.ST",record,end)
        self.assertEqual(result["value"],741e6)
        self.assertEqual(result["provider_ebita_variants"],(830e6,))
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        self.assertEqual(calc("ELAN-B.ST",dict(record,revenues=11790),end),result)
        for key,value in (("currency","EUR"),("revenues",12201),
                          ("net_Sales",8737),("operating_Income",741)):
            self.assertIsNone(calc("ELAN-B.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("ELAN-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("ELAN-B.ST",10000e6,1,7895e6,741e6))
        self.assertIn("adjusted_debt=None  # Elanders:",SOURCE)

    def test_bhg_r12_filing_and_incomplete_ev_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":11249.0,"net_Sales":11209.7,
                "operating_Income":399.6,"cash_Flow_From_Operating_Activities":750.7}
        end="2026-09-30"
        result=calc("BHG.ST",record,end)
        self.assertAlmostEqual(result["value"],489.7e6)
        self.assertEqual(result["provider_ebita_variants"],(459e6,))
        self.assertAlmostEqual(result["fcff"],549.4824e6,delta=0.01)  # SEK; tolerate binary floating-point representation
        self.assertEqual(calc("BHG.ST",{**record,"revenues":11209.7},end),result)
        self.assertNotIn("fcff",calc("BHG.ST",{**record,"cash_Flow_From_Operating_Activities":700},end))
        for key,value in (("currency","EUR"),("revenues",10666.4),
                          ("net_Sales",8172.5),("operating_Income",459)):
            self.assertIsNone(calc("BHG.ST",{**record,key:value},end))
        self.assertIsNone(calc("BHG.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("BHG.ST",10000e6,1,1606.3e6,489.7e6,234.6e6))
        self.assertIn("adjusted_debt=None  # BHG:",SOURCE)

    def test_pe_requires_matched_report_currency_and_newest_annual_eps(self):
        ns={"pd":pd,"math":math,"re":re,"fx_rate":lambda source,dest: 1.0 if source==dest else 10.0}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        record={"currency":"EUR","earnings_Per_Share":-2,"report_End_Date":"2026-09-30"}
        ns["borsapi_r12_records"]=lambda symbol,key: [record]
        r12=load_function("borsapi_r12_eps",ns)
        today="2026-12-05"
        self.assertEqual(r12("TEST.ST","key","SEK","EUR",today),-20)
        self.assertIsNone(r12("TEST.ST","key","SEK","SEK",today))
        self.assertIsNone(r12("TEST.ST","key","SEK",None,today))
        self.assertIsNone(r12("TEST.ST","key",None,"EUR",today))
        for bad in (None,"2026-03-31","2026-12-31","invalid"):
            record["report_End_Date"]=bad
            self.assertIsNone(r12("TEST.ST","key","SEK","EUR",today))
        record["report_End_Date"]="2026-09-30"
        record["earnings_Per_Share"]=0
        self.assertEqual(r12("TEST.ST","key","SEK","EUR",today),0)
        self.assertIn("r12_eps=None if valuation_result.get('r12_integrity_block')",SOURCE)
        self.assertIn("bd_overview=[] if valuation_result.get('r12_integrity_block')",SOURCE)
        self.assertIn("elif not valuation_result.get('r12_integrity_block') and bd_overview:",SOURCE)
        self.assertNotIn("bd_kpis,bd_kpi_error=borsapi_debt_ebitda_map",SOURCE)
        annual=load_function("matched_latest_annual_eps",ns)
        f=pd.DataFrame([[4.0,-2.0],[5.0,3.0]],index=["Diluted EPS","Basic EPS"],columns=pd.to_datetime(["2024-12-31","2025-12-31"]))
        self.assertEqual(annual(f,"EUR","SEK","2026-12-02"),(-20,"2025-12-31"))
        f.iloc[0,1]=0
        self.assertEqual(annual(f,"EUR","SEK","2026-12-02"),(0,"2025-12-31"))
        f.iloc[:,1]=float("nan")
        self.assertIsNone(annual(f,"EUR","SEK","2026-12-02"))
        self.assertIsNone(annual(f.iloc[:,:1],"EUR","SEK","2026-12-02"))
        self.assertIsNone(annual(f,"EUR","SEK","2025-12-01"))

    def test_overview_rejects_rejected_current_ebita_across_reserves(self):
        block=load_function("overview_ebita_block_reason",{})
        self.assertIn("IFRS 5",block("CYNCA.ST",{}))
        self.assertIn("Motstridiga",block("TEST.ST",{"missing":[
            "R12: EBITA i Börsdata och avstämd bolagsrapport motsäger varandra; EBITA spärrad."]}))
        self.assertIn("Motstridiga",block("TEST.ST",{"r12_ebita_conflict":True}))
        self.assertIn("Motstridiga",block("TEST.ST",{"missing":[
            "R12: Börsdatas EBITA avviker från EBIT plus separat immateriell amortering; definitionen måste avstämmas."]}))
        self.assertIn("Motstridiga",block("TEST.ST",{"missing":[
            "R12: motsägande EBITA-underlag utan avstämd definition; EBITA spärrad."]}))
        self.assertIsNone(block("TEST.ST",{"r12_ebita_conflict":False}))
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        evidence=load_function("overview_matched_r12_ebita",ns)
        self.assertEqual(evidence({"r12_ebita_conflict":True,"r12_ebita_evidence":{
            "value":123e6,"period":"2026-09-30","currency":"SEK","source":"Börsdata Pro+"}},
            "SEK","2026-09-30","2026-12-05"),{})
        self.assertIn("out['r12_ebita_conflict']=True",SOURCE)
        self.assertIn("R12-period",block("TEST.ST",{"r12_integrity_block":True}))
        self.assertIsNone(block("TEST.ST",{"missing":["R12: separat EBITA saknas."]}))
        self.assertIsNone(block("TEST.ST",{"r12_integrity_block":False}))
        self.assertNotIn("direct_ebita=bd_field(record,'ebita')",SOURCE)
        self.assertIn("r12_evidence=overview_matched_r12_ebita(valuation_result,report_ccy,bd_overview_period)",SOURCE)
        self.assertIn("if not ebita_block_reason and r12_evidence:",SOURCE)
        self.assertIn("annual_ebita_selected=not ebita_block_reason",SOURCE)
        self.assertIn("if ebita_block_reason:\n    ebita=ev_ebita=None",SOURCE)

    def test_overview_fixed_report_requires_current_matching_currency(self):
        calc=load_function("overview_current_report",{"pd":pd})
        today="2026-12-03"
        self.assertTrue(calc("SEK","SEK","2026-09-30",today))
        self.assertTrue(calc("USD","USD","2026-09-30",today))
        for args in (("SEK","EUR","2026-09-30"),(None,"SEK","2026-09-30"),
                     ("SEK","SEK",None),("SEK","SEK","bad date"),
                     ("SEK","SEK","2026-12-04"),("SEK","SEK","2025-12-31")):
            self.assertFalse(calc(*args,today),args)
        self.assertIn("overview_current_report(report_ccy,'SEK',report_period)",SOURCE)
        self.assertIn("overview_current_report(report_ccy,'SEK','2026-09-30')",SOURCE)
        self.assertIn("if bd_overview and ticker!='WBGR-B.ST' and overview_current_report(",SOURCE)
        self.assertIn("model_currency==report_ccy and report_ccy and valuation_operating_period and valuation_debt is not None",SOURCE)

    def test_overview_r12_ebita_requires_shared_current_evidence(self):
        ns={"pd":pd,"math":math}
        load_function("numeric",ns)
        calc=load_function("overview_matched_r12_ebita",ns)
        evidence={"value":123e6,"period":"2026-09-30","currency":"SEK",
                  "net_debt":None,"source":"Bolagsrapport (avstämd)"}
        result={"r12_ebita_evidence":evidence}
        today="2026-12-03"
        self.assertEqual(calc(result,"SEK","2026-09-30",today),evidence)
        self.assertEqual(calc(result,"EUR","2026-09-30",today),{})
        self.assertEqual(calc(result,"SEK","2026-06-30",today),{})
        self.assertEqual(calc(result,"SEK",None,today),{})
        self.assertEqual(calc(result,"SEK","2026-09-30","2027-05-01"),{})
        self.assertEqual(calc(result,"SEK","2026-09-30","2026-09-29"),{})
        self.assertEqual(calc({**result,"r12_integrity_block":True},"SEK","2026-09-30",today),{})
        self.assertEqual(calc({},"SEK","2026-09-30",today),{})
        for change in ({"source":None},{"value":None},{"value":float("inf")}):
            self.assertEqual(calc({"r12_ebita_evidence":{**evidence,**change}},"SEK","2026-09-30",today),{})
        self.assertIn("ev_ebita_source=r12_evidence['source']+' R12 '+bd_overview_period",SOURCE)
        self.assertIn("if valuation_result.get('report_currency')!=report_ccy or not report_ccy or not valuation_operating_period:",SOURCE)

    def test_cynca_continuing_cash_reference_is_not_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        reference=load_function("cynca_continuing_cash_reference",ns)
        fcff=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":2255,"net_Sales":2255,
                "operating_Income":-33,"cash_Flow_From_Operating_Activities":125}
        end="2026-09-30"
        result=reference(record,end)
        self.assertTrue(result["continuing_scope_verified"])
        self.assertEqual(result["reported_fcf"],11e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("value",result)
        self.assertIsNone(fcff("CYNCA.ST",record,end))
        for key,value in (("currency","EUR"),("revenues",2597),
                          ("net_Sales",2597),("operating_Income",89),
                          ("cash_Flow_From_Operating_Activities",379)):
            self.assertIsNone(reference({**record,key:value},end))
        self.assertIsNone(reference(record,"2026-06-30"))
        self.assertIsNone(market_ev("CYNCA.ST",2e9,1,479e6,89e6))
        self.assertIn("adjusted_debt=None  # Cynca IFRS 5",SOURCE)
        self.assertIn("out.pop('r12_ebita_evidence',None)",SOURCE)

    def test_lindab_r12_cash_flow_and_mixed_amortization_guard(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":12797,"net_Sales":12680,
                "operating_Income":786,"cash_Flow_From_Operating_Activities":1076}
        end="2026-09-30"
        result=calc("LIAB.ST",record,end)
        self.assertAlmostEqual(result["fcff"],910.83e6,delta=0.01)
        self.assertNotIn("value",result)
        self.assertEqual(calc("LIAB.ST",dict(record,revenues=12680),end),result)
        for key,value in (("currency","EUR"),("revenues",14000),
                          ("net_Sales",14000),("operating_Income",892),
                          ("cash_Flow_From_Operating_Activities",1100)):
            self.assertIsNone(calc("LIAB.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("LIAB.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("LIAB.ST",10000e6,1,4459e6,830e6))
        self.assertNotIn("earnings=830e6",SOURCE)
        self.assertNotIn("'LIAB.ST':(830e6",SOURCE)
        self.assertIn("adjusted_debt=None  # Lindab:",SOURCE)
        self.assertIn("annual_ebita_selected and ev_ebita is None",SOURCE)

    def test_ericsson_r12_cash_flow_net_interest_receipt_and_capex(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":230785,"net_Sales":230785,
                "operating_Income":27387,"cash_Flow_From_Operating_Activities":32312}
        end="2026-09-30"
        result=calc("ERIC-B.ST",record,end)
        self.assertAlmostEqual(result["fcff"],27126.362e6,delta=0.01)
        self.assertNotIn("value",result)
        for key,value in (("currency","USD"),("revenues",236681),
                          ("net_Sales",236681),("operating_Income",28893),
                          ("cash_Flow_From_Operating_Activities",32954)):
            self.assertIsNone(calc("ERIC-B.ST",{**record,key:value},end))
        self.assertIsNone(calc("ERIC-B.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("ERIC-B.ST",300e9,1,-60e9,28893e6))
        self.assertIn("adjusted_debt=None  # Ericsson:",SOURCE)

    def test_systemair_r12_cash_reference_uses_latest_comparatives_not_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("systemair_r12_cash_reference",ns)
        fcff=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":12690,"net_Sales":12690,
                "operating_Income":1177,"cash_Flow_From_Operating_Activities":1128}
        end="2026-07-31"
        result=calc(record,end)
        self.assertEqual(result["cash_reference"],222e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("value",result)
        self.assertIsNone(fcff("SYSR.ST",record,end))
        self.assertEqual(calc(dict(record,revenues=12925),end),result)
        for key,value in (("currency","EUR"),("revenues",14000),
                          ("net_Sales",12503),("operating_Income",1134),
                          ("cash_Flow_From_Operating_Activities",1163),
                          ("cash_Flow_From_Operating_Activities",1125.7)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(dict(record,revenues=12925,net_Sales=None),end))
        self.assertIsNone(calc(record,"2026-04-30"))
        self.assertIn("if symbol=='SYSR.ST' and rfcff is None:",SOURCE)

    def test_storytel_historical_cash_and_enterprise_bridge(self):
        ns={"math":math,"pd":pd,"re":re}
        for name in ("numeric","bd_field","storytel_r12_cash_reference","verified_market_ev_ebita"):
            load_function(name,ns)
        calc=ns["storytel_r12_cash_reference"]
        record={"currency":"SEK","revenues":4326.8,"net_Sales":4326.8,
                "operating_Income":516.0,"cash_Flow_From_Operating_Activities":800.5}
        end="2026-09-30"
        result=calc(record,end)
        self.assertAlmostEqual(result["cash_reference"],586.7e6,places=3)
        self.assertNotIn("fcff",result)
        self.assertEqual(calc(dict(record,revenues=4361.5),end),result)
        self.assertIsNone(calc(dict(record,revenues=4361.5,net_Sales=None),end))
        for key,value in (("currency","EUR"),("revenues",4400),("net_Sales",4361.5),
                          ("operating_Income",840.4),("cash_Flow_From_Operating_Activities",767.8)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(record,"2026-06-30"))
        self.assertIsNone(ns["verified_market_ev_ebita"]("STORY-B.ST",1e9,1,-131.7e6,516e6))
        self.assertIn("if symbol=='STORY-B.ST' and rfcff is None:",SOURCE)
        self.assertIn("adjusted_debt=None  # Q3 pp. 17–20: 105.8m NCI",SOURCE)

    def test_fenix_r12_cash_reference_is_eur_and_not_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("fenix_r12_cash_reference",ns)
        fcff=load_function("official_r12_fcff",ns)
        record={"currency":"EUR","revenues":708.7,"net_Sales":708.7,
                "operating_Income":31.6,"cash_Flow_From_Operating_Activities":64.0}
        end="2026-09-30"
        result=calc(record,end)
        self.assertAlmostEqual(result["cash_reference"],42.1e6,places=3)
        self.assertNotIn("fcff",result)
        self.assertIsNone(fcff("FOI-B.ST",record,end))
        self.assertEqual(calc(dict(record,revenues=719.8),end),result)
        self.assertIsNone(calc(dict(record,revenues=719.8,net_Sales=None),end))
        for key,value in (("currency","SEK"),("revenues",730),
                          ("net_Sales",719.8),("operating_Income",28.6),
                          ("cash_Flow_From_Operating_Activities",57.8)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(record,"2026-06-30"))
        self.assertIn("if symbol=='FOI-B.ST' and rfcff is None:",SOURCE)

    def test_karnov_r12_cash_reference_excludes_financial_and_divestment_flows(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("karnov_r12_cash_reference",ns)
        record={"currency":"SEK","revenues":2549.0,"net_Sales":2549.0,
                "operating_Income":1161.1,"cash_Flow_From_Operating_Activities":414.2}
        end="2026-09-30"
        result=calc(record,end)
        self.assertAlmostEqual(result["cash_reference"],206.3e6,places=3)
        self.assertNotIn("fcff",result)
        for key,value in (("currency","EUR"),("revenues",2640.9),
                          ("net_Sales",1884.1),("operating_Income",265.4),
                          ("cash_Flow_From_Operating_Activities",339.3)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(record,"2026-06-30"))
        market=load_function("verified_market_ev_ebita",ns)
        self.assertIsNone(market("KAR.ST",1e9,1,1e8,1e8))
        reason=load_function("overview_ebita_block_reason",ns)
        self.assertIsNotNone(reason("KAR.ST",{}))

    def test_nolato_r12_net_investment_reference_not_fcff(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("nolato_r12_cash_reference",ns)
        fcff=load_function("official_r12_fcff",ns)
        record={"currency":"SEK","revenues":9583,"net_Sales":9583,
                "operating_Income":954,"cash_Flow_From_Operating_Activities":1154}
        end="2026-09-30"
        result=calc(record,end)
        self.assertEqual(result["cash_reference"],491e6)
        self.assertNotIn("fcff",result)
        self.assertIsNone(fcff("NOLA-B.ST",record,end))
        for key,value in (("currency","EUR"),("revenues",9462),
                          ("net_Sales",7311),("operating_Income",997),
                          ("cash_Flow_From_Operating_Activities",844),
                          ("cash_Flow_From_Operating_Activities",1253)):
            self.assertIsNone(calc(dict(record,**{key:value}),end))
        self.assertIsNone(calc(record,"2026-06-30"))
        self.assertIsNone(calc(dict(record,revenues=None,net_Sales=None),end))
        self.assertIn("if symbol=='NOLA-B.ST' and rfcff is None:",SOURCE)

    def test_mycronic_r12_filing_fcff_is_historical_not_ebita(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":9297,"net_Sales":9297,
                "operating_Income":2587,"cash_Flow_From_Operating_Activities":2412}
        end="2026-09-30"
        result=calc("MYCR.ST",record,end)
        self.assertAlmostEqual(result["fcff"],1922.078e6,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertEqual(len(result["sources"]),2)
        self.assertNotIn("value",result)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",7938),
                          ("net_Sales",7938),("operating_Income",2710),
                          ("cash_Flow_From_Operating_Activities",1407)):
            self.assertIsNone(calc("MYCR.ST",dict(record,**{key:value}),end))
        self.assertIsNone(calc("MYCR.ST",record,"2026-06-30"))
        self.assertIsNone(market_ev("MYCR.ST",40e9,1,-2856e6,2710e6))
        self.assertIn("adjusted_debt=None  # Mycronic:",SOURCE)

    def test_stg_filing_fcff_is_historical_and_requires_dkk_anchors(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("official_r12_fcff",ns)
        market_ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"DKK","revenues":8970.7,"net_Sales":8970.7,
                "operating_Income":1172.0,"cash_Flow_From_Operating_Activities":1112.2}
        end="2026-09-30"
        result=calc("STG.CO",record,end)
        self.assertAlmostEqual(result["fcff"],1313.368e6,delta=0.01)
        self.assertEqual(result["fcff_tax_rate"],0.206)
        self.assertEqual(len(result["sources"]),2)
        self.assertNotIn("value",result)
        self.assertNotIn("net_debt",result)
        self.assertIn("1 641,9 MDKK R12",result["fcff_note"])
        self.assertIn("inte ren EBITA eller modellinput",result["fcff_note"])
        self.assertIsNotNone(calc("STG.CO",dict(record,revenues=9107.0),end))
        for key,value in (("currency","SEK"),("revenues",6627.4),
                          ("net_Sales",6627.4),("operating_Income",1064.1),
                          ("cash_Flow_From_Operating_Activities",907.3),
                          ("cash_Flow_From_Operating_Activities",None)):
            self.assertIsNone(calc("STG.CO",dict(record,**{key:value}),end))
        self.assertIsNone(calc("STG.CO",record,"2026-06-30"))
        self.assertIsNone(market_ev("STG.CO",6e9,1,5065e6,1300e6))
        self.assertIn("adjusted_debt=None  # Post-period disposal, financial debt and normalized FCFF bridge unresolved.",SOURCE)

    def test_r12_unit_checks_do_not_require_annual_statements(self):
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        block=next(n for n in ast.walk(engine) if isinstance(n,ast.If) and
                   isinstance(n.test,ast.BoolOp) and
                   any(isinstance(c,ast.Constant) and c.value=="EBITA överstiger omsättning; kontrollera enheter"
                       for c in ast.walk(n)) and
                   any(isinstance(c,ast.Assign) and any(isinstance(t,ast.Name) and t.id=="sales" for t in c.targets)
                       for c in n.body if isinstance(c,ast.Assign)))
        code=compile(ast.Module(body=[block],type_ignores=[]),"app.py","exec")
        def run(symbol="TEST.ST",earnings=120,fcff=150,sales=100,r12=True):
            scope={"symbol":symbol,"earnings":earnings,"fcff":fcff,"r12_sales":sales,
                   "r12_used":r12,"common":[],"audit":[]}
            exec(code,scope)
            return scope["audit"]
        self.assertEqual(len(run()),2)
        self.assertEqual(len(run(symbol="VOLO.ST")),2)
        self.assertEqual(len(run(earnings=50,fcff=30)),0)
        self.assertEqual(len(run(sales=None)),1)
        self.assertEqual(len(run(r12=False)),0)

    def test_ncc_issuer_reference_is_scoped_dated_and_not_model_evidence(self):
        ns={"pd":pd}
        load_function("overview_current_report",ns)
        ref=load_function("overview_ncc_issuer_reference",ns)
        info={"financialCurrency":"SEK","_avanza_snapshot":{"verified":True,"currency":"SEK"}}
        result=ref("NCC-B.ST",info,"2026-12-07")
        self.assertEqual(result["value"],-258e6)
        self.assertEqual(result["period"],"2026-09-30")
        self.assertEqual(result["currency"],"SEK")
        self.assertIn("IFRS 5",result["scope"])
        self.assertIn("ncc-interim-report-q3-2026.pdf",result["source"])
        self.assertEqual(set(result),{"value","period","currency","scope","source"})
        for date in ("2026-11-02","2027-04-01","bad"):
            self.assertIsNone(ref("NCC-B.ST",info,date))
        self.assertIsNone(ref("NCC-A.ST",info,"2026-12-07"))
        self.assertIsNone(ref("NCC-B.ST",dict(info,financialCurrency="EUR"),"2026-12-07"))
        for snapshot in ({},{"verified":1,"currency":"SEK"},{"verified":True,"currency":"EUR"}):
            self.assertIsNone(ref("NCC-B.ST",dict(info,_avanza_snapshot=snapshot),"2026-12-07"))
        self.assertIn("Separat bolagsrapportsreferens (ej modellunderlag)",SOURCE)
        engine=next(n for n in TREE.body if isinstance(n,ast.FunctionDef) and n.name=="valuation_engine")
        self.assertNotIn("overview_ncc_issuer_reference",ast.unparse(engine))

    def test_ncc_ifrs5_ebita_requires_continuing_scope(self):
        ns={"math":math,"pd":pd,"re":re}
        load_function("numeric",ns)
        load_function("bd_field",ns)
        calc=load_function("abb_r12_ebita",ns)
        ev=load_function("verified_market_ev_ebita",ns)
        record={"currency":"SEK","revenues":41613,"net_Sales":41613,
                "operating_Income":-395}
        end="2026-09-30"
        result=calc("NCC-B.ST",record,end)
        self.assertEqual(result["value"],-258e6)
        self.assertNotIn("fcff",result)
        self.assertNotIn("net_debt",result)
        for key,value in (("currency","EUR"),("revenues",54139),
                          ("net_Sales",54139),("operating_Income",553),
                          ("operating_Income",973)):
            self.assertIsNone(calc("NCC-B.ST",dict(record,**{key:value}),end))
        group=dict(record,revenues=54139,net_Sales=54139,operating_Income=553,
                   cash_Flow_From_Operating_Activities=2395)
        restated=calc("NCC-B.ST",group,end)
        self.assertEqual(restated["value"],-258e6)
        self.assertEqual(restated["restated_sales"],41613e6)
        self.assertEqual(restated["restated_ebit"],-395e6)
        self.assertNotIn("fcff",restated)
        self.assertNotIn("net_debt",restated)
        for key,value in (("cash_Flow_From_Operating_Activities",None),
                          ("cash_Flow_From_Operating_Activities",2400),
                          ("net_Sales",41613),("operating_Income",1921),
                          ("operating_Income",-395),("currency","EUR")):
            self.assertIsNone(calc("NCC-B.ST",dict(group,**{key:value}),end))
        self.assertIsNone(calc("NCC-B.ST",group,"2026-06-30"))
        self.assertIsNone(calc("NCC-B.ST",record,"2026-06-30"))
        self.assertIsNone(ev("NCC-B.ST",20e9,1,1552e6,1000e6))
        self.assertIn("Neither primary nor reserve flow components may be mixed with continuing EBIT.",SOURCE)
        self.assertIn("No blended",SOURCE)

    def test_emission(self):
        calc = load_function("emission_adjustment", {})
        result = calc(100, 200, 10, 20, 500, 1000)
        self.assertEqual(result["Totalt antal aktier"], 120)
        self.assertEqual(result["Justerad nettoskuld"], 320)
        self.assertEqual(result["TERP"], 10)

if __name__ == "__main__":
    unittest.main()
