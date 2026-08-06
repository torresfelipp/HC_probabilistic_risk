import numpy as np
import pandas as pd
import cmath
import math
import random
import comtypes.client
import os
from collections import namedtuple
import time

#########################################
def configure_solver(dss_engine, mode, algorithm, max_iter, control):
    dss_engine.Text.Command=f"Set mode={mode}"
    dss_engine.Text.Command=f"Set algorithm={algorithm}"
    dss_engine.Text.Command=f"Set maxiterations={max_iter}"
    dss_engine.Text.Command=f"Set controlmode={control}"

def load_and_solve(dss_file, solver_params):
    
    script_dir= os.path.dirname(os.path.abspath(__file__))
    dss_path=os.path.join(script_dir, dss_file)
    
    if not os.path.exists(dss_path):
        raise FileNotFoundError(f"no exist file: {dss_path}")
    old_cd= os.getcwd()
    dss_engine= comtypes.client.CreateObject('OpenDSSEngine.DSS')
    dss_engine.Start(0)
    os.chdir(old_cd)
    dss_engine.Text.Command= "Clear"
    dss_engine.Text.Command= f"Compile '{dss_path}'"
    configure_solver(dss_engine, **solver_params)
    dss_engine.ActiveCircuit.Solution.Solve()
    dss_engine.Text.Command= "Set ControlMode=STATIC"
    dss_engine.Text.Command= "Reset Controls"
    return dss_engine

def get_results(dss_engine):
    converged= dss_engine.ActiveCircuit.Solution.Converged
    iterations= dss_engine.ActiveCircuit.Solution.Iterations
    mode=dss_engine.ActiveCircuit.Solution.ModeID
    print(f"simulation: {converged} | Iter: {iterations} | mode: {mode}")
    return {'converged': converged, 'iterations': iterations, 'mode': mode}

def get_complex_voltages(dss_engine):
    vono=np.array(dss_engine.ActiveCircuit.YNodeVarray)
    return (vono.reshape(-1, 2) @ [1, 1j]).astype(complex)

def get_node_order(dss_engine):
    return list(dss_engine.ActiveCircuit.YNodeOrder)

def kvlnlist(dss,node_order):
    bus_bases={}

    for bus in dss.ActiveCircuit.AllBusNames:
        dss.ActiveCircuit.SetActiveBus(bus)
        bus_bases[bus.upper()]=dss.ActiveCircuit.ActiveBus.kVBase

    kv_ln_list=[bus_bases[node.split('.')[0].upper()] for node in node_order]
    return kv_ln_list, bus_bases

def calculate_symmetrical_components(V_complex_dict, bus_bases):
    a=cmath.exp(1j * np.deg2rad(120))
    a2=a ** 2
    from collections import defaultdict
    bus_groups= defaultdict(dict)

    #group by bus 
    for node, v in V_complex_dict.items():
        bus=node.split('.')[0].upper()
        phase=node.split('.')[-1]
        if phase in ['1', '2', '3']:
            bus_groups[bus][phase]= v

    results=[]

    for bus, phases in bus_groups.items():
        if len(phases) != 3:
            continue   #just three phases bus

        Va= phases['1']
        Vb= phases['2']
        Vc= phases['3']

        V1= (Va + a * Vb + a2 * Vc) / 3 #symetrical components
        V2= (Va + a2 * Vb + a * Vc) / 3
        V0= (Va + Vb + Vc) / 3

        V1_mag= abs(V1) / 1000  #magnitudes in kV
        V2_mag= abs(V2) / 1000
        V0_mag= abs(V0) / 1000

        percent_V2_V1= (V2_mag / V1_mag * 100) if V1_mag > 1e-6 else 0.0 #unbalance per
        percent_V0_V1= (V0_mag / V1_mag * 100) if V1_mag > 1e-6 else 0.0
 
        base_ln= bus_bases.get(bus, 0.0) #real bus base
        V1_pu= V1_mag / base_ln if base_ln > 0 else 0.0

        results.append({'Bus': bus,'V1 (kV)': round(V1_mag, 3),
                        'V1 pu': round(V1_pu, 4),'V2 (kV)': round(V2_mag, 5),
                        '%V2/V1': round(percent_V2_V1, 3),'V0 (kV)': round(V0_mag, 5),
                        '%V0/V1': round(percent_V0_V1, 3)})
    return pd.DataFrame(results)

def get_transformer_total_powers(dss):

    circuit= dss.ActiveCircuit
    transformers= circuit.Transformers
    rows= []

    if transformers.First == 0:
        return pd.DataFrame(rows)

    for _ in range(transformers.Count):

        xfmr_name= transformers.Name #just transformer name without "transfomer"
        circuit.SetActiveElement(f"Transformer.{xfmr_name}")
        elem= circuit.ActiveCktElement
        
        if xfmr_name.lower().startswith("reg"):
            transformers.Next
            continue

        tp=elem.TotalPowers  #total power x terminal [P1,Q1,P2,Q2,...] in W/var
        #terminal 1
        P_T1_kW= tp[0]#/ 1000
        Q_T1_kvar= tp[1] #/ 1000
        #terminal 2 
        if len(tp) >= 4:
            P_T2_kW= tp[2] # / 1000
            Q_T2_kvar= tp[3] # / 1000
        else:
            P_T2_kW= None
            Q_T2_kvar= None

        rows.append({"Transformer": xfmr_name,"P_kW_T1": round(P_T1_kW, 3),  #save
                     "Q_kvar_T1": round(Q_T1_kvar, 3),
                     "P_kW_T2": None if P_T2_kW is None else round(P_T2_kW, 3),
                     "Q_kvar_T2": None if Q_T2_kvar is None else round(Q_T2_kvar, 3),
                     "Backfeed_T1": P_T1_kW < 0,
                     "S_kVA_T1": round((P_T1_kW**2 + Q_T1_kvar**2)**0.5, 3)})
        transformers.Next
    return pd.DataFrame(rows)

def get_total_system_losses(dss):
    
    #total system losses in (kW and kvar)-(lines + transformres)
    circuit= dss.ActiveCircuit
    tallrows=[]
    P_loss_Wli= 0.0
    Q_loss_varli= 0.0
    P_loss_Wtr= 0.0
    Q_loss_vartr= 0.0

    #line's 
    lines= circuit.Lines
    if lines.First > 0:
        for _ in range(lines.Count):
            elem_name= f"Line.{lines.Name}"
            circuit.SetActiveElement(elem_name)
            elem= circuit.ActiveCktElement
            losses= elem.Losses  #[W,var]
            P_loss_Wli += losses[0]
            Q_loss_varli += losses[1]
            lines.Next

    #transformers 
    transformers= circuit.Transformers
    if transformers.First > 0:
        for _ in range(transformers.Count):
            elem_name= f"Transformer.{transformers.Name}"
            circuit.SetActiveElement(elem_name)
            elem= circuit.ActiveCktElement
            lossestr= elem.Losses
            P_loss_Wtr += lossestr[0]
            Q_loss_vartr += lossestr[1]
            transformers.Next
   
    plossliw=P_loss_Wli / 1000
    qlosslik=Q_loss_varli / 1000
    plosstrw=P_loss_Wtr / 1000
    qlosstrk=Q_loss_vartr / 1000
    p_lossto=(plossliw+plosstrw)
    q_lossto=(qlosslik+qlosstrk)

    tallrows.append({"P_kW_loss_line": round(plossliw,3),"Q_kvar_loss_line": round(qlosslik,3),
                     "P_kW_loss_tra": round(plosstrw,3),"Q_kvar_loss_tra": round(qlosstrk,3),
                     "p_loss_Wto": round(p_lossto, 3),"q_loss_kvarto": round(q_lossto, 3)})

    return pd.DataFrame(tallrows)

def get_all_line_names(dss):
    #gets all line names 
    line_names=[]
    try:
        dss.ActiveCircuit.Lines.First
        for _ in range(dss.ActiveCircuit.Lines.Count):
            line_names.append(dss.ActiveCircuit.Lines.Name)
            dss.ActiveCircuit.Lines.Next
    except:
        pass
    return line_names


def calculate_limits_thermal(dss,safety_margin_norm=0.8, safety_margin_emerg=0.8):
    """
    calculates thermal evaluation for all lines.
    such as: 
    safety_margin_norm: margin for Normamp (0.8 = 80%)
    safety_margin_emerg: margin for Emergamp (1.0 = 100%)
    returns:dataFrame with results
    """
    results= []
    line_names= get_all_line_names(dss)
    
    for line_name in line_names:
        full_name= f"Line.{line_name}"
    
        try: #get linecode and limits
            dss.ActiveCircuit.Lines.Name= line_name
            linecode_name=dss.ActiveCircuit.Lines.LineCode
            
            norm_amps_base=0
            emerg_amps_base=0
            
            if linecode_name and str(linecode_name).strip() != "": #get limits from linecode
                try:
                    current_linecode= dss.ActiveCircuit.LineCodes.Name
                    dss.ActiveCircuit.LineCodes.Name=linecode_name
                    norm_amps_base= dss.ActiveCircuit.LineCodes.NormAmps
                    emerg_amps_base= dss.ActiveCircuit.LineCodes.EmergAmps
                    
                    if current_linecode:
                        dss.ActiveCircuit.LineCodes.Name=current_linecode
                except:
                    #if it fails try to get it directly from the line
                    norm_amps_base= dss.ActiveCircuit.Lines.NormAmps
                    emerg_amps_base= dss.ActiveCircuit.Lines.EmergAmps
            else:
                #without linecode get limits from line directly
                norm_amps_base= dss.ActiveCircuit.Lines.NormAmps
                emerg_amps_base= dss.ActiveCircuit.Lines.EmergAmps
                
        except Exception as e:
            print(f"error getting limits for {line_name}: {e}")
            norm_amps_base=0
            emerg_amps_base=0
        
        dss.ActiveCircuit.SetActiveElement(full_name)
        elem= dss.ActiveCircuit.ActiveCktElement
        
        if elem is None:
            continue
        
        #currents for each terminal (phase)
        #terminal 1
        elem.Terminal=1
        currents1=elem.Currents
        node_order1=elem.NodeOrder
        
        magnitudes1=[]
        for k in range(len(node_order1)):
            node= node_order1[k]
            if node != 0:
                i= 2 * k
                if i + 1 < len(currents1):
                    real=float(currents1[i])
                    imag=float(currents1[i + 1])
                    magnitudes1.append(math.sqrt(real**2 + imag**2))
        
        i_max_term1=max(magnitudes1) if magnitudes1 else 0.0
        elem.Terminal=2 #terminal 2
        currents2=elem.Currents
        node_order2=elem.NodeOrder
        
        magnitudes2=[]
        for k in range(len(node_order2)):
            node = node_order2[k]
            if node != 0:
                i = 2 * k
                if i + 1 < len(currents2):
                    real= float(currents2[i])
                    imag= float(currents2[i + 1])
                    magnitudes2.append(math.sqrt(real**2 + imag**2))
        
        i_max_term2=max(magnitudes2) if magnitudes2 else 0.0
        #calculate limits with safety margins
        limit_norm= norm_amps_base * safety_margin_norm
        limit_emerg=emerg_amps_base * safety_margin_emerg
        #percentages with margins
        percent_norm_margin=(i_max_term1 / limit_norm * 100) if limit_norm > 1e-6 else 0.0
        percent_emerg_margin=(i_max_term1 / limit_emerg * 100) if limit_emerg > 1e-6 else 0.0
        #percentages with base values
        percent_norm_base= (i_max_term1 / norm_amps_base * 100) if norm_amps_base > 1e-6 else 0.0
        percent_emerg_base= (i_max_term1 / emerg_amps_base * 100) if emerg_amps_base > 1e-6 else 0.0
        #overload flags
        overload_norm=percent_norm_margin > 100
        overload_emerg= percent_emerg_margin > 100 
        overload_any= percent_norm_margin > 100 or percent_emerg_margin > 100
        #symmetrical components for each termnal
        num_phases= elem.NumPhases
        seq= elem.SeqCurrents
        
        if num_phases == 3 and seq is not None and len(seq) >= 6:
            I1_term1= float(seq[1]) if len(seq) > 1 else 0.0
            I2_term1= float(seq[2]) if len(seq) > 2 else 0.0
            I0_term1= float(seq[0]) if len(seq) > 0 else 0.0
            I1_term2= float(seq[4]) if len(seq) > 4 else 0.0
            I2_term2= float(seq[5]) if len(seq) > 5 else 0.0
            I0_term2= float(seq[3]) if len(seq) > 3 else 0.0
            
            percent_I2_I1_term1= (I2_term1 / I1_term1 * 100) if I1_term1 > 1e-6 else 0.0
            percent_I0_I1_term1= (I0_term1 / I1_term1 * 100) if I1_term1 > 1e-6 else 0.0
            percent_I2_I1_term2= (I2_term2 / I1_term2 * 100) if I1_term2 > 1e-6 else 0.0
            percent_I0_I1_term2= (I0_term2 / I1_term2 * 100) if I1_term2 > 1e-6 else 0.0
        else:
            I1_term1= magnitudes1[0] if magnitudes1 else 0.0
            I2_term1= 0.0
            I0_term1= 0.0
            I1_term2= magnitudes2[0] if magnitudes2 else 0.0
            I2_term2= 0.0
            I0_term2=0.0
            percent_I2_I1_term1= 0.0
            percent_I0_I1_term1= 0.0
            percent_I2_I1_term2= 0.0
            percent_I0_I1_term2= 0.0
        
        #save results for terminal 1
        results.append({'Element': f'LINE.{line_name.upper()}','Term': 1,
                        'Phases': num_phases,
                        'I_max_phase_A': round(i_max_term1, 3),
                        'I_base_Norm_A': round(norm_amps_base, 1),
                        'I_base_Emerg_A': round(emerg_amps_base, 1),
                        'Limit_Norm_A': round(limit_norm, 1),
                        'Limit_Emerg_A': round(limit_emerg, 1),
                        '%Norm_base': round(percent_norm_base, 2),
                        '%Emerg_base': round(percent_emerg_base, 2),
                        '%Norm_margin': round(percent_norm_margin, 2),
                        '%Emerg_margin': round(percent_emerg_margin, 2),
                        'Overload_Norm': overload_norm,
                        'Overload_Emerg': overload_emerg,
                        'Overload_Any': overload_any,
                        'I1_A': round(I1_term1, 3),
                        'I2_A': round(I2_term1, 3),
                        'I0_A': round(I0_term1, 5) if I0_term1 < 0.001 else round(I0_term1, 3),
                        '%I2/I1': round(percent_I2_I1_term1, 2),
                        '%I0/I1': round(percent_I0_I1_term1, 2)})
                
        #save results for terminal 2
        results.append({'Element': f'LINE.{line_name.upper()}','Term': 2,
                        'Phases': num_phases,
                        'I_max_phase_A': round(i_max_term2, 3),
                        'I_base_Norm_A': round(norm_amps_base, 1),
                        'I_base_Emerg_A': round(emerg_amps_base, 1),
                        'Limit_Norm_A': round(limit_norm, 1),'Limit_Emerg_A': round(limit_emerg, 1),
                        '%Norm_base': 0.0,  #opendss does not provide base current for terminal 2, so we set it to 0.0
                        '%Emerg_base': 0.0,
                        '%Norm_margin': 0.0,
                        '%Emerg_margin': 0.0,
                        'Overload_Norm': 'NO',
                        'Overload_Emerg': 'NO','Overload_Any': 'NO',
                        'I1_A': round(I1_term2, 3),
                        'I2_A': round(I2_term2, 3),
                        'I0_A': round(I0_term2, 5) if I0_term2 < 0.001 else round(I0_term2, 3),
                        '%I2/I1': round(percent_I2_I1_term2, 2),
                        '%I0/I1': round(percent_I0_I1_term2, 2)})
    #build dataframe 
    df=pd.DataFrame(results)
    
    if not df.empty:
        #sort by element and terminal
        df['Element_Lower']= df['Element'].str.lower()
        df=df.sort_values(['Element_Lower', 'Term']).drop('Element_Lower', axis=1)
        df=df.reset_index(drop=True)
    return df

def transformer_loading(dss_engine,safety_margin_norm=0.8,safety_margin_emerg=0.8):

    ckt=dss_engine.ActiveCircuit
    rows=[]

    for name in ckt.AllElementNames:
        if not name.lower().startswith("transformer."):
            continue
        if "reg" in name.lower():  #skip regulators
            continue

        ckt.SetActiveElement(name)
        elem=ckt.ActiveCktElement

        #total powers for each terminal (opendss returns sum them)
        #[P1, Q1, P2, Q2]
        tp= elem.TotalPowers

        #terminal 2 is the load side, we will use it for loading calculation
        P=tp[2]   # kW
        Q=tp[3]   # kvar
        S=(P**2 + Q**2) ** 0.5  # kVA

        #kVA nominal from transformer
        dss_engine.Text.Command= f"? {name}.kVA"
        kva_nom=float(dss_engine.Text.Result)
        #calculate limits with safety margins
        kva_emer=kva_nom*1.1
        kva_norm= kva_nom * safety_margin_norm
        kva_emerg= kva_emer * safety_margin_emerg
        por_norm= 100 * S / kva_norm
        por_emer=100 * S / kva_emerg
        overload_norm=por_norm > 100
        overload_emer=por_emer > 100
        rows.append({"Trsf": name,"P_kW_ld": round(P,3),"Q_kvar_ld": round(Q,3),"S_kVA_ld": round(S,3),
                     "kVA_nom": kva_nom,"kVA_limt_norm": kva_norm,"%_norm": round(por_norm,3),
                     "kVA_limt_emerg": kva_emerg,"%_emerg": round(por_emer,3),
                     'Ov_ld_Norm': overload_norm,'Ov_ld_Emer': overload_emer,})
    return pd.DataFrame(rows)

def get_thermal_metrics_fast(dss):
    df=calculate_limits_thermal(dss,safety_margin_norm=1, safety_margin_emerg=1)

    if df is None or df.empty:
        return {"thermal_violation": 0,"thermal_overloaded_lines": 0,
                "thermal_max_loading": 0.0,"thermal_worst_line": None}

    df1 = df[df["Term"] == 1].copy()
    overloaded= df1[df1["Overload_Any"] == True]
    thermal_violation= 1 if len(overloaded) > 0 else 0
    thermal_overloaded_lines= len(overloaded)
    idx_max= df1["%Norm_margin"].idxmax()
    thermal_max_loading= float(df1.loc[idx_max, "%Norm_margin"])
    thermal_worst_line= df1.loc[idx_max, "Element"]

    return {"thermal_violation": thermal_violation,
            "thermal_overloaded_lines": thermal_overloaded_lines,
            "thermal_max_loading": thermal_max_loading,
            "thermal_worst_line": thermal_worst_line}

###########new
def map_pv_candidate(dss_engine, exclude_buses=None, include_buses=None):

    if exclude_buses is None:
        exclude_buses=set()
    else:
        exclude_buses={x.upper() for x in exclude_buses}
    
    if include_buses is None:
        include_buses= {}

    circuit=dss_engine.ActiveCircuit
    pv_candidates= {}

    #loaded buses
    buses_with_load= set()
    for load_name in circuit.Loads.AllNames:
        try:
            circuit.SetActiveElement(f"Load.{load_name}")
            bus_full= circuit.ActiveElement.BusNames[0]
            bus= bus_full.split('.')[0].upper()
            if bus:
                buses_with_load.add(bus)
        except:
            continue

    #capacitor buses 
    cap_buses= set()
    for cap_name in circuit.Capacitors.AllNames:
        try:
            circuit.SetActiveElement(f"Capacitor.{cap_name}")
            bus_full= circuit.ActiveElement.BusNames[0]
            bus= bus_full.split('.')[0].upper()
            cap_buses.add(bus)
        except:
            continue

    #create candidate list
    for bus_name in sorted(buses_with_load):
        if bus_name in exclude_buses:
            continue
        if bus_name in cap_buses and bus_name not in include_buses:   # ← clave
            continue
        circuit.SetActiveBus(bus_name)
        bus=circuit.ActiveBus

        if bus.kVBase < 0.05:
            continue

        phases=[str(n) for n in bus.Nodes if n in [1, 2, 3]]
        if not phases:
            continue

        kv_ln= round(bus.kVBase, 3)
        level= "BT" if kv_ln <= 1.0 else "MT"
        config= {1: "single_phase", 2: "Two_phase", 3: "three_phase"}.get(len(phases), "mixto")

        pv_candidates[bus_name]= {"kv_ln": kv_ln,"level": level,"phases": sorted(phases),
                                  "configuration": config,"num_phases": len(phases),
                                  "has_capacitor": bus_name in cap_buses} #opcional but useful for later analisys
    #add forced buses
    for bus_name, bus_type in include_buses.items():
        bus_name=bus_name.upper()
        
        #if it was alrady included, we just add the tag "forced" 
        if bus_name in pv_candidates:
            pv_candidates[bus_name]["forced"]=True
            pv_candidates[bus_name]["bus_type"]=bus_type
            continue

        try: #if it wasn't included, we try to add it (even if it has a capacitor)
            circuit.SetActiveBus(bus_name)
            bus=circuit.ActiveBus

            if bus.kVBase < 0.05:
                continue

            phases=[str(n) for n in bus.Nodes if n in [1, 2, 3]]
            if not phases:
                continue

            kv_ln= round(bus.kVBase, 3)
            level= "BT" if kv_ln <= 1.0 else "MT"
            config= {1: "single_phase", 2: "Two_phase", 3: "three_phase"}.get(len(phases), "mixto")

            pv_candidates[bus_name]= {"kv_ln": kv_ln,"level": level,"phases": sorted(phases),
                                      "configuration": config,"num_phases": len(phases),
                                      "forced": True,"bus_type": bus_type,
                                      "has_capacitor": bus_name in cap_buses}
        except:
            continue

    return pv_candidates

PVConfig = namedtuple('PVConfig', ['bus', 'phase', 'kw', 'is_three_phase', 'node_str'])

def get_bus_trafo_info(dss_engine, bus_name, default_kva=500):
    
    """returns the transformer name and its kVA rating 
    from the transformer that feeds the bus
    """
    circuit=dss_engine.ActiveCircuit
    bus_name=bus_name.upper()   #normalize bus name to uppercase
   
    for trafo_name in circuit.Transformers.AllNames:
        try:
            circuit.SetActiveElement(f"Transformer.{trafo_name}")
            element=circuit.ActiveElement
            buses=[b.split('.')[0].upper() for b in element.BusNames]
           #seach on both sides (primary and secundary)
            if bus_name in buses:
                kva_prop= element.Properties("kVA").Val
                kva=float(kva_prop) if kva_prop else default_kva
                return trafo_name, kva
                
        except:
            continue
    # if not found return default values
    return f"default_{bus_name}", float(default_kva)

def generate_scenariopv(
        dss,
        exclu, inclu,
        num_pv_min=10,
        num_pv_max=18,
        kw_min_bt_mono=3.0,
        kw_max_bt_mono=10.0,
        kw_min_bt_tri=20.0,
        kw_max_bt_tri=60.0,
        kw_min_mt_tri=60.0,
        kw_max_mt_tri=500.0,
        prob_install_bt=0.10,
        prob_trifasico_bt=0.20,
        prob_trifasico_mt=0.10,
        allow_duplicates=True,
        allow_mono_in_tri_bt=True,
        check_thermal_limits=True,
        default_bt_kva=500,
        default_mt_kva=1000,
        thermal_factor=1.0,
        target_total_kw=400.0,
        tolerance=0.03,
        max_attempts=100,
        seed=None):
        
        if seed is not None:
            random.seed(seed)
            np.random.seed(seed)

        bus_info=map_pv_candidate(dss, exclude_buses=exclu, include_buses=inclu)
        if not bus_info:
            return []

        bus_trafo= {}
        trafo_phase_load= {}
        if check_thermal_limits:
            for bus, info in bus_info.items():
                default_kva= default_bt_kva if info['level'] == 'BT' else default_mt_kva
                trafo_name, kva = get_bus_trafo_info(dss, bus, default_kva)
                limit_per_phase= (kva / 3.0) * thermal_factor
                bus_trafo[bus]= (trafo_name, limit_per_phase)
                trafo_phase_load[trafo_name]=[0.0, 0.0, 0.0]

        lower=target_total_kw * (1 - tolerance)
        upper=target_total_kw * (1 + tolerance)

        for attempt in range(max_attempts):
            current_seed=seed + attempt if seed is not None else None
            if current_seed is not None:
                random.seed(current_seed)
                np.random.seed(current_seed)

            pv_list=[]
            used=set()
            total_kw=0.0

            if check_thermal_limits:
                for trafo in trafo_phase_load:
                    trafo_phase_load[trafo]=[0.0, 0.0, 0.0]

            bus_list=sorted(bus_info.keys())
            num_a_instalar=random.randint(num_pv_min, num_pv_max)
            intentos=0
            max_intentos= num_a_instalar * 15

            while len(pv_list) < num_a_instalar and intentos < max_intentos:
                intentos += 1
                bus= random.choice(bus_list)
                info= bus_info[bus]
                es_bt= info['level'] == 'BT'

                # MT
                if not es_bt:
                    if info['num_phases'] != 3:
                        continue
                    if not allow_duplicates and bus in used:
                        continue
                    if random.random() >= prob_trifasico_mt:
                        continue
                    kw= round(random.uniform(kw_min_mt_tri, kw_max_mt_tri), 1)
                    is_three_phase= True
                    node_str=bus
                    affected_phases=[0,1,2]
                    phase_contrib=kw / 3.0

                # BT
                else:
                    if random.random() >= prob_install_bt:
                        continue
                    cbinstalled= (info['num_phases'] == 3 and (allow_duplicates or bus not in used))
                    if cbinstalled and random.random() < prob_trifasico_bt:
                        kw = round(random.uniform(kw_min_bt_tri, kw_max_bt_tri), 1)
                        is_three_phase= True
                        node_str=bus
                        affected_phases= [0,1,2]
                        phase_contrib= kw / 3.0
                    else:
                        if info['num_phases'] == 3 and not allow_mono_in_tri_bt:
                            continue
                        fase = random.choice(info['phases'])
                        conn_id = f"{bus}.{fase}"
                        if not allow_duplicates and conn_id in used:
                            continue
                        kw = round(random.uniform(kw_min_bt_mono, kw_max_bt_mono), 1)
                        is_three_phase= False
                        node_str=conn_id
                        phase_int=int(fase) - 1
                        affected_phases= [phase_int]
                        phase_contrib=kw

                #check thermal
                if check_thermal_limits:
                    trafo_name, limit=bus_trafo[bus]
                    current=trafo_phase_load[trafo_name]
                    ok=True
                    for idx in affected_phases:
                        if current[idx] + phase_contrib > limit + 1e-6:
                            ok = False
                            break
                    if not ok:
                        continue
                    for idx in affected_phases:
                        current[idx] += phase_contrib

                #save
                pv_list.append(PVConfig(bus=bus, 
                                        phase=None if is_three_phase else fase if 'fase' in locals() else None,
                                        kw=kw, is_three_phase=is_three_phase, node_str=node_str))
                total_kw += kw
                if not allow_duplicates:
                    used.add(node_str)

            if lower <= total_kw <= upper:
                return pv_list
        return []

def solve_test(dss, escenario_pv, pf=1.0, fac=1.0,node_order=None,
               kv_ln_list=None,bus_bases=None):

    gen_names=[]
    for d, pv in enumerate(escenario_pv):
   
        gen_name= f"PV_{d+1:03d}"
        gen_names.append(gen_name)
        dss.ActiveCircuit.SetActiveBus(pv.bus)
        bus=dss.ActiveCircuit.ActiveBus
        kv_base=bus.kVBase or 24.90 
        #print(kv_base) 
        
        if pv.is_three_phase:
            kv=kv_base * np.sqrt(3)
            bus1=pv.bus
            phases= 3
            conn= "wye"
        else:
            kv=kv_base 
            bus1= pv.node_str
            phases= 1
            conn= "wye"
        factor= fac
        kw_real= pv.kw * factor
        Q= round(kw_real * np.tan(np.arccos(pf)) if pf < 1.0 else 0, 3)
        cmd= f"New Generator.{gen_name} bus1={bus1} phases={phases} kV={kv:.3f} kW={kw_real} kvar={Q} conn={conn}  enabled=yes"
        #print(cmd)
        dss.Text.Command=cmd
    
    factor=fac
    P_total=sum(pv.kw for pv in escenario_pv) * factor
    dss.ActiveCircuit.Solution.Solve()
    if not dss.ActiveCircuit.Solution.Converged:
        return None, None, {'p_total_kw': P_total,'viol_over': 999,
                            'viol_under': 999,'viol_v2_alto': 999,
                            'viol_v0_alto': 999,'non_converged': 1}

    V_real=get_complex_voltages(dss)
    #for node, v in zip(node_order, V_real):
     #   print(f"{node}: V={abs(v):.4f} ∠{np.degrees(np.angle(v)):.2f}°") 
    
    loss_df=get_total_system_losses(dss)
    #print(loss_df)
    p_loss=loss_df["p_loss_Wto"].iloc[0]
    q_loss=loss_df["q_loss_kvarto"].iloc[0]
    thermal=get_thermal_metrics_fast(dss)
    df_trsf=transformer_loading(dss,safety_margin_norm=1,safety_margin_emerg=1)

    if df_trsf.empty:
        trsf_violation=0
        trsf_worst= None
        trsf_max_loading= 0.0
    else:
        trsf_violation= int((df_trsf["Ov_ld_Norm"] | df_trsf["Ov_ld_Emer"]).any())
        trsf_max_loading=df_trsf["%_norm"].max()
        trsf_worst=df_trsf.loc[df_trsf["%_norm"].idxmax(), "Trsf"]

    inverseflu=get_transformer_total_powers(dss)
    #print(inverseflu)

    if not inverseflu.empty:
        #backfeed (P < 0)
        backfeed_count=inverseflu["Backfeed_T1"].sum()
        backfeed_any=inverseflu["Backfeed_T1"].any()
        backfeed_trafos=inverseflu[inverseflu["Backfeed_T1"]]["Transformer"].tolist()
        max_backfeed_P_kW=inverseflu[inverseflu["Backfeed_T1"]]["P_kW_T1"].min() if backfeed_any else 0.0

        #reactive power at T1
        q_t1_values=inverseflu["Q_kvar_T1"].dropna()
        q_t1_mean=q_t1_values.mean() if not q_t1_values.empty else 0.0
        q_t1_min=q_t1_values.min() if not q_t1_values.empty else 0.0   #negative 
        q_t1_max=q_t1_values.max() if not q_t1_values.empty else 0.0

    else:
        backfeed_count=0
        backfeed_any= False
        backfeed_trafos= []
        max_backfeed_P_kW=0.0
        q_t1_mean=0.0
        q_t1_min=0.0
        q_t1_max=0.0

    df_temp=pd.DataFrame({'node': node_order,'V_real_mag': np.abs(V_real),
                          'V_real_ang': np.angle(V_real, deg=True),
                          'factor': factor, 'P_total_kW': P_total})
    
    #print(kv_ln_list)
    df_temp['kv_ln']=kv_ln_list
    df_temp['V_real_pu']=df_temp['V_real_mag'] / (df_temp['kv_ln'] * 1000)
    #print(df_temp['V_real_pu'])
    
    df_temp['viola_over_real']=df_temp['V_real_pu'] > 1.05
    df_temp['viola_under_real']=df_temp['V_real_pu'] < 0.95
    viol_over=df_temp['viola_over_real'].sum()
    viol_under=df_temp['viola_under_real'].sum()
    V_complex_dict={node: v for node, v in zip(node_order, V_real)}
    df_sym=calculate_symmetrical_components(V_complex_dict, bus_bases)
    #print(df_sym)
    
    viol_v2_alto=(df_sym['%V2/V1'] > 3).sum()
    viol_v0_alto=(df_sym['%V0/V1'] > 10).sum()
    viol_buses=df_temp.loc[df_temp['viola_over_real'], 'node'].tolist()
    if len(df_temp) > 0:
        idx_max=df_temp['V_real_pu'].idxmax()
        max_bus=df_temp.loc[idx_max, 'node']
        max_vpu=df_temp.loc[idx_max, 'V_real_pu']
    else:
        max_bus=None
        max_vpu=None

    return df_temp, df_sym, {'p_total_kw': P_total,'viol_over': viol_over,
                             'viol_under': viol_under,'viol_v2_alto': viol_v2_alto,
                             'viol_v0_alto': viol_v0_alto,'max_bus': max_bus,
                             'max_vpu': max_vpu,'viol_buses': viol_buses,
                             'p_loss_kw': p_loss,'q_loss_kvar': q_loss,
                             'thermal_violation': thermal["thermal_violation"],
                             'thermal_overloaded_lines': thermal["thermal_overloaded_lines"],
                             'thermal_max_loading': thermal["thermal_max_loading"],
                             'thermal_worst_line': thermal["thermal_worst_line"],
                             'trsf_violation': trsf_violation,'trsf_worst': trsf_worst,
                             'trsf_max_loading': trsf_max_loading,
                             'backfeed_count': int(backfeed_count), #number of transformers with backfeed PT1<0
                             'backfeed_any': backfeed_any,          #is there any backfeed?
                             'backfeed_trafos': backfeed_trafos,  #list of transformers w BF
                             'max_backfeed_P_kW': round(max_backfeed_P_kW, 3),   #maximun BF power in kW
                             'q_t1_mean_kvar': round(q_t1_mean, 3),
                             'q_t1_min_kvar': round(q_t1_min, 3),
                             'q_t1_max_kvar': round(q_t1_max, 3),}  
####################################################################

def classify_feasibility(df_temp, metrics, check_v0=False):
    """
    returns a tuple (feasible, metrics_cleaned )
    """
    if metrics is None or metrics.get("non_converged", 0) == 1:
        return False, { "viol_over": 999,"viol_under": 999,"viol_v2_alto": 999,
                       "viol_v0_alto": 999,"thermal_violation": 999,
                       "trsf_violation": 999,"non_converged": 1}

    #output dataframe without sourcebus nodes
    df_check=df_temp[~df_temp["node"].str.contains("sourcebus", case=False, na=False)]
    viol_over=int(df_check["viola_over_real"].sum())
    viol_under=int(df_check["viola_under_real"].sum())
    viol_v2=int(metrics.get("viol_v2_alto", 0))
    viol_v0=int(metrics.get("viol_v0_alto", 0))
    thermal_violation=int(metrics.get("thermal_violation", 0))
    trsf_violation=int(metrics.get("trsf_violation", 0))

    factible=(viol_over == 0 and
              viol_under == 0 and
              viol_v2 == 0 and
              thermal_violation == 0 and
              trsf_violation == 0)

    if check_v0:
        factible=factible and (viol_v0 == 0)

    clean_metric= {"viol_over": viol_over,"viol_under": viol_under,
                   "viol_v2_alto": viol_v2,"viol_v0_alto": viol_v0,
                   "thermal_violation": thermal_violation,
                   "trsf_violation": trsf_violation,"non_converged": 0}
    return factible, clean_metric


#################################################################
def estimate_pfac_lambda(
        dss_base,lambda_target,
        exclu,inclu,feeder_path,
        solver_config,nodeord,
        kv_ln_list,bus_bases,
        target_samples=300,
        tolerance=0.03,
        base_seed=1,
        pf=1.0,
        max_total_attempts=100000,
        check_v0=False,
        verbose=True):

        """
        Estimate -(P_fac(lambda_target)) using scenarios conditioned on lambda_target
        Denominator- (target_samples) scenarios that converge and are correctly simulated
        Scenarios that can't be generated or do not converge are discarded, 
        following your current criterion for (valid simulated scenarios).
        """
        rng=random.Random(base_seed)
        simulated_n=0
        feasible_n=0
        trieds=0
        n_no_generated=0
        n_no_convergent=0
        total_kw_list=[]
        metrics_summary=[]

        while simulated_n < target_samples and trieds < max_total_attempts:
            trieds += 1
            seed_actual = rng.randint(1, 10**9)

            esc = generate_scenariopv(
                dss_base,
                exclu,
                inclu,
                kw_min_bt_mono=3.0,
                kw_max_bt_mono=10.0,
                kw_min_bt_tri=20.0,
                kw_max_bt_tri=50.0,
                kw_min_mt_tri=60.0,
                kw_max_mt_tri=100.0,
                prob_install_bt=0.10,
                prob_trifasico_bt=0.20,
                prob_trifasico_mt=0.50,
                allow_duplicates=True,
                num_pv_min=1,
                num_pv_max=50,
                target_total_kw=lambda_target,
                tolerance=tolerance,
                max_attempts=100,
                check_thermal_limits=True,
                thermal_factor=1.0,
                seed=seed_actual)

            if not esc:
                n_no_generated += 1
                continue

            total_kw= sum(p.kw for p in esc)
            dss_case= load_and_solve(feeder_path, solver_config)
            dss_case.Text.Command= "Set ControlMode=STATIC"
            dss_case.Text.Command= "Reset Controls"
            reg= dss_case.ActiveCircuit.RegControls

            if reg.Count > 0:
                reg.First

                while True:
                    reg.TapNumber = 0

                    if reg.Next == 0:
                        break

            dss_case.Text.Command= "Reset Controls"
            dss_case.ActiveCircuit.Solution.Solve()
            df_temp, df_sym, metrics = solve_test(
                dss_case,esc,pf=pf,
                fac=1.0,node_order=nodeord,
                kv_ln_list=kv_ln_list,
                bus_bases=bus_bases)

            if metrics is None or metrics.get("non_converged", 0) == 1:
                n_no_convergent += 1
                continue

            factible, clean_metric= classify_feasibility(
                df_temp,metrics,check_v0=check_v0)

            simulated_n += 1
            feasible_n += int(factible)

            total_kw_list.append(total_kw)

            metrics_summary.append({"lambda_target": lambda_target,
                                    "total_kw_real": total_kw,"factible": factible,
                                    "seed": seed_actual,"num_pvs": len(esc),
                                    **clean_metric})
        if simulated_n == 0:
            p_fac= np.nan
            se=np.nan
        else:
            p_fac= feasible_n / simulated_n
            se= np.sqrt(p_fac * (1 - p_fac) / simulated_n)

        results= {"lambda_target": lambda_target,"p_fac": p_fac,"se": se,
                  "simulated_n": simulated_n,"n_factibles": feasible_n,
                  "n_no_feasible": simulated_n - feasible_n, "trieds": trieds,
                  "n_no_generated": n_no_generated,"n_no_convergentes": n_no_convergent,
                  "efficiency": simulated_n / trieds if trieds > 0 else 0.0,
                  "total_kw_mean": np.mean(total_kw_list) if total_kw_list else np.nan,
                  "total_kw_min": np.min(total_kw_list) if total_kw_list else np.nan,
                  "total_kw_max": np.max(total_kw_list) if total_kw_list else np.nan,
                  "details": metrics_summary}

        if verbose:
            print(f"lambda={lambda_target:.1f} kW | "
                  f"P_fac={p_fac:.4f} | "
                  f"feasible={feasible_n}/{simulated_n} | "
                  f"tried={trieds} | "
                  f"efficiency={results['efficiency']*100:.1f}%")
        return results

##############################

def fase_b_biseccion(
        dss_base,exclu,inclu,
        p10_from_phase_a,p90_from_phase_a,
        feeder_path,solver_config,nodeord,
        kv_ln_list,bus_bases,
        risk_level=0.05,
        target_samples=300,
        max_iter=20,
        lambda_tol=10.0,
        tolerance=0.03,
        base_seed=1,
        max_expand=8,
        expand_factor=1.25,
        check_v0=False):
        """
        Probabilistic estimate (HC) via bisection
        HC_hat = max {lambda : P_fac_hat(lambda) >= 1 - risk_level}
        Use Phase A P10 and P90 as the initial interval, 
        but dynamically adjust the upper limit if P90 still meets 
        the minimum probability
        """

        min_prob= 1.0 - risk_level
        low= float(p10_from_phase_a)
        high= float(p90_from_phase_a)
        historial= []
        print("phase B: bisection (probabilistic estimate HC)")
        print("=" *77)
        print(f"accepted risk        : {risk_level*100:.2f}%")
        print(f"minimum probability  : {min_prob*100:.2f}%")
        print(f"initial interval    : [{low:.1f}, {high:.1f}] kW")
        print(f"samples for lambda   : {target_samples}")
        print("=" *77)

        #verify that (low) is probabilistically feasible
        res_low=estimate_pfac_lambda(
            dss_base=dss_base,
            lambda_target=low,
            exclu=exclu,
            inclu=inclu,
            feeder_path=feeder_path,
            solver_config=solver_config,
            nodeord=nodeord,
            kv_ln_list=kv_ln_list,
            bus_bases=bus_bases,
            target_samples=target_samples,
            tolerance=tolerance,
            base_seed=base_seed + 100,
            check_v0=check_v0,
            verbose=True)

        historial.append({"stage": "check_low",
                          "iter": 0, "lambda": low,
                          "p_fac": res_low["p_fac"],
                          "se": res_low["se"], 
                          "n_factibles": res_low["n_factibles"],
                          "simulated_n": res_low["simulated_n"],
                          "low": low, "high": high})

        if res_low["p_fac"] < min_prob:
            print("\n -warning P10 does't meet the minimum probability")
            print("review parameters or start with a lower lambda.")
            return { "hc_hat": None,"status": "low_not_feasible",
                    "historial": pd.DataFrame(historial), "res_low": res_low}

        #verify (high)- If "high" is also feasible- expand
        res_high= estimate_pfac_lambda(
            dss_base=dss_base,
            lambda_target=high,
            exclu=exclu,
            inclu=inclu,
            feeder_path=feeder_path,
            solver_config=solver_config,
            nodeord=nodeord,
            kv_ln_list=kv_ln_list,
            bus_bases=bus_bases,
            target_samples=target_samples,
            tolerance=tolerance,
            base_seed=base_seed + 200,
            check_v0=check_v0,
            verbose=True)

        historial.append({"stage": "check_high","iter": 0,"lambda": high,
                          "p_fac": res_high["p_fac"],"se": res_high["se"],
                          "n_factibles": res_high["n_factibles"],
                          "simulated_n": res_high["simulated_n"],
                          "low": low,"high": high})
        expand_iter=0

        while res_high["p_fac"] >= min_prob and expand_iter < max_expand:
            expand_iter += 1

            print(f"\nHigh={high:.1f} kW satisfies the condition -"
                  f"P_fac={res_high['p_fac']:.4f} >= {min_prob:.4f}.")
            print("expanding upper limit...")

            low=high
            high=high * expand_factor

            res_high= estimate_pfac_lambda(
                dss_base=dss_base,
                lambda_target=high,
                exclu=exclu,
                inclu=inclu,
                feeder_path=feeder_path,
                solver_config=solver_config,
                nodeord=nodeord,
                kv_ln_list=kv_ln_list,
                bus_bases=bus_bases,
                target_samples=target_samples,
                tolerance=tolerance,
                base_seed=base_seed + 200 + expand_iter,
                check_v0=check_v0,
                verbose=True)

            historial.append({"stage": "expand_high","iter": expand_iter,
                              "lambda": high,"p_fac": res_high["p_fac"],
                              "se": res_high["se"],
                              "n_factibles": res_high["n_factibles"],
                              "simulated_n": res_high["simulated_n"],
                              "low": low, "high": high})

        if res_high["p_fac"] >= min_prob:
            print("\n - no infeasible upper limit bound was found|")
            print("increase (max_expand) or expand_factor, or check the power range")
            return {"hc_hat": low,"status": "upper_not_found",
                    "historial": pd.DataFrame(historial), "res_high": res_high}

        print("\ncorrectly bracketed interval:")
        print(f"low= {low:.1f} kW probabilistically feasible")
        print(f"high= {high:.1f} kW doesn't meet the minimum probability")
  
        best_feasible= {"lambda": low, "p_fac": None}

        for iteration in range(1, max_iter + 1):
            mid=(low + high) / 2.0
            print(f"\niteration {iteration:02d} | tasting lambda = {mid:.1f} kW")

            res_mid = estimate_pfac_lambda(
                dss_base=dss_base,
                lambda_target=mid,
                exclu=exclu,
                inclu=inclu,
                feeder_path=feeder_path,
                solver_config=solver_config,
                nodeord=nodeord,
                kv_ln_list=kv_ln_list,
                bus_bases=bus_bases,
                target_samples=target_samples,
                tolerance=tolerance,
                base_seed=base_seed + 10000 + iteration,
                check_v0=check_v0,
                verbose=True)

            p_mid=res_mid["p_fac"]

            if p_mid >= min_prob:
                decision= "accepted."
                low=mid
                best_feasible= {"lambda": mid, "p_fac": p_mid, "resultado": res_mid}
            else:
                decision= "rejected"
                high=mid

            historial.append({"stage": "bisection", "iter": iteration,
                              "lambda": mid,"p_fac": p_mid,
                              "se": res_mid["se"],
                              "n_factibles": res_mid["n_factibles"],
                              "simulated_n": res_mid["simulated_n"],
                              "decision": decision, "low": low, "high": high,
                              "width": high - low})

            print(f"decision: {decision} | "
                  f"new interval: [{low:.1f}, {high:.1f}] kW | "
                  f"width={high-low:.2f} kW")

            if abs(high - low) <= lambda_tol:
                print("\ntolerance achieved")
                break

        hc_hat=low
        print("phase B: bisection (probabilistic estimate HC)")
        print("=" *77)
        print(f"estimated probabilistic HC : {hc_hat:.2f} kW")
        print(f"accepted risk              : {risk_level*100:.2f}%")
        print(f"minimum probability        : {min_prob*100:.2f}%")
        print(f"final interval             : [{low:.2f}, {high:.2f}] kW")
        print(f"uncertainty interval       : {high-low:.2f} kW")  
        print("=" *77)

        return {"hc_hat": hc_hat, "risk_level": risk_level,
                "min_prob": min_prob,"low_final": low, "high_final": high,
                "best_feasible": best_feasible, "status": "ok",
                "historial": pd.DataFrame(historial)}

if __name__ == "__main__":
    #solver configuration
    solver_config= {'mode': 'snap',
                     'algorithm': 'newton',
                     'max_iter': 50,
                     'control': 'STATIC'}
    
    dss= load_and_solve("34ieee.dss", solver_config)
    nodeord=get_node_order(dss)
    kv_ln_list, bus_bases =kvlnlist(dss,nodeord)
    total_start=time.time()

    exclu=["sourcebus","RG60","800","802","806","808","810","812","814","818","820",
           "822","826","832","838","840","850","852","856","864",
           "mid806","mid810","mid820","mid822","mid824","mid826","mid828","mid830",
           "mid856","mid858","mid864","mid834","mid860","mid836","mid840","mid838",
           "mid844","mid846","mid848"]
    
    inclu= {bus: "n_exp" for bus in ["816","824","828","834","836","842","844","846","848","854","858","862"]}
    #percetil from phase A 
    p10=  69.2 
    p90=  222.8

    dss_base=load_and_solve("34ieee.dss", solver_config)
    dss_base.Text.Command= "Set ControlMode=STATIC"
    dss_base.Text.Command= "Reset Controls"
    reg =dss_base.ActiveCircuit.RegControls

    if reg.Count > 0:
        reg.First
        while True:
            reg.TapNumber = 0

            if reg.Next == 0:
                break
    dss_base.Text.Command= "Reset Controls"
    dss_base.ActiveCircuit.Solution.Solve()


    resultado_b=fase_b_biseccion(dss_base=dss_base,
        exclu=exclu,
        inclu=inclu,
        p10_from_phase_a=p10,
        p90_from_phase_a=p90,
        feeder_path="34ieee.dss",
        solver_config=solver_config,
        nodeord=nodeord,
        kv_ln_list=kv_ln_list,
        bus_bases=bus_bases,
        risk_level=0.4,
        target_samples=1000,
        max_iter=20,
        lambda_tol=2.0,
        tolerance=0.03,
        base_seed= 7777, #random.randint(1,10*9),
        expand_factor=1.25,
        max_expand=8) 

    hc_prob_5= resultado_b["hc_hat"]
    historial_b= resultado_b["historial"]
    print(f"time:{(time.time() - total_start)/60:.2f} min.")
  
