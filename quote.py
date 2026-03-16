import streamlit as st
import pandas as pd
from datetime import timedelta, datetime
import os
import math
import io
# NEW: Import the Word logic from your second file
from file import generate_word_quotation


# --- 1. Define the Mapping (Place this at the top of your file) ---
AIRPORT_MAP = {
    "Kenya": "Nairobi",
    "Tanzania": "Kilimanjaro",
    "Uganda": "Entebbe",
    "Rwanda": "Kigali"
}
# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Jaws Africa Safari Planner", layout="wide")

# --- CSS: RESPONSIVE UI ---
st.markdown("""
    <style>
    a.header-anchor { display: none !important; }
    [data-testid="stHeaderActionElements"] { display: none !important; }
    .white-total-box {
        background-color: #FFFFFF !important;
        padding: 40px 20px !important; 
        border-radius: 30px !important;
        border: 4px solid #000000 !important;
        text-align: center !important;
        margin: 30px auto !important;
        width: 95% !important; 
        box-shadow: 0px 20px 50px rgba(0,0,0,0.1);
        display: block !important;
    }
    .total-title-text {
        color: #000000 !important;
        font-family: 'Calibri', sans-serif !important;
        font-weight: 900 !important;
        font-size: 55px !important;
        display: block !important;
        white-space: nowrap !important;
    }
    .per-person-text {
        color: #444444 !important; 
        font-family: 'Calibri', sans-serif !important; 
        font-weight: bold !important;
        font-size: 32px !important;
    }
    .indent { margin-left: 40px; padding-left: 20px; border-left: 2px dotted #000; margin-bottom: 20px; }
    @media only screen and (max-width: 800px) {
        .total-title-text { font-size: 26px !important; white-space: normal !important;}
        .per-person-text { font-size: 18px !important; }
    }
    </style>
""", unsafe_allow_html=True)

# --- UTILITY FUNCTIONS ---
def get_available_countries():
    """Scans directory for .xlsx files and ignores temporary Excel owner files."""
    return sorted([f.replace('.xlsx', '') for f in os.listdir('.') 
                   if f.endswith('.xlsx') and not f.startswith('~$')])

def load_country_data(country_name):
    file_path = f"{country_name}.xlsx"
    if not os.path.exists(file_path): return None
    xls = pd.ExcelFile(file_path)
    df_acc = pd.read_excel(xls, 'Accommodation Cost (Adults)')
    df_park = pd.read_excel(xls, 'Park Fees')
    df_comm = pd.read_excel(xls, 'Jaws Africa Commission')
    df_veh = pd.read_excel(xls, 'Vehicle Cost')
    # NEW: Load Children Policy
    df_child_policy = pd.read_excel(xls, 'Children Rates Policy')
    
    for df, start, end in [(df_acc, 'Date From', 'Date To'), (df_park, 'Dates From', 'Dates To')]:
        df[start] = pd.to_datetime(df[start])
        df[end] = pd.to_datetime(df[end])
    return df_acc, df_park, df_comm, df_veh, df_child_policy

st.title("🦁 Jaws Africa Safari Planner")

available_countries = get_available_countries()
if not available_countries:
    st.error("No Excel files found.")
    st.stop()

selected_country = st.selectbox("1. Select Destination Country", options=available_countries, index=None, placeholder="Select a Country")

if selected_country:
    data = load_country_data(selected_country)
    if data:
        df_acc, df_park, df_comm, df_veh, df_child_policy = data

        st.subheader("2. Select Parks/Locations")
        all_parks = sorted(df_acc['Location'].unique().tolist())
        selected_parks = []
        cols = st.columns(3)
        for idx, park in enumerate(all_parks):
            if cols[idx % 3].checkbox(park, key=f"park_{park}"):
                selected_parks.append(park)

        if not selected_parks:
            st.warning("⚠️ Please select at least one park to proceed.")
        else:
            st.divider()
            col_a, col_b = st.columns(2)
            
            with col_a:
                st.subheader("3. Travelers & Dates")
                num_adults = st.number_input("Total Number of Adults", min_value=1, value=2)
                
                has_children = st.radio("Is there any children in your group?", ["No", "Yes"], index=0, horizontal=True)
                
                child_data = [] 
                
                if has_children == "Yes":
                    with st.expander("🐾 Child Details", expanded=True):
                        num_children = st.number_input("Number of Children", min_value=1, step=1, value=1)
                        
                        st.markdown("---")
                        # Header Row
                        head_col1, head_col2 = st.columns([3, 1])
                        with head_col1:
                            st.markdown("**Child Age**")
                        with head_col2:
                            st.markdown("**Room Required?**")

                        # Child Rows
                        for i in range(num_children):
                            c_col1, c_col2 = st.columns([3, 1])
                            with c_col1:
                                age = st.number_input(f"Age for Child {i+1}", min_value=0, max_value=17, value=5, key=f"c_age_{i}", label_visibility="collapsed")
                            with c_col2:
                                needs_room = st.checkbox("", key=f"c_room_{i}", value=True)
                            
                            child_data.append({
                                "id": f"Child {i+1} (Age {age})",
                                "age": age,
                                "needs_room": needs_room
                            })
                        
                        st.divider()
                        child_seats = st.number_input("Number of seats required for children", min_value=0, max_value=num_children, value=num_children)
                        child_room_pax = sum(1 for c in child_data if c["needs_room"])
                else:
                    child_seats = 0
                    child_room_pax = 0

                travel_start = st.date_input("Start Date", value=datetime(2026, 6, 14), format="DD/MM/YYYY")
                travel_end = st.date_input("End Date", value=datetime(2026, 6, 20), format="DD/MM/YYYY")
                
                # --- DATE VALIDATION ---
                if travel_end < travel_start:
                    st.error("❌ End Date cannot be before Start Date. Please select valid dates.")
                    total_days = 0
                    total_nights = 0
                    st.stop()
                else:
                    total_days = (travel_end - travel_start).days + 1
                    total_nights = max(0, total_days - 1)
                    st.info(f"Trip Duration: {total_days} Days / {total_nights} Nights")

            with col_b:
                st.subheader("4. Vehicle Requirements")
                total_veh_pax = num_adults + child_seats
                min_veh = math.ceil(total_veh_pax / 6)
                num_vehicles = st.number_input("Number of Vehicles", min_value=1, value=max(1, min_veh))
                st.caption(f"Calculated for {total_veh_pax} total travelers requiring seats.")

            # --- 5. ACCOMMODATION PLANNING ---
            st.subheader("5. Accommodation & Room Configuration")
            if 'camps_count' not in st.session_state: st.session_state.camps_count = 1
            
            pax_needing_rooms = [f"Adult {i+1}" for i in range(num_adults)] + [c["id"] for c in child_data if c["needs_room"]]
            total_required_room_pax = len(pax_needing_rooms)

            planned_nights, camp_data = 0, []
            for i in range(st.session_state.camps_count):
                with st.container():
                    st.markdown(f"#### Camp/Lodge #{i+1}")
                    st.markdown('<div class="indent">', unsafe_allow_html=True)
                    c1, c2, c3 = st.columns(3)
                    with c1:
                        loc = st.selectbox("Location", selected_parks, key=f"loc_{i}")
                        loc_df = df_acc[df_acc['Location'] == loc]
                    with c2:
                        acc_type = st.selectbox("Room Type", sorted(loc_df['Room Type'].unique()), key=f"type_{i}")
                        type_df = loc_df[loc_df['Room Type'] == acc_type]
                    with c3:
                        prop = st.selectbox("Property", sorted(type_df['Property'].unique()), key=f"prop_{i}")
                        prop_df = type_df[type_df['Property'] == prop]

                    st.markdown("**Room Quantities & Pax Assignment:**")
                    rc1, rc2, rc3, rc4 = st.columns(4)
                    with rc1: s_count = st.number_input("Single Rooms", min_value=0, step=1, key=f"s_count_{i}")
                    with rc2: d_count = st.number_input("Double Rooms", min_value=0, step=1, key=f"d_count_{i}")
                    with rc3: t_count = st.number_input("Triple Rooms", min_value=0, step=1, key=f"t_count_{i}")
                    
                    with rc4:
                        rem_n = total_nights - planned_nights
                        nights = st.number_input("Nights", min_value=1, max_value=max(1, rem_n), value=min(1, rem_n) if rem_n > 0 else 1, key=f"n_{i}")

                    assigned_at_this_camp = []
                    room_assignments = {"Single": [], "Double": [], "Triple": []}

                    def create_pax_selector(label, count, max_pax, camp_idx, type_key):
                        for r_idx in range(count):
                            available = [p for p in pax_needing_rooms if p not in assigned_at_this_camp]
                            with st.expander(f"➕ Add Pax: {label} Room {r_idx+1} (Limit {max_pax})"):
                                selected_in_room = []
                                for person in available:
                                    if st.checkbox(person, key=f"chk_{camp_idx}_{type_key}_{r_idx}_{person}"):
                                        selected_in_room.append(person)
                                
                                if len(selected_in_room) > max_pax:
                                    st.error(f"⚠️ Capacity Exceeded: Max {max_pax} allowed for {label}.")
                                
                                assigned_at_this_camp.extend(selected_in_room)
                                room_assignments[label].append(selected_in_room)

                    if s_count > 0: create_pax_selector("Single", s_count, 1, i, "s")
                    if d_count > 0: create_pax_selector("Double", d_count, 2, i, "d")
                    if t_count > 0: create_pax_selector("Triple", t_count, 3, i, "t")

                    if len(assigned_at_this_camp) != total_required_room_pax:
                        diff = total_required_room_pax - len(assigned_at_this_camp)
                        if diff > 0:
                            st.error(f"⚠️ Room assignment incomplete. Remaining people: {diff}")
                        else:
                            st.error(f"⚠️ Assignment mismatch. Over-allotted by: {abs(diff)} people.")
                    else:
                        st.success(f"✅ Configuration valid for {total_required_room_pax} people.")

                    planned_nights += nights
                    st.markdown('</div>', unsafe_allow_html=True)
                    camp_data.append({
                        "prop": prop, "loc": loc, "nights": nights, "df": prop_df,
                        "assignments": room_assignments,
                        "valid": (len(assigned_at_this_camp) == total_required_room_pax)
                    })

            if planned_nights < total_nights:
                st.warning(f"⚠️ {total_nights - planned_nights} nights remaining.")
                if st.button("➕ Add More Camps"):
                    st.session_state.camps_count += 1
                    st.rerun()
            elif planned_nights == total_nights:
                st.success("✅ All nights are allotted.")

                st.divider()
                
                # --- 6. ADDITIONAL CHARGES ---
                st.subheader("6. Additional Charges")
                if 'extra_items' not in st.session_state:
                    st.session_state.extra_items = [{'name': '', 'price': 0.0, 'qty': 1}]

                def add_item_row(): st.session_state.extra_items.append({'name': '', 'price': 0.0, 'qty': 1})
                def remove_item_row(index): st.session_state.extra_items.pop(index)

                for i_ex, item in enumerate(st.session_state.extra_items):
                    col1, col2, col3, col4 = st.columns([4, 2, 1, 0.5])
                    with col1: item['name'] = st.text_input("Item Name", value=item['name'], key=f"item_name_{i_ex}")
                    with col2: item['price'] = st.number_input("Price ($)", value=item['price'], min_value=0.0, step=1.0, key=f"item_price_{i_ex}")
                    with col3: item['qty'] = st.number_input("Qty", value=item['qty'], min_value=1, step=1, key=f"item_qty_{i_ex}")
                    with col4:
                        st.markdown("<br>", unsafe_allow_html=True)
                        if st.button("🗑️", key=f"remove_item_{i_ex}"):
                            remove_item_row(i_ex); st.rerun()

                st.button("➕ Add Item Row", on_click=add_item_row)
                
                st.divider()
                # --- 7. CALCULATION ENGINE (REPLACEMENT BLOCK) ---
                if st.button("🚀 GENERATE CALCULATION", type="primary"):
                    all_valid = all([c['valid'] for c in camp_data])
                    if not all_valid:
                        st.error("❌ Cannot generate: Some room assignments are missing or invalid.")
                    else:
                        try:
                            acc_total, park_total = 0.0, 0.0
                            acc_report, park_report = "", ""
                            calc_date = pd.to_datetime(travel_start)
                            iti_base_data = []
                            start_airport = AIRPORT_MAP.get(selected_country, "Nairobi")

                            # Calculate total extra charges from current data
                            extra_charges = sum(item['price'] * item['qty'] for item in st.session_state.extra_items)
                            extra_charges_details = [{'Item Name': item['name'], 'Price ($)': item['price'], 'Qty': item['qty']} 
                                                     for item in st.session_state.extra_items if item['name']]

                            for camp in camp_data:
                                for day_count in range(camp['nights']):
                                    # --- 1. Accommodation Engine ---
                                    a_mask = (camp['df']['Date From'] <= calc_date) & (camp['df']['Date To'] >= calc_date)
                                    if not any(a_mask):
                                        st.error(f"❌ Rate not found in Excel for {camp['prop']} on {calc_date.date()}")
                                        st.stop()
                                    
                                    rate_row = camp['df'][a_mask].iloc[0]
                                    day_total_acc_cost = 0.0
                                    detailed_math_parts = []
                                    adult_pax_count = 0
                                    current_adult_rate = 0.0

                                    for r_type, assignments in camp['assignments'].items():
                                        adult_rate_pp = float(rate_row[f"{r_type} (Cost Per Person/Per Night)"])
                                        if len(assignments) > 0 and adult_rate_pp == 0:
                                            st.error(f"❌ Rate is 0 for {r_type} room at {camp['prop']} on {calc_date.date()}"); st.stop()

                                        for room_pax_list in assignments:
                                            for person in room_pax_list:
                                                if "Adult" in person:
                                                    adult_pax_count += 1
                                                    current_adult_rate = adult_rate_pp 
                                                    day_total_acc_cost += adult_rate_pp
                                                else:
                                                    # CHILD CALCULATION
                                                    c_age = int(person.split("Age ")[1].replace(")", ""))
                                                    policy = df_child_policy[(df_child_policy['Property'] == camp['prop']) & 
                                                                             (df_child_policy['Age From'] <= c_age) & 
                                                                             (df_child_policy['Age To'] >= c_age)]
                                                    factor = float(policy.iloc[0]['Form Factor']) if not policy.empty else 1.0
                                                    day_total_acc_cost += (adult_rate_pp * factor)
                                                    child_id = person.split(" (")[0]
                                                    detailed_math_parts.append(f"{child_id} ({factor} * ${adult_rate_pp:,.0f})")

                                    math_string = f"({adult_pax_count} Adults * ${current_adult_rate:,.0f})"
                                    if detailed_math_parts:
                                        math_string += " + " + " + ".join(detailed_math_parts)

                                    # --- 2. Park Fee Logic ---
                                    p_mask_a = (df_park['Location'] == camp['loc']) & (df_park['Dates From'] <= calc_date) & (df_park['Dates To'] >= calc_date) & (df_park['Travellers  Category'] == 'Adult')
                                    p_rate_a = float(df_park[p_mask_a].iloc[0]['Park Fee Per Night Per Person in USD'])
                                    day_child_park_total = 0
                                    if has_children == "Yes":
                                        for c in child_data:
                                            p_mask_c = (df_park['Location'] == camp['loc']) & (df_park['Dates From'] <= calc_date) & (df_park['Dates To'] >= calc_date) & (df_park['Travellers  Category'] == 'Child') & (df_park['Age from'] <= c['age']) & (df_park['Age to'] >= c['age'])
                                            if not df_park[p_mask_c].empty:
                                                day_child_park_total += float(df_park[p_mask_c].iloc[0]['Park Fee Per Night Per Person in USD'])

                                    acc_total += day_total_acc_cost
                                    park_total += (p_rate_a * num_adults) + day_child_park_total
                                    acc_report += f"{calc_date.date()} | {camp['prop'][:12]} | {math_string} = ${day_total_acc_cost:,.2f}\n"
                                    park_report += f"{calc_date.date()} | {camp['loc'][:15]} | Adults: ${p_rate_a*num_adults:,.2f} + Kids: ${day_child_park_total:,.2f} = ${(p_rate_a*num_adults + day_child_park_total):,.2f}\n"

                                    current_meal = "LD" if len(iti_base_data) == 0 else "BLD"
                                    current_from = start_airport if len(iti_base_data) == 0 else iti_base_data[-1]["To"]
                                    iti_base_data.append({
                                        "Day": f"Day-{len(iti_base_data)+1}", "From": current_from, "To": camp['loc'],
                                        "Activities": "Airport Pickup / Transfer" if len(iti_base_data) == 0 else "Game Drive",
                                        "Accommodation": camp['prop'], "Meal Plan": current_meal
                                    })
                                    calc_date += timedelta(days=1)

                            iti_base_data.append({"Day": f"Day-{len(iti_base_data)+1}", "From": iti_base_data[-1]["To"], "To": start_airport, "Activities": "Airport Drop", "Accommodation": "End", "Meal Plan": "BL"})

                            # Final Totals
                            total_days_veh = (travel_end - travel_start).days + 1
                            veh_rate = float(df_veh.iloc[0]['Cost in USD/Per Day'])
                            total_veh_cost = veh_rate * total_days_veh * num_vehicles
                            comm_val = float(df_comm.iloc[0]['Commission Per Person (USD)'])
                            total_pax_count = num_adults + (len(child_data) if has_children == "Yes" else 0)
                            total_comm = comm_val * total_pax_count
                            grand_total = acc_total + park_total + total_veh_cost + total_comm + extra_charges

                            if not st.session_state.get('hide_details', False):
                                st.subheader("Quotation Breakdown")
                                st.markdown("#### 1. Accommodation (Detailed Calculation)")
                                st.code(f"{acc_report}Subtotal: ${acc_total:,.2f}")
                                st.markdown("#### 2. Park Fees")
                                st.code(f"{park_report}Subtotal: ${park_total:,.2f}")
                                st.markdown("#### 3. Vehicle, Commission & Additional Charges")
                                veh_math = f"{num_vehicles} Vehicle(s) x {total_days_veh} Days x ${veh_rate:,.2f} = ${total_veh_cost:,.2f}"
                                comm_math = f"{total_pax_count} Pax x ${comm_val} = ${total_comm:,.2f}"
                                extra_report = "".join([f"{i['Item Name']} (${i['Price ($)']:,.2f} x {i['Qty']}) = ${i['Price ($)']*i['Qty']:,.2f}\n" for i in extra_charges_details])
                                st.code(f"Vehicle: {veh_math}\nCommission: {comm_math}\n\nAdditional Charges:\n{extra_report}Total Additional: ${extra_charges:,.2f}")
                                st.markdown(f'<div class="white-total-box"><span class="total-title-text">TOTAL TRIP COST: ${grand_total:,.2f}</span><span class="per-person-text">COST PER ADULT: ${grand_total/num_adults:,.2f}</span></div>', unsafe_allow_html=True)
                            
                            st.session_state.last_quote = {"total": grand_total, "pp": grand_total/num_adults, "adults": num_adults, "country": selected_country, "iti": iti_base_data, "start": travel_start.strftime("%d/%m/%Y"), "end": travel_end.strftime("%d/%m/%Y"), "pkg": f"{total_nights+1}D/{total_nights}N", "vehicles": num_vehicles, "accommodation_summary": ", ".join([f"{c['prop']}" for c in camp_data])}
                            st.session_state.calculation_ready = True
                        except Exception as e:
                            st.error(f"Error: {e}")

if st.session_state.get('calculation_ready'):
    st.divider()
    st.subheader("📋 Itinerary Table")
    st.info("📝 **Note: You can edit the table below before downloading**\n* Check/modify meal plans\n* Add activities")
    client_name = st.text_input("Client Name", "Guest")
    edited_iti = st.data_editor(st.session_state.last_quote['iti'], num_rows="dynamic")
    
    with st.expander("🐾 Detailed Itinerary (Optional)", expanded=False):
        if 'detailed_iti' not in st.session_state: st.session_state.detailed_iti = [] 
        def add_iti_day(): st.session_state.detailed_iti.append({'day': f"Day {len(st.session_state.detailed_iti)+1}", 'details': ''})
        def remove_iti_day(index): st.session_state.detailed_iti.pop(index)
        for i, day_item in enumerate(st.session_state.detailed_iti):
            col1, col2, col3 = st.columns([1, 4, 0.5])
            with col1: day_item['day'] = st.text_input("Label", value=day_item['day'], key=f"det_day_{i}")
            with col2: day_item['details'] = st.text_area("Description", value=day_item['details'], key=f"det_desc_{i}")
            with col3: 
                if st.button("🗑️", key=f"rem_det_{i}"): remove_iti_day(i); st.rerun()
        st.button("➕ Add Day", on_click=add_iti_day)
    
    if st.button("📝 Prepare Word Document"):
        q = st.session_state.last_quote
        
        stay_details = []
        for camp in camp_data:
            rooms = []
            if camp['assignments']['Single']: rooms.append(f"{len(camp['assignments']['Single'])} Single")
            if camp['assignments']['Double']: rooms.append(f"{len(camp['assignments']['Double'])} Double")
            if camp['assignments']['Triple']: rooms.append(f"{len(camp['assignments']['Triple'])} Triple")
            room_str = ", ".join(rooms[:-1]) + " and " + rooms[-1] if len(rooms) > 1 else (rooms[0] if rooms else "")
            stay_details.append(f"{room_str} at {camp['prop']} for {camp['nights']} night(s)")
        
        extra_names = [item['name'].strip() for item in st.session_state.extra_items if item['name'].strip() and item['price'] > 0]
        extras_str = ", ".join(extra_names[:-1]) + " and " + extra_names[-1] if len(extra_names) > 1 else (extra_names[0] if extra_names else "")

        doc_params = {"client": client_name, "country": q['country'], "pkg": q['pkg'], "code": f"{client_name[:3].upper()}_{q['country'][:3].upper()}_{datetime.now().strftime('%d%m%Y')}", "start": q['start'], "end": q['end'], "iti": edited_iti, "adults": q['adults'], "total": q['total'], "pp": q['pp'], "vehicles": q['vehicles'], "accommodation_summary": ", ".join(stay_details), "extras_summary": extras_str, "detailed_iti": [d for d in st.session_state.detailed_iti if d['details'].strip()]}
        word_bytes = generate_word_quotation(doc_params)
        st.success("✅ Quotation Generated Successfully!")
        st.download_button("📥 Download Quote", word_bytes, f"Quote_{client_name}.docx")