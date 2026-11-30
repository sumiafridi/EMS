import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { supabase } from "./lib/supabase";
import { calculateDemand, type DataRow, type Station } from "./domain/election";

type District={id:string;name:string;code:string};
type StationRow={id:string;source_key?:string|null;tehsil_id:string|null;ps_number:string|null;nc_vc_ps_number:string|null;tehsil_ps_number:number|null;name:string;station_type:string|null;male_booths:number|null;female_booths:number|null;male_voters:number|null;female_voters:number|null;source_data:DataRow};
const required=["District","Tehsil","Council Type (NC / VC)","Council No","Council Name","PS No","No & Name of Polling Station","PS Type (Male / Female / Combined)","Census Block Code","Booths Male","Booths Female","Male Voters (block)","Female Voters (block)"];
const chunkSize=20;

export default function App(){
 const [session,setSession]=useState<any>(null),[email,setEmail]=useState(""),[districts,setDistricts]=useState<District[]>([]),[districtId,setDistrictId]=useState(""),[section,setSection]=useState("Overview");
 const [isGlobalAdmin,setIsGlobalAdmin]=useState(false),[globalSettings,setGlobalSettings]=useState<any[]>([]),[globalSettingsDraft,setGlobalSettingsDraft]=useState<Record<string,{value:string;locked:boolean}>>({}),[newGlobalKey,setNewGlobalKey]=useState(""),[newGlobalValue,setNewGlobalValue]=useState("");
 const [districtSettingKeys,setDistrictSettingKeys]=useState<string[]>([]);
 const [rows,setRows]=useState<DataRow[]>([]),[stations,setStations]=useState<StationRow[]>([]),[counts,setCounts]=useState({tehsils:0,stations:0,blocks:0,allocations:0,allocatedBlocks:0,linkedStations:0}),[opsCounts,setOpsCounts]=useState({staff:0,trainers:0,venues:0,rules:0,plans:0,settings:0,assignments:0,reserves:0,batches:0,participants:0,attendance:0});
 const [staffRecords,setStaffRecords]=useState<any[]>([]),[trainerRecords,setTrainerRecords]=useState<any[]>([]),[venueRecords,setVenueRecords]=useState<any[]>([]),[assignmentRecords,setAssignmentRecords]=useState<any[]>([]),[reserveRecords,setReserveRecords]=useState<any[]>([]),[batchRecords,setBatchRecords]=useState<any[]>([]),[participantRecords,setParticipantRecords]=useState<any[]>([]),[attendanceRecords,setAttendanceRecords]=useState<any[]>([]),[ruleRecords,setRuleRecords]=useState<any[]>([]),[trainingPlanRecords,setTrainingPlanRecords]=useState<any[]>([]),[blockRecords,setBlockRecords]=useState<any[]>([]),[allocationRecords,setAllocationRecords]=useState<any[]>([]),[allocationTargets,setAllocationTargets]=useState<Record<string,string>>({});
 const [notice,setNotice]=useState("Connecting to Supabase…"),[busy,setBusy]=useState(false),[issues,setIssues]=useState<string[]>([]);
 const [trainerSavingIds,setTrainerSavingIds]=useState<Set<string>>(()=>new Set());
 const [attendanceSelectedIds,setAttendanceSelectedIds]=useState<Set<string>>(()=>new Set());
 const [attendanceBatchFilter,setAttendanceBatchFilter]=useState("all"),[attendanceGroupFilter,setAttendanceGroupFilter]=useState("all"),[attendanceSearch,setAttendanceSearch]=useState("");
 const [trainingBatchGenderFilter,setTrainingBatchGenderFilter]=useState("all"),[trainingBatchGroupFilter,setTrainingBatchGroupFilter]=useState("all"),[trainingBatchSearch,setTrainingBatchSearch]=useState("");
 const [attendanceSaving,setAttendanceSaving]=useState(false);
 const [manualBatchOpen,setManualBatchOpen]=useState(false),[manualBatchGroup,setManualBatchGroup]=useState("APO + PO combined"),[manualBatchGender,setManualBatchGender]=useState("Male"),[manualBatchDate,setManualBatchDate]=useState(""),[manualBatchVenueId,setManualBatchVenueId]=useState(""),[manualBatchTrainerId,setManualBatchTrainerId]=useState(""),[manualBatchTrainer2Id,setManualBatchTrainer2Id]=useState(""),[manualBatchCapacity,setManualBatchCapacity]=useState("40"),[manualBatchSearch,setManualBatchSearch]=useState(""),[manualBatchSession,setManualBatchSession]=useState("Morning");
 const [manualBatchSelectedIds,setManualBatchSelectedIds]=useState<Set<string>>(()=>new Set());

 const input=useRef<HTMLInputElement>(null),legacyInput=useRef<HTMLInputElement>(null),uploadInput=useRef<HTMLInputElement>(null);
 const [uploadRows,setUploadRows]=useState<Record<string,any[]>>({});
 const [uploadFileName,setUploadFileName]=useState("");
 const [uploadWarnings,setUploadWarnings]=useState<string[]>([]);
 const [uploadRecords,setUploadRecords]=useState<any[]>([]);
  const [importHistory,setImportHistory]=useState<any[]>([]),[persistentImportIssues,setPersistentImportIssues]=useState<any[]>([]);
 const [settingsDraft,setSettingsDraft]=useState<Record<string,string>>({});
 const [ruleEdits,setRuleEdits]=useState<Record<string,any>>({});
 const [trainingDraft,setTrainingDraft]=useState<Record<string,string>>({});
 const [problemFilter,setProblemFilter]=useState(""),[recordSearch,setRecordSearch]=useState(""),[allocationSearch,setAllocationSearch]=useState("");
 const [newDistrictName,setNewDistrictName]=useState("");
 const [newDistrictCode,setNewDistrictCode]=useState("");
 const [recordModal,setRecordModal]=useState<{kind:string;record:any|null}|null>(null);
 const [recordDraft,setRecordDraft]=useState<Record<string,string>>({});
 const [reportSearch,setReportSearch]=useState("");
 const [reportTehsil,setReportTehsil]=useState("");
 const [packingTehsil,setPackingTehsil]=useState("");
 const [packingIndex,setPackingIndex]=useState(0);
 const uploadConfig:Record<string,{table:string;title:string;description:string;headers:string[];required:string[]}> = {
  "Staff Data":{table:"election_staff",title:"Staff Data / Employee Roster",description:"Import the employee roster. Matching uses source S.No or a reviewed staff profile; CNIC is validated and duplicate CNICs are flagged, never auto-merged.",headers:["S.No","Tehsil","Name of Officer/Official","Gender","CNIC #","Department","Designation","BPS","Place of Posting","Qualification","Date of Retirement","Mobile #","Availability (Y/N)","Remarks"],required:["Tehsil","Name of Officer/Official","Gender","Designation"]},
  "Master Trainers":{table:"master_trainers",title:"Master Trainers",description:"Upload male and female master trainers. Matching uses trainer name, gender and designation; duplicate CNICs are flagged and never auto-merged.",headers:["S.No","Master Trainer Name","Designation","BPS","CNIC","Gender","Department","Mobile Number","Assigned Training Category","Verification Status","Availability Status","Remarks"],required:["Master Trainer Name","Gender","Designation","Department"]},
  "Training Venues":{table:"training_venues",title:"Training Venues / Classrooms",description:"Each row represents one room/classroom. Venue, classroom, gender, capacity, availability and session dates are mapped to scheduling fields and preserved in source_data.",headers:["Gender","Venue Name","Venue Address","Classroom Name/No.","Maximum Capacity","Availability (Yes/No)","Available Sessions","Available From","Available To"],required:["Gender","Venue Name","Classroom Name/No.","Maximum Capacity","Availability (Yes/No)"]},
  "Demand Rules":{table:"demand_rules",title:"Staffing Demand Rules",description:"Import role, station type, gender, basis, posts per unit, adjustment and active status.",headers:["Duty Role","Station Type","Required Gender","Basis","Posts per Unit","Adjustment per Station","Active","Rule Key"],required:["Duty Role","Posts per Unit"]},
  "Training Plans":{table:"training_plans",title:"Training Programme Definitions",description:"Import programme type, name, dates, duration and batch capacity. These are programme definitions, not generated batches.",headers:["Plan Type","Plan Name","Start Date","End Date","Duration Days","Batch Capacity"],required:["Plan Type"]},
  "District Settings":{table:"district_settings",title:"District Settings",description:"Import district configuration key/value pairs. Values are parsed as JSON when valid.",headers:["Setting Key","Setting Value"],required:["Setting Key"]},
  "Training Settings":{table:"district_settings",title:"Training Settings",description:"Import training configuration key/value pairs. Keys are stored with the training: prefix.",headers:["Training Setting Key","Training Setting Value"],required:["Training Setting Key"]},
 };
 const activeDistrict=districts.find(d=>d.id===districtId);
 const calculated=useMemo(()=>calculateDemand(stations.map((s,i):Station=>{const d=s.source_data||{};const tn=Number(s.tehsil_ps_number)||i+1;const cn=Number(s.nc_vc_ps_number||s.ps_number)||i+1;return {id:s.id,sNo:i+1,district:String(d.District??""),tehsil:String(d.Tehsil??""),councilType:String(d["Council Type (NC / VC)"]??""),councilNo:String(d["Council No"]??""),councilName:String(d["Council Name"]??""),psNo:String(s.nc_vc_ps_number||s.ps_number||""),sourceTehsilPsNo:String(d["Tehsil PS No"]??""),sourceNcVcPsNo:String(d["NC/VC PS No"]??""),stationName:s.name,psType:s.station_type||String(d["PS Type (Male / Female / Combined)"]??""),boothsMale:Number(s.male_booths??0),boothsFemale:Number(s.female_booths??0),maleVoters:Number(s.male_voters??0),femaleVoters:Number(s.female_voters??0),blockCount:0,blocks:[],tehsilStationNo:tn,ncVcStationNo:cn,tehsilPollingStationNo:tn,ncVcPollingStationNo:cn};}),(ruleRecords.length?ruleRecords.filter(r=>r.is_active!==false).map(r=>r.rule_data&&Object.keys(r.rule_data).length?r.rule_data:r):undefined)),[stations,ruleRecords]);

 const attendanceToday=(()=>{const d=new Date();return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");})();
 const activeTrainingStaffIds=useMemo(()=>new Set(participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase())).map((p:any)=>p.staff_id)),[participantRecords]);

 const effectiveAttendanceRows=useMemo(()=>{
  const active=participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase()));
  const staffById=new Map(staffRecords.map((x:any)=>[x.id,x])),batchById=new Map(batchRecords.map((x:any)=>[x.id,x])),attendanceByParticipant=new Map(attendanceRecords.map((x:any)=>[x.participant_id,x]));
  return active.map((p:any)=>{
   const st=staffById.get(p.staff_id),b=batchById.get(p.batch_id),a=attendanceByParticipant.get(p.id),gender=String(st?.gender||p.participant_data?.gender||"").toLowerCase().startsWith("f")?"Female":"Male",role=String(p.participant_data?.role||"—"),name=String(st?.name||p.participant_data?.staff_name||"");
   const savedStatus=String(a?.status||"").toLowerCase(),trainingDate=String(b?.training_date||"").slice(0,10),autoAbsent=(!savedStatus||savedStatus==="pending")&&!!trainingDate&&trainingDate<attendanceToday,effectiveStatus=autoAbsent?"Absent":(a?.status||"Pending");
   return {p,st,b,a,gender,role,name,effectiveStatus,autoAbsent};
  });
 },[participantRecords,staffRecords,batchRecords,attendanceRecords,attendanceToday]);
 const attendanceActiveStaffIds=useMemo(()=>new Set(participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase())).map((p:any)=>p.staff_id).filter(Boolean)),[participantRecords]);
 const attendancePlannedSeats=batchRecords.reduce((n:number,b:any)=>n+Number(b.batch_data?.required_seats||0),0);
 const attendanceDeclaredAssignedSeats=batchRecords.reduce((n:number,b:any)=>n+Number(b.batch_data?.assigned_seats||0),0);
 const attendanceGroupKey=(row:any)=>{const g=String(row?.gender_group||row?.gender||"").toLowerCase(),r=String(row?.role_group||"").toLowerCase();return g==="male"?(r.includes("presiding")?"male_pres":"male_apo"):(r.includes("presiding")?"female_pres":"female_apo");};
 const attendanceBatchOptions=useMemo(()=>[...batchRecords].filter((b:any)=>attendanceGroupFilter==="all"||attendanceGroupKey(b)===attendanceGroupFilter).sort((a:any,b:any)=>String(a.batch_number??"").localeCompare(String(b.batch_number??""),undefined,{numeric:true})),[batchRecords,attendanceGroupFilter]);
 const attendanceView=useMemo(()=>{
  const q=attendanceSearch.trim().toLowerCase();
  return effectiveAttendanceRows
   .filter((x:any)=>(attendanceGroupFilter==="all"||attendanceGroupKey(x.b)===attendanceGroupFilter)&&(attendanceBatchFilter==="all"||x.p.batch_id===attendanceBatchFilter)&&(!q||[x.name,x.st?.cnic,x.role,x.gender,x.b?.batch_number,x.st?.source_data?.Tehsil].join(" ").toLowerCase().includes(q)))
   .sort((x:any,y:any)=>String(x.b?.batch_number??"").localeCompare(String(y.b?.batch_number??""),undefined,{numeric:true})||x.gender.localeCompare(y.gender)||x.role.localeCompare(y.role)||x.name.localeCompare(y.name));
 },[effectiveAttendanceRows,attendanceGroupFilter,attendanceBatchFilter,attendanceSearch]);
 const demand=calculated.reduce((n,s)=>n+s.totalDemand,0);
 const maleVoterTotal=stations.reduce((n,s)=>n+Number(s.male_voters||0),0);
 const femaleVoterTotal=stations.reduce((n,s)=>n+Number(s.female_voters||0),0);
 const totalVoterTotal=maleVoterTotal+femaleVoterTotal;
 const tehsilOrder=useMemo(()=>[...new Set(stations.map(s=>String(s.source_data?.Tehsil??"").trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,undefined,{numeric:true,sensitivity:"base"})),[stations]);
 const sortedStations=useMemo(()=>[...stations].sort((a,b)=>{
  const ad=a.source_data||{},bd=b.source_data||{};
  const at=String(ad.Tehsil??""),bt=String(bd.Tehsil??"");
  const tehsilCompare=at.localeCompare(bt,undefined,{numeric:true,sensitivity:"base"});
  if(tehsilCompare)return tehsilCompare;
  const n=(v:unknown)=>{const x=Number(String(v??"").replace(/,/g,""));return Number.isFinite(x)?x:Number.MAX_SAFE_INTEGER;};
  const tehsilNoCompare=n(a.tehsil_ps_number)-n(b.tehsil_ps_number);
  if(tehsilNoCompare)return tehsilNoCompare;
  const councilTypeCompare=String(ad["Council Type (NC / VC)"]??"").localeCompare(String(bd["Council Type (NC / VC)"]??""),undefined,{numeric:true,sensitivity:"base"});
  if(councilTypeCompare)return councilTypeCompare;
  const councilCompare=String(ad["Council No"]??"").localeCompare(String(bd["Council No"]??""),undefined,{numeric:true,sensitivity:"base"});
  if(councilCompare)return councilCompare;
  return String(a.nc_vc_ps_number??a.ps_number??"").localeCompare(String(b.nc_vc_ps_number??b.ps_number??""),undefined,{numeric:true,sensitivity:"base"});
 }),[stations]);

 useEffect(()=>{supabase.auth.getSession().then(({data})=>setSession(data.session));const {data:{subscription}}=supabase.auth.onAuthStateChange((_e,s)=>setSession(s));return()=>subscription.unsubscribe();},[]);
 useEffect(()=>{if(session){loadDistricts();loadUserPermissions();}},[session]);
 useEffect(()=>{if(session&&districtId)loadDistrictData();},[session,districtId]);
 // Keep every open page on the same current district snapshot. Imports and edits
 // made from another page/session are coalesced into one full relational refresh.
 useEffect(()=>{
  if(!session||!districtId)return;
  const tables=[
   "election_tehsils","election_councils","polling_stations","census_blocks",
   "block_station_allocations","polling_booths","election_staff","master_trainers",
   "training_venues","training_rooms","district_settings","demand_rules",
   "training_plans","training_batches","training_participants","training_attendance",
   "staff_assignments","reserve_staff","data_imports","import_issues","district_app_state"
  ];
  let refreshTimer:ReturnType<typeof setTimeout>|null=null;
  const scheduleRefresh=()=>{
   if(refreshTimer)clearTimeout(refreshTimer);
   refreshTimer=setTimeout(()=>{refreshTimer=null;void loadDistrictData();},350);
  };
  let channel=supabase.channel("district-live-"+districtId);
  for(const table of tables){
   channel=channel.on("postgres_changes",{
    event:"*",schema:"public",table,filter:"district_id=eq."+districtId
   },scheduleRefresh);
  }
  channel=channel.on("postgres_changes",{event:"*",schema:"public",table:"global_election_settings"},scheduleRefresh);
  channel.subscribe();
  return ()=>{
   if(refreshTimer)clearTimeout(refreshTimer);
   void supabase.removeChannel(channel);
  };
 },[session,districtId]);
 useEffect(()=>{if(session&&districtId&&uploadConfig[section]){(async()=>{const q=await fetchAllDistrictRows(uploadConfig[section].table,"*",districtId);if(!q.error)setUploadRecords(q.data||[]);})();}},[session,districtId,section]);
 async function loadUserPermissions(){if(!session?.user?.id){setIsGlobalAdmin(false);return;}const {data,error}=await supabase.from("user_profiles").select("is_global_admin").eq("user_id",session.user.id).maybeSingle();if(error){setIsGlobalAdmin(false);setNotice("Could not verify administrator permissions: "+error.message);return;}setIsGlobalAdmin(data?.is_global_admin===true);}
 async function loadDistricts(){const {data,error}=await supabase.from("districts").select("id,name,code").eq("is_active",true).order("name");if(error){setNotice("District access error: "+error.message);return;}setDistricts(data||[]);if(!districtId&&data?.length)setDistrictId(data.find(d=>d.name==="Kohat")?.id||data[0].id);}
 async function beginImportAudit(importType:string,filename:string,rowCount:number){
   const {data,error}=await supabase.from("data_imports").insert({district_id:districtId,import_type:importType,filename,row_count:rowCount,status:"Processing",created_by:session?.user?.id||null,summary:{started_at:new Date().toISOString()}}).select("id").single();
   if(error)throw new Error("Could not create import history: "+error.message);
   return String(data.id);
  }
  async function persistImportIssues(importId:string,entity:string,messages:string[],sourceRows:any[]){
   const records=messages.map(message=>{
    const match=message.match(/Excel row (\d+):\s*(.*)/i),rowNumber=match?Number(match[1]):null;
    const source=sourceRows.find((r:any)=>Number(r.__excel_row)===rowNumber)||(rowNumber?sourceRows[rowNumber-2]:null)||{};
    const sourceRow=Object.fromEntries(Object.entries(source).filter(([k])=>k!=="__excel_row"));
    return {district_id:districtId,import_id:importId,row_number:rowNumber,severity:"warning",entity,message:match?match[2]:message,source_row:sourceRow};
   });
   for(let i=0;i<records.length;i+=200){const {error}=await supabase.from("import_issues").insert(records.slice(i,i+200));if(error)throw new Error("Could not save import validation issues: "+error.message);}
   return records.length;
  }
  async function finishImportAudit(importId:string,status:string,summary:Record<string,any>){
   const {error}=await supabase.from("data_imports").update({status,summary:{...summary,completed_at:new Date().toISOString()}}).eq("id",importId).eq("district_id",districtId);
   if(error)throw new Error("Import data was saved but its history could not be updated: "+error.message);
  }
  let districtReadActive=0;const districtReadWaiters:Array<()=>void>=[];
 async function withDistrictReadSlot<T>(task:()=>Promise<T>):Promise<T>{if(districtReadActive>=3)await new Promise<void>(resolve=>districtReadWaiters.push(resolve));districtReadActive++;try{return await task();}finally{districtReadActive--;districtReadWaiters.shift()?.();}}
 async function fetchAllDistrictRows(table:string,columns:string,district:string){
  const data:any[]=[];let count:number|null=null;let offset=0;const pageSize=500;
  while(true){
   const q:any=await withDistrictReadSlot<any>(()=> (supabase as any).from(table).select(columns).eq("district_id",district).order("id",{ascending:true}).range(offset,offset+pageSize-1));
   if(q.error)return {data,count,error:{...q.error,message:table+": "+q.error.message}};
   data.push(...(q.data||[]));count=q.count??count;
   if((q.data||[]).length<pageSize)break;
   offset+=pageSize;
  }
  return {data,count:count??data.length,error:null};
 }
 async function loadDistrictData():Promise<boolean>{
  setNotice("Loading district records from Supabase…");
  const globalSettingsQ=await supabase.from("global_election_settings").select("setting_key,setting_value,is_locked").order("setting_key");
  // Global Super Admin settings are optional for district operations. A permission
  // error here must never prevent the selected district's own records from loading.
  const readableGlobalSettings=globalSettingsQ.error?[]:(globalSettingsQ.data||[]);
  setGlobalSettings(readableGlobalSettings);
  setGlobalSettingsDraft(Object.fromEntries(readableGlobalSettings.map((r:any)=>[r.setting_key,{value:typeof r.setting_value==="string"?r.setting_value:JSON.stringify(r.setting_value??""),locked:!!r.is_locked}])));
  const [t,c,s,b,a,staffCount,trainerCount,venueCount,ruleCount,planCount,settingsCount,assignmentCount,reserveCount,batchCount,participantCount,attendanceCount,importsQ,issuesQ]=await Promise.all([
   supabase.from("election_tehsils").select("id",{count:"exact",head:true}).eq("district_id",districtId),
   supabase.from("election_councils").select("id",{count:"exact",head:true}).eq("district_id",districtId),
   fetchAllDistrictRows("polling_stations","id,source_key,tehsil_id,ps_number,nc_vc_ps_number,tehsil_ps_number,name,station_type,male_booths,female_booths,male_voters,female_voters,source_data",districtId),
   fetchAllDistrictRows("census_blocks","id,block_code,male_voters,female_voters,source_data",districtId),
   fetchAllDistrictRows("block_station_allocations","id,block_id,station_id,gender_group,allocation_data",districtId),
   fetchAllDistrictRows("election_staff","id,tehsil_id,source_staff_id,name,gender,cnic,mobile,department,designation,bps_text,availability,place_of_posting,qualification,date_of_retirement,remarks,source_data",districtId),
   fetchAllDistrictRows("master_trainers","id,name,gender,cnic,mobile,designation,department,bps_text,trainer_id,assigned_training_category,availability_status,remarks,is_placeholder,source_data",districtId),
   fetchAllDistrictRows("training_venues","id,name,address,capacity,venue_address,gender_group,classroom,availability,available_sessions,available_from,available_to,source_data",districtId),
   fetchAllDistrictRows("demand_rules","id,role,station_type,gender,basis,per_unit,adjustment,is_active,is_locked,rule_data",districtId),
   fetchAllDistrictRows("training_plans","id,plan_type,name,start_date,end_date,duration_days,batch_capacity,plan_data",districtId),
   fetchAllDistrictRows("district_settings","id,setting_key,setting_value,is_locked",districtId),
   fetchAllDistrictRows("staff_assignments","id,staff_id,station_id,role,assignment_status,assignment_data",districtId),
   fetchAllDistrictRows("reserve_staff","id,staff_id,reserve_role,reserve_status,reserve_data",districtId),
   fetchAllDistrictRows("training_batches","id,plan_id,batch_number,training_date,start_time,end_time,gender_group,role_group,venue_id,room_id,capacity,batch_data",districtId),
   fetchAllDistrictRows("training_participants","id,plan_id,batch_id,staff_id,status,participant_data",districtId),
   fetchAllDistrictRows("training_attendance","id,participant_id,attendance_date,status,remarks",districtId),
   fetchAllDistrictRows("data_imports","id,import_type,filename,row_count,status,summary,created_at",districtId),
   fetchAllDistrictRows("import_issues","id,import_id,row_number,severity,entity,message,source_row,created_at",districtId)
  ]);
  const err=[t.error,c.error,s.error,b.error,a.error,staffCount.error,trainerCount.error,venueCount.error,ruleCount.error,planCount.error,settingsCount.error,assignmentCount.error,reserveCount.error,batchCount.error,participantCount.error,attendanceCount.error,importsQ.error,issuesQ.error].find(Boolean);if(err){setNotice("Could not load district data: "+err.message+". No records were deleted; retry refresh after the database settles.");return false;}
  setImportHistory([...(importsQ.data||[])].sort((a:any,b:any)=>String(b.created_at||"").localeCompare(String(a.created_at||""))));setPersistentImportIssues(issuesQ.data||[]);
  setStations((s.data||[]) as StationRow[]);
  setRows((b.data||[]).map(x=>x.source_data as DataRow).filter(Boolean));setBlockRecords(b.data||[]);setAllocationRecords(a.data||[]);setAllocationTargets({});
  setCounts({tehsils:t.count||0,stations:s.count||0,blocks:b.count||0,allocations:a.count||0,allocatedBlocks:new Set((a.data||[]).map(x=>x.block_id)).size,linkedStations:new Set((a.data||[]).map(x=>x.station_id).filter(Boolean)).size});
  setStaffRecords(staffCount.data||[]);setRuleRecords(ruleCount.data||[]);setTrainingPlanRecords(planCount.data||[]);
  const generalSettings:Record<string,string>={},trainingSettings:Record<string,string>={};(globalSettingsQ.data||[]).forEach((r:any)=>{const key=String(r.setting_key||""),value=typeof r.setting_value==="string"?r.setting_value:JSON.stringify(r.setting_value??"");if(key.startsWith("training:"))trainingSettings[key.slice(9)]=value;else generalSettings[key]=value;});(settingsCount.data||[]).forEach((r:any)=>{const key=String(r.setting_key||""),value=typeof r.setting_value==="string"?r.setting_value:JSON.stringify(r.setting_value??"");if(key.startsWith("training:"))trainingSettings[key.slice(9)]=value;else generalSettings[key]=value;});(globalSettingsQ.data||[]).filter((r:any)=>r.is_locked).forEach((r:any)=>{const key=String(r.setting_key||""),value=typeof r.setting_value==="string"?r.setting_value:JSON.stringify(r.setting_value??"");if(key.startsWith("training:"))trainingSettings[key.slice(9)]=value;else generalSettings[key]=value;});if(generalSettings["Form-II Right-Side Vertical Instruction"]===undefined)generalSettings["Form-II Right-Side Vertical Instruction"]="";setDistrictSettingKeys((settingsCount.data||[]).map((r:any)=>String(r.setting_key)));setSettingsDraft(generalSettings);setTrainingDraft(trainingSettings);setTrainerRecords(trainerCount.data||[]);setVenueRecords(venueCount.data||[]);setAssignmentRecords(assignmentCount.data||[]);setReserveRecords(reserveCount.data||[]);setBatchRecords(batchCount.data||[]);setParticipantRecords(participantCount.data||[]);setAttendanceRecords(attendanceCount.data||[]);
  setOpsCounts({staff:staffCount.count||0,trainers:trainerCount.count||0,venues:venueCount.count||0,rules:ruleCount.count||0,plans:planCount.count||0,settings:settingsCount.count||0,assignments:assignmentCount.count||0,reserves:reserveCount.count||0,batches:batchCount.count||0,participants:participantCount.count||0,attendance:attendanceCount.count||0});
  setNotice("Connected to Supabase · "+(activeDistrict?.name||"District")+" data loaded from PostgreSQL.");return true;
 }
 async function deletePollingStation(st:any){
  if(!confirm("Delete polling station '"+st.name+"'? A station with block allocations or duty assignments cannot be deleted."))return;
  setBusy(true);try{const [a,d]=await Promise.all([supabase.from("block_station_allocations").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("station_id",st.id),supabase.from("staff_assignments").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("station_id",st.id)]);if(a.error||d.error)throw a.error||d.error;if((a.count||0)+(d.count||0)>0)throw new Error("This station still has block allocations or duty assignments. Move its blocks and resolve assignments first.");const {data:deleted,error}=await supabase.from("polling_stations").delete().eq("id",st.id).eq("district_id",districtId).select("id");if(error)throw error;if(!deleted?.length)throw new Error("No polling station was deleted; it may already be removed or access was denied.");const numbering=await supabase.rpc("refresh_polling_station_numbers",{p_district_id:districtId});if(numbering.error)throw numbering.error;await loadDistrictData();setNotice("Polling station deleted and station numbering refreshed.");}catch(e){setNotice("Station deletion blocked: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function moveBlockAllocation(a:any,targetId:string){
  if(!targetId||targetId===a.station_id)return;const target=stations.find(x=>x.id===targetId);if(!target)return;
  if(!confirm("Move this "+(a.gender_group||"Combined")+" block allocation to "+target.name+"? Database rules will reject gender conflicts."))return;
  setBusy(true);try{const {data:updated,error}=await supabase.from("block_station_allocations").update({station_id:targetId}).eq("id",a.id).eq("district_id",districtId).select("id").maybeSingle();if(error)throw error;if(!updated?.id)throw new Error("No allocation was moved; refresh the page and try again.");await loadDistrictData();setNotice("Block allocation moved; district summaries refreshed.");}catch(e){setNotice("Block move rejected: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function deleteBlockAllocation(a:any){
  const block=blockRecords.find(x=>x.id===a.block_id),station=stations.find(x=>x.id===a.station_id);
  if(!confirm("Remove the "+(a.gender_group||"Combined")+" allocation of block "+(block?.block_code||"")+" from "+(station?.name||"this station")+"? The census block itself will remain."))return;
  setBusy(true);try{const {data:deleted,error}=await supabase.from("block_station_allocations").delete().eq("id",a.id).eq("district_id",districtId).select("id");if(error)throw error;if(!deleted?.length)throw new Error("No allocation was removed; it may already be deleted.");await loadDistrictData();setNotice("Block allocation removed. Station voter totals were recalculated by the database.");}catch(e){setNotice("Allocation could not be removed: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function addBlockAllocation(){editMasterRecord("Block Allocations");}
 async function addCensusBlock(){editMasterRecord("Census Blocks");}
 async function deleteCensusBlock(b:any){if(!confirm("Delete census block "+(b.block_code||"")+"? Linked allocations must be removed first."))return;setBusy(true);try{const q=await supabase.from("block_station_allocations").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("block_id",b.id);if(q.error)throw q.error;if((q.count||0)>0)throw new Error("This block is allocated to a polling station. Remove its allocation links first.");const {data:deleted,error}=await supabase.from("census_blocks").delete().eq("id",b.id).eq("district_id",districtId).select("id");if(error)throw error;if(!deleted?.length)throw new Error("No census block was deleted; it may already be removed.");await loadDistrictData();setNotice("Census block deleted.");}catch(e){setNotice("Block deletion blocked: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}}
 async function addPollingStation(){editMasterRecord("Polling Stations");}
 async function editPollingStation(st:any){editMasterRecord("Polling Stations",st);}
 function editMasterRecord(kind:string,r?:any){
  const src=r?.source_data||r?.rule_data||r?.plan_data||{};
  let draft:Record<string,string>={};
  if(kind==="Staff Data")draft={"S.No":String(r?.source_staff_id??src["S.No"]??""),"Name":String(r?.name??src["Name of Officer/Official"]??""),"Gender":String(r?.gender??src.Gender??""),"CNIC":String(r?.cnic??src["CNIC #"]??""),"BPS":String(r?.bps_text??src.BPS??""),"Department":String(r?.department??src.Department??""),"Designation":String(r?.designation??src.Designation??""),"Mobile":String(r?.mobile??src["Mobile #"]??""),"Place of Posting":String(r?.place_of_posting??src["Place of Posting"]??""),"Qualification":String(r?.qualification??src["Qualification"]??""),"Date of Retirement":String(r?.date_of_retirement??src["Date of Retirement"]??""),"Tehsil":String(src.Tehsil??""),"Availability":String(r?.availability??src["Availability (Y/N)"]??"Y"),"Remarks":String(r?.remarks??src.Remarks??"")};
  else if(kind==="Master Trainers")draft={"Name":String(r?.name??src["Master Trainer Name"]??""),"Gender":String(r?.gender??src.Gender??""),"CNIC":String(r?.cnic??src.CNIC??""),"Mobile":String(r?.mobile??src["Mobile Number"]??""),"Department":String(r?.department??src.Department??""),"Designation":String(r?.designation??src.Designation??""),"BPS":String(r?.bps_text??src.BPS??"")};
  else if(kind==="Training Venues")draft={"Venue Name":String(r?.name??src["Venue Name"]??""),"Classroom":String(r?.classroom??src.classroom??src["Classroom Name/No."]??""),"Gender":String(r?.gender_group??src.gender??src.Gender??""),"Capacity":String(r?.capacity??src["Maximum Capacity"]??""),"Availability":String(r?.availability??src.availability??src["Availability (Yes/No)"]??"Yes"),"Sessions":String(r?.available_sessions??src.sessions??src["Available Sessions"]??"Both"),"Available From":String(r?.available_from??src.available_from??src["Available From"]??""),"Available To":String(r?.available_to??src.available_to??src["Available To"]??"")};
  else if(kind==="Demand Rules")draft={"Duty Role":String(r?.role??src["Duty Role"]??""),"Station Type":String(r?.station_type??src["Station Type"]??""),"Required Gender":String(r?.gender??src["Required Gender"]??""),"Basis":String(r?.basis??src.Basis??""),"Posts per Unit":String(r?.per_unit??src["Posts per Unit"]??""),"Adjustment per Station":String(r?.adjustment??src["Adjustment per Station"]??""),"Active":String(r?.is_active??true)};
  else if(kind==="Census Blocks"){const sd=r?.source_data||{};draft={"Census Block Code":String(r?.block_code??sd["Census Block Code"]??""),"Tehsil":String(sd.Tehsil??""),"Male Voters":String(r?.male_voters??0),"Female Voters":String(r?.female_voters??0)};}
  else if(kind==="Block Allocations")draft={"Census Block Code":String(r?.block_id?blockRecords.find(x=>x.id===r.block_id)?.block_code??"":""),"Destination Station ID":String(r?.station_id??"")};
  else if(kind==="Polling Stations"){const sd=r?.source_data||{};draft={"Tehsil":String(sd.Tehsil??""),"Council Type":String(sd["Council Type (NC / VC)"]??"VC"),"Council Number":String(sd["Council No"]??""),"Council Name":String(sd["Council Name"]??""),"Polling Station Number":String(r?.ps_number??sd["PS No"]??""),"Polling Station Name":String(r?.name??sd["No & Name of Polling Station"]??""),"Station Type":String(r?.station_type??sd["PS Type (Male / Female / Combined)"]??"Combined"),"Male Booths":String(r?.male_booths??0),"Female Booths":String(r?.female_booths??0),"Male Voters":String(r?.male_voters??0),"Female Voters":String(r?.female_voters??0)};}
  else if(kind==="Training Plans")draft={"Plan Type":String(r?.plan_type??src["Plan Type"]??""),"Plan Name":String(r?.name??src["Plan Name"]??""),"Start Date":String(r?.start_date??src["Start Date"]??""),"End Date":String(r?.end_date??src["End Date"]??""),"Duration Days":String(r?.duration_days??src["Duration Days"]??""),"Batch Capacity":String(r?.batch_capacity??src["Batch Capacity"]??"")};
  else if(kind==="District Settings"||kind==="Training Settings")draft={"Setting Key":String(r?.setting_key??"" ).replace(/^training:/,""),"Setting Value":typeof r?.setting_value==="string"?r.setting_value:JSON.stringify(r?.setting_value??"")};
  setRecordDraft(draft);setRecordModal({kind,record:r||null});
 }
 async function saveMasterRecord(){
  if(!recordModal||!districtId)return;const {kind,record}=recordModal,d=recordDraft,src=record?.source_data||{};
  const val=(k:string)=>String(d[k]??"").trim();if(kind==="Master Trainers")setTrainerSavingIds(p=>new Set(p).add(record?.id||"new"));else setBusy(true);
  try{
   let table=uploadConfig[kind]?.table,payload:any=null;
   if(kind==="Staff Data"){
    if(!val("Name")||!["Male","Female"].includes(val("Gender"))||!val("Tehsil"))throw new Error("Staff name, Male/Female gender and home Tehsil are required.");
    const mobileDigits=val("Mobile").replace(/\D/g,"");if(val("Mobile")&&(mobileDigits.length<10||mobileDigits.length>15))throw new Error("Mobile number must contain 10–15 digits.");
    const cnic=val("CNIC").replace(/\D/g,"");if(cnic&&cnic.length!==13)throw new Error("CNIC must contain exactly 13 digits.");if(cnic){let duplicateQuery=supabase.from("election_staff").select("id,name").eq("district_id",districtId).eq("cnic",cnic);if(record?.id)duplicateQuery=duplicateQuery.neq("id",record.id);const duplicate=await duplicateQuery.limit(1).maybeSingle();if(duplicate.error)throw duplicate.error;if(duplicate.data)throw new Error("This CNIC is already assigned to "+(duplicate.data.name||"another staff record")+". Review the existing record; duplicates are not merged automatically.");}
    const tq=await supabase.from("election_tehsils").select("id").eq("district_id",districtId).ilike("name",val("Tehsil")).maybeSingle();if(tq.error)throw tq.error;if(val("Tehsil")&&!tq.data)throw new Error("Home Tehsil was not found in this district.");
    const source_data={...src,"S.No":val("S.No"),"Name of Officer/Official":val("Name"),Gender:val("Gender"),"CNIC #":cnic,BPS:val("BPS"),Department:val("Department"),Designation:val("Designation"),"Mobile #":val("Mobile"),"Place of Posting":val("Place of Posting"),"Qualification":val("Qualification"),"Date of Retirement":val("Date of Retirement"),Tehsil:val("Tehsil"),"Availability (Y/N)":val("Availability")||"Y",Remarks:val("Remarks"),"Manually Added/Edited":true};
    payload={district_id:districtId,tehsil_id:tq.data?.id||null,source_staff_id:val("S.No")||null,name:val("Name"),gender:val("Gender"),cnic:cnic||null,bps_text:val("BPS")||null,department:val("Department")||null,designation:val("Designation")||null,mobile:val("Mobile")||null,place_of_posting:val("Place of Posting")||null,qualification:val("Qualification")||null,date_of_retirement:val("Date of Retirement")||null,availability:val("Availability")||"Y",remarks:val("Remarks")||null,source_data};
   }else if(kind==="Master Trainers"){
    if(!val("Name")||!["Male","Female"].includes(val("Gender")))throw new Error("Trainer name and valid Male/Female gender are required.");
    const mobileDigits=val("Mobile").replace(/\D/g,"");if(val("Mobile")&&(mobileDigits.length<10||mobileDigits.length>15))throw new Error("Trainer mobile number must contain 10–15 digits.");
    const cnic=val("CNIC").replace(/\D/g,"");if(cnic&&cnic.length!==13)throw new Error("CNIC must contain exactly 13 digits.");
    payload={district_id:districtId,name:val("Name"),gender:val("Gender"),cnic:cnic||null,mobile:val("Mobile")||null,department:val("Department")||null,designation:val("Designation")||null,bps_text:val("BPS")||null,source_data:{...src,"Master Trainer Name":val("Name"),Gender:val("Gender"),CNIC:cnic,"Mobile Number":val("Mobile"),Department:val("Department"),Designation:val("Designation"),BPS:val("BPS"),gender:val("Gender").toLowerCase(),"Manually Added/Edited":true}};
   }else if(kind==="Training Venues"){
    const capacity=Number(val("Capacity"));if(!val("Venue Name")||!val("Classroom")||!["Male","Female"].includes(val("Gender"))||!Number.isInteger(capacity)||capacity<1)throw new Error("Venue, classroom, valid room gender and positive whole-number capacity are required.");
    if(val("Available From")&&val("Available To")&&val("Available From")>val("Available To"))throw new Error("Available To cannot be before Available From.");
    const source_data={...src,"Venue Name":val("Venue Name"),"Classroom Name/No.":val("Classroom"),"Maximum Capacity":capacity,"Availability (Yes/No)":val("Availability")||"Yes","Available Sessions":val("Sessions")||"Both","Available From":val("Available From"),"Available To":val("Available To"),gender:val("Gender").toLowerCase(),classroom:val("Classroom"),availability:(val("Availability")||"Yes").toLowerCase(),sessions:val("Sessions")||"Both",available_from:val("Available From"),available_to:val("Available To"),"Manually Added/Edited":true};
    payload={district_id:districtId,name:val("Venue Name"),address:val("Classroom")+" · "+val("Gender")+" · "+(val("Sessions")||"Both"),capacity,gender_group:val("Gender"),classroom:val("Classroom"),availability:val("Availability")||"Yes",available_sessions:val("Sessions")||"Both",available_from:val("Available From")||null,available_to:val("Available To")||null,source_data};
   }else if(kind==="Census Blocks"){
    const code=val("Census Block Code"),tehsilName=val("Tehsil"),mv=Number(val("Male Voters")||0),fv=Number(val("Female Voters")||0);if(!code||!tehsilName)throw new Error("Census Block Code and Tehsil are required.");if([mv,fv].some(x=>!Number.isInteger(x)||x<0))throw new Error("Voter values must be non-negative whole numbers.");const tq=await supabase.from("election_tehsils").select("id").eq("district_id",districtId).ilike("name",tehsilName).maybeSingle();if(tq.error)throw tq.error;if(!tq.data)throw new Error("Tehsil not found in this district.");const source_data={...src,"Census Block Code":code,Tehsil:tehsilName,"Male Voters (block)":mv,"Female Voters (block)":fv,"Manually Added/Edited":true};payload={district_id:districtId,tehsil_id:tq.data.id,block_code:code,male_voters:mv,female_voters:fv,source_data};table="census_blocks";
   }else if(kind==="Block Allocations"){
    const code=val("Census Block Code"),matches=blockRecords.filter(b=>String(b.block_code||b.source_data?.["Census Block Code"]||"").trim().toLowerCase()===code.toLowerCase()),station=stations.find(x=>x.id===val("Destination Station ID"));
    if(matches.length!==1)throw new Error(matches.length?"This block code is ambiguous; correct duplicate block codes first.":"Census block code was not found in this district.");if(!station)throw new Error("Select a destination polling station.");
    const segment=String(station.station_type||"").toLowerCase(),existing=allocationRecords.filter((a:any)=>a.block_id===matches[0].id&&a.id!==record?.id);
    const conflict=existing.find((a:any)=>{const other=stations.find((x:any)=>x.id===a.station_id),otherSegment=String(a.gender_group||other?.station_type||"").toLowerCase();return segment==="combined"||otherSegment==="combined"||segment===otherSegment;});
    if(conflict){const other=stations.find((x:any)=>x.id===conflict.station_id);throw new Error("Allocation rejected for block "+code+". It is already allocated to "+(other?.name||"another polling station")+" ("+(other?.station_type||conflict.gender_group)+"). Male and Female may share a block once each; Combined cannot coexist with either.");}
    payload={district_id:districtId,block_id:matches[0].id,station_id:station.id,gender_group:station.station_type,allocation_data:{manually_added:true,source:"Block Allocation Manager"}};table="block_station_allocations";
   }else if(kind==="Polling Stations"){
    const tehsilName=val("Tehsil"),cType=val("Council Type").toUpperCase(),cNo=val("Council Number"),psNo=val("Polling Station Number"),stationName=val("Polling Station Name"),stationType=val("Station Type");
    if(!tehsilName||!["NC","VC"].includes(cType)||!cNo||!psNo||!stationName||!["Male","Female","Combined"].includes(stationType))throw new Error("Tehsil, NC/VC type, council number, polling-station number/name and valid station type are required.");
    if(record?.id&&String(record.station_type||"").toLowerCase()!==stationType.toLowerCase()){
     const newSegment=stationType.toLowerCase(),mine=allocationRecords.filter((a:any)=>a.station_id===record.id);
     for(const link of mine){const other=allocationRecords.filter((a:any)=>a.block_id===link.block_id&&a.station_id!==record.id);const conflict=other.find((a:any)=>{const os=stations.find((x:any)=>x.id===a.station_id),seg=String(a.gender_group||os?.station_type||"").toLowerCase();return newSegment==="combined"||seg==="combined"||seg===newSegment;});if(conflict){const block=blockRecords.find((b:any)=>b.id===link.block_id),os=stations.find((x:any)=>x.id===conflict.station_id);throw new Error("Station type change rejected: block "+(block?.block_code||"unknown")+" is also allocated to "+(os?.name||"another station")+" ("+(os?.station_type||conflict.gender_group)+"). Resolve the block allocation first.");}}
    }
    const tq=await supabase.from("election_tehsils").select("id").eq("district_id",districtId).ilike("name",tehsilName).maybeSingle();if(tq.error)throw tq.error;if(!tq.data)throw new Error("Tehsil not found in this district.");
    const cq=await supabase.from("election_councils").select("id,name,source_data").eq("district_id",districtId).eq("tehsil_id",tq.data.id).eq("council_type",cType).eq("council_number",cNo).maybeSingle();if(cq.error)throw cq.error;if(!cq.data)throw new Error("Council not found. Import/create the council before adding its polling station.");if(val("Council Name")&&val("Council Name")!==cq.data.name){const uq=await supabase.from("election_councils").update({name:val("Council Name"),source_data:{...(cq.data.source_data||{}),"Council Name":val("Council Name"),"Manually Edited":true}}).eq("id",cq.data.id).eq("district_id",districtId);if(uq.error)throw uq.error;}
    const numeric=["Male Booths","Female Booths","Male Voters","Female Voters"].map(k=>Number(val(k)||0));if(numeric.some(x=>!Number.isInteger(x)||x<0))throw new Error("Booth and voter values must be non-negative whole numbers.");
    const source_data={...src,Tehsil:tehsilName,"Council Type (NC / VC)":cType,"Council No":cNo,"Council Name":val("Council Name"),"PS No":psNo,"No & Name of Polling Station":stationName,"PS Type (Male / Female / Combined)":stationType,"Booths Male":numeric[0],"Booths Female":numeric[1],"Male Voters (block)":numeric[2],"Female Voters (block)":numeric[3],"Manually Added/Edited":true};
    payload={district_id:districtId,tehsil_id:tq.data.id,council_id:cq.data.id,source_key:record?.source_key||("manual:"+tq.data.id+":"+cq.data.id+":"+psNo),name:stationName,ps_number:psNo,nc_vc_ps_number:psNo,station_type:stationType,male_booths:numeric[0],female_booths:numeric[1],male_voters:numeric[2],female_voters:numeric[3],source_data};table="polling_stations";
   }else if(kind==="Demand Rules"){
    const per=Number(val("Posts per Unit"));if(!val("Duty Role")||!Number.isFinite(per)||per<0)throw new Error("Duty Role and a non-negative Posts per Unit value are required.");
    const adjustment=val("Adjustment per Station")===""?null:Number(val("Adjustment per Station"));if(adjustment!==null&&!Number.isFinite(adjustment))throw new Error("Adjustment must be numeric.");
    const rule_data={...src,"Duty Role":val("Duty Role"),"Station Type":val("Station Type"),"Required Gender":val("Required Gender"),Basis:val("Basis"),"Posts per Unit":per,"Adjustment per Station":adjustment,"Rule Key":src["Rule Key"]||[val("Duty Role"),val("Station Type"),val("Required Gender")].join("|")};
    payload={district_id:districtId,role:val("Duty Role"),station_type:val("Station Type")||null,gender:val("Required Gender")||null,basis:val("Basis")||null,per_unit:per,adjustment,is_active:val("Active")!=="false",rule_data};
   }else if(kind==="Training Plans"){
    const duration=val("Duration Days")===""?null:Number(val("Duration Days")),capacity=val("Batch Capacity")===""?null:Number(val("Batch Capacity"));if(!val("Plan Type"))throw new Error("Plan Type is required.");if(duration!==null&&(!Number.isInteger(duration)||duration<1))throw new Error("Duration must be a positive whole number.");if(capacity!==null&&(!Number.isInteger(capacity)||capacity<1))throw new Error("Batch Capacity must be a positive whole number.");if(val("Start Date")&&val("End Date")&&val("Start Date")>val("End Date"))throw new Error("End Date cannot be before Start Date.");
    payload={district_id:districtId,plan_type:val("Plan Type"),name:val("Plan Name")||val("Plan Type"),start_date:dateValue(val("Start Date")),end_date:dateValue(val("End Date")),duration_days:duration,batch_capacity:capacity,plan_data:{...src,"Plan Type":val("Plan Type"),"Plan Name":val("Plan Name"),"Start Date":val("Start Date"),"End Date":val("End Date"),"Duration Days":duration,"Batch Capacity":capacity}};
   }else if(kind==="District Settings"||kind==="Training Settings"){
    if(!val("Setting Key"))throw new Error("Setting Key is required.");let value:any;try{value=JSON.parse(val("Setting Value"));}catch{value=val("Setting Value");}
    const setting_key=(kind==="Training Settings"?"training:":"")+val("Setting Key");payload={district_id:districtId,setting_key,setting_value:value};
   }
   if(!table||!payload)throw new Error("This record type is not editable here.");
   const q=record?.id?await (supabase as any).from(table).update(payload).eq("id",record.id).eq("district_id",districtId).select("id").maybeSingle():await (supabase as any).from(table).insert(payload).select("id").single();
   if(q.error)throw q.error;
   if(!q.data?.id)throw new Error("No record was changed. It may have been removed or you may not have permission to edit it.");
   if(kind==="Master Trainers"){
    const updated={...(record||{}),...payload,id:q.data.id,is_placeholder:record?.is_placeholder??true,availability_status:record?.availability_status||"Active"};
    setTrainerRecords((current:any[])=>record?.id?current.map((item:any)=>item.id===record.id?{...item,...updated}:item):[...current,updated]);
    setUploadRecords((current:any[])=>record?.id?current.map((item:any)=>item.id===record.id?{...item,...updated}:item):[...current,updated]);
    setRecordModal(null);
    setNotice(record?"Master trainer updated successfully.":"Master trainer added successfully.");
    return;
   }
   if(kind==="Polling Stations"&&record?.id&&String(record.station_type||"").toLowerCase()!==String(payload.station_type||"").toLowerCase()){const allocationUpdate=await (supabase as any).from("block_station_allocations").update({gender_group:payload.station_type}).eq("district_id",districtId).eq("station_id",record.id);if(allocationUpdate.error)throw allocationUpdate.error;}
   setRecordModal(null);if(kind==="Polling Stations"){const numbering=await supabase.rpc("refresh_polling_station_numbers",{p_district_id:districtId});if(numbering.error)throw numbering.error;}await loadDistrictData();const refreshed=await fetchAllDistrictRows(table,"*",districtId);if(refreshed.error)throw refreshed.error;setUploadRecords(refreshed.data||[]);setNotice((record?"Record updated":"New record added")+" in "+kind+". Operational database fields and source data were saved.");
  }catch(e){setNotice("Save failed: "+(e instanceof Error?e.message:String(e)));}finally{if(kind==="Master Trainers")setTrainerSavingIds(p=>{const n=new Set(p);n.delete(record?.id||"new");return n;});else setBusy(false);}
 }
 async function deleteMasterRecord(kind:string,r:any){
  if(!r?.id||!districtId)return;const table=uploadConfig[kind]?.table;if(!table)return;
  if(!confirm("Permanently delete this "+kind+" record from the selected district? This cannot be undone."))return;
  setBusy(true);try{
   if(kind==="Staff Data"){
    const [a,p,v]=await Promise.all([supabase.from("staff_assignments").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("staff_id",r.id),supabase.from("training_participants").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("staff_id",r.id),supabase.from("reserve_staff").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("staff_id",r.id)]);
    if(a.error||p.error||v.error)throw a.error||p.error||v.error;if((a.count||0)+(p.count||0)+(v.count||0)>0)throw new Error("This staff member has duty, reserve or training history. Mark Availability = N instead of deleting, so history is preserved.");
   }
   if(kind==="Training Venues"){const q=await supabase.from("training_batches").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("venue_id",r.id);if(q.error)throw q.error;if((q.count||0)>0)throw new Error("This venue is used by saved training batches. Keep it and mark Availability = No.");}
   if(kind==="Master Trainers"){const q=await supabase.from("training_batches").select("id,batch_data").eq("district_id",districtId);if(q.error)throw q.error;if((q.data||[]).some((b:any)=>b.batch_data?.master_trainer_id===r.id))throw new Error("This trainer is referenced by a training batch. Keep the record to preserve training history.");}
   if(kind==="Training Plans"){const q=await supabase.from("training_batches").select("id",{count:"exact",head:true}).eq("district_id",districtId).eq("plan_id",r.id);if(q.error)throw q.error;if((q.count||0)>0)throw new Error("This plan has scheduled batches. It cannot be deleted until its training history is archived.");}
   const {data:deleted,error}=await (supabase as any).from(table).delete().eq("id",r.id).eq("district_id",districtId).select("id");if(error)throw error;if(!deleted?.length)throw new Error("No record was deleted. It may already be removed or you may not have permission to delete it.");
   await loadDistrictData();const refreshed=await fetchAllDistrictRows(table,"*",districtId);if(refreshed.error)throw refreshed.error;setUploadRecords(refreshed.data||[]);setNotice(kind+" record deleted from the selected district.");
  }catch(e){setNotice("Delete blocked: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function createDistrict(){
  const name=newDistrictName.trim(),code=newDistrictCode.trim().toUpperCase().replace(/[^A-Z0-9_-]/g,"");
  if(!name||!code){setNotice("Enter both the new district name and a short unique code.");return;}
  setBusy(true);setNotice("Creating district workspace…");
  try{const {data,error}=await supabase.from("districts").insert({name,code,is_active:true}).select("id,name,code").single();if(error)throw error;setDistricts(prev=>[...prev,data].sort((a,b)=>a.name.localeCompare(b.name)));setDistrictId(data.id);setNewDistrictName("");setNewDistrictCode("");setNotice("District workspace created. Upload its DATA, Staff, Trainers, Venues, Rules and Settings separately.");}
  catch(e){setNotice("Could not create district: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 async function exportDistrictWorkbook(){
  if(!districtId)return;setBusy(true);setNotice("Preparing complete district workbook…");
  try{
   const [plansQ,settingsQ]=await Promise.all([supabase.from("training_plans").select("*").eq("district_id",districtId),supabase.from("district_settings").select("*").eq("district_id",districtId)]);
   if(plansQ.error||settingsQ.error)throw plansQ.error||settingsQ.error;
   const wb=XLSX.utils.book_new();
   const add=(name:string,data:any[])=>{const ws=XLSX.utils.json_to_sheet(data.length?data:[{"Information":"No records"}]);ws["!cols"]=Object.keys(data[0]||{"Information":""}).map(k=>({wch:Math.min(48,Math.max(14,k.length+2))}));XLSX.utils.book_append_sheet(wb,ws,name.slice(0,31));};
   add("Dashboard Summary",[
    {Metric:"District",Value:activeDistrict?.name||""},{Metric:"Polling Stations",Value:stations.length},{Metric:"Councils",Value:dashboard.councils},{Metric:"NC Councils",Value:dashboard.ncCouncils},{Metric:"VC Councils",Value:dashboard.vcCouncils},{Metric:"Census Blocks",Value:counts.blocks},{Metric:"Block Allocations",Value:counts.allocations},{Metric:"Male Voters",Value:dashboard.maleVoters},{Metric:"Female Voters",Value:dashboard.femaleVoters},{Metric:"Total Voters",Value:dashboard.totalVoters},{Metric:"Male Booths",Value:dashboard.maleBooths},{Metric:"Female Booths",Value:dashboard.femaleBooths},{Metric:"Required Duty Posts",Value:demand},{Metric:"5% Reserve Target",Value:reserveSummary.totalReserve},{Metric:"Active Assignments",Value:operationalSummary.activeAssignments.length},{Metric:"Available Reserves",Value:reserveRecords.filter(x=>x.reserve_status==="Available").length},{Metric:"Training Batches",Value:batchRecords.length},{Metric:"Training Participants",Value:participantRecords.length},{Metric:"Attendance Records",Value:attendanceRecords.length}
   ]);
   add("Tehsil Summary",dashboard.tehsils.map(t=>({Tehsil:t.name,Stations:t.stations,Blocks:t.blocks,MaleVoters:t.maleVoters,FemaleVoters:t.femaleVoters,MaleBooths:t.maleBooths,FemaleBooths:t.femaleBooths,DutyDemand:t.demand})));
   add("Council Summary",councilSummary);
   add("Polling Stations",stations.map(x=>({...x,source_data:JSON.stringify(x.source_data||{})})));
   add("DATA Source Rows",rows.map(x=>Object.fromEntries(Object.entries(x).map(([k,v])=>[k,typeof v==="object"?JSON.stringify(v):v]))));
   add("Census Blocks",blockRecords.map(x=>({...x,source_data:JSON.stringify(x.source_data||{})})));
   add("Block Allocations",allocationRecords.map(a=>{const b=blockRecords.find(x=>x.id===a.block_id),p=stations.find(x=>x.id===a.station_id);return {BlockCode:b?.block_code||"",GenderSegment:a.gender_group,PollingStation:p?.name||"",PSNumber:p?.ps_number||"",AllocationData:JSON.stringify(a.allocation_data||{})};}));
   add("Staff Register",staffRecords.map(x=>({...x,source_data:JSON.stringify(x.source_data||{})})));
   add("Staff Demand",dashboard.roleTotals.map(x=>({Role:x.label,MaleRequired:x.male,FemaleRequired:x.female,Total:x.male+x.female})));
   add("Duty Assignments",assignmentRecords.map(x=>({...x,assignment_data:JSON.stringify(x.assignment_data||{})})));
   add("Reserve Staff",reserveRecords.map(x=>({...x,reserve_data:JSON.stringify(x.reserve_data||{})})));
   add("Master Trainers",trainerRecords.map(x=>({...x,source_data:JSON.stringify(x.source_data||{})})));
   add("Training Venues",venueRecords.map(x=>({...x,source_data:JSON.stringify(x.source_data||{})})));
   add("Training Plans",(plansQ.data||[]).map(x=>({...x,plan_data:JSON.stringify(x.plan_data||{})})));
   add("Training Batches",batchRecords.map(x=>({...x,batch_data:JSON.stringify(x.batch_data||{})})));
   add("Training Participants",participantRecords.map(x=>({...x,participant_data:JSON.stringify(x.participant_data||{})})));
   add("Training Attendance",attendanceRecords);
   add("Ballot Summary",ballotSummary.stationRows.map(x=>({...x})));
   add("Packing Summary",[{Material:"Proforma-A ballot papers",Quantity:ballotSummary.total.ballotPapers},{Material:"Proforma-A ballot books",Quantity:ballotSummary.total.ballotBooks},{Material:"Proforma-B ballot papers",Quantity:ballotSummary.total.categoryPapers},{Material:"Proforma-B ballot books",Quantity:ballotSummary.total.categoryBooks},{Material:"Indelible ink vials",Quantity:ballotSummary.total.inkVials},{Material:"Plastic seals",Quantity:ballotSummary.total.plasticSeals},{Material:"Stamp pads",Quantity:ballotSummary.total.stampPads},{Material:"Code marks / Rubber stamps / Brass seals / Stationery packs",Quantity:ballotSummary.total.stations}]);
   add("District Settings",(settingsQ.data||[]).map(x=>({SettingKey:x.setting_key,SettingValue:typeof x.setting_value==="object"?JSON.stringify(x.setting_value):x.setting_value})));
   XLSX.writeFile(wb,(activeDistrict?.code||"District")+"_EMS_Full_District_Export.xlsx");
   setNotice("Complete district workbook exported with "+wb.SheetNames.length+" worksheets.");
  }catch(e){setNotice("District export failed: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function exportSettingsWorkbook(){
  if(!districtId){setNotice("Select a district before exporting settings.");return;}
  setBusy(true);setNotice("Preparing complete district settings export…");
  try{
   const [settingsQ,rulesQ,plansQ]=await Promise.all([
    (supabase as any).from("district_settings").select("*").eq("district_id",districtId).order("setting_key"),
    (supabase as any).from("demand_rules").select("*").eq("district_id",districtId).order("role"),
    (supabase as any).from("training_plans").select("*").eq("district_id",districtId).order("plan_type")
   ]);
   const err=settingsQ.error||rulesQ.error||plansQ.error;if(err)throw err;
   const allSettings=settingsQ.data||[];
   const general=allSettings.filter((r:any)=>!String(r.setting_key||"").startsWith("training:")).map((r:any)=>({"Setting Key":r.setting_key,"Setting Value":typeof r.setting_value==="object"?JSON.stringify(r.setting_value):String(r.setting_value??""),"Database ID":r.id}));
   const training=allSettings.filter((r:any)=>String(r.setting_key||"").startsWith("training:")).map((r:any)=>({"Training Setting Key":String(r.setting_key).slice(9),"Setting Value":typeof r.setting_value==="object"?JSON.stringify(r.setting_value):String(r.setting_value??""),"Database ID":r.id}));
   const rules=(rulesQ.data||[]).map((r:any)=>({"Duty Role":r.role,"Station Type":r.station_type,"Required Gender":r.gender,"Basis":r.basis,"Posts per Unit":r.per_unit,"Adjustment per Station":r.adjustment,"Active":r.is_active,"Rule Key":r.rule_data?.["Rule Key"]||"","Full Source Rule":JSON.stringify(r.rule_data||{}) ,"Database ID":r.id}));
   const plans=(plansQ.data||[]).map((r:any)=>({"Plan Type":r.plan_type,"Plan Name":r.name,"Start Date":r.start_date,"End Date":r.end_date,"Duration Days":r.duration_days,"Batch Capacity":r.batch_capacity,"Full Source Plan":JSON.stringify(r.plan_data||{}),"Database ID":r.id}));
   const wb=XLSX.utils.book_new();
   const add=(name:string,data:any[],headers:string[])=>{const ws=XLSX.utils.json_to_sheet(data,{header:headers});ws["!cols"]=headers.map(h=>({wch:Math.min(48,Math.max(16,h.length+3))}));XLSX.utils.book_append_sheet(wb,ws,name);};
   add("District Settings",general,["Setting Key","Setting Value","Database ID"]);
   add("Training Settings",training,["Training Setting Key","Setting Value","Database ID"]);
   add("Demand Rules",rules,["Duty Role","Station Type","Required Gender","Basis","Posts per Unit","Adjustment per Station","Active","Rule Key","Full Source Rule","Database ID"]);
   add("Training Plans",plans,["Plan Type","Plan Name","Start Date","End Date","Duration Days","Batch Capacity","Full Source Plan","Database ID"]);
   add("Export Info",[{"District":activeDistrict?.name||"","District Code":activeDistrict?.code||"","Exported At":new Date().toISOString(),"Purpose":"Complete district configuration backup. All current and future setting keys are included from the database."}],["District","District Code","Exported At","Purpose"]);
   XLSX.writeFile(wb,(activeDistrict?.code||"District")+"_EMS_Settings_Backup.xlsx");
   setNotice("Complete settings backup exported, including all saved and future setting keys, demand rules and training programme definitions.");
  }catch(e){setNotice("Could not export settings: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 async function deleteSetting(settingKey:string){
  if(!districtId||!confirm("Delete setting '"+settingKey+"' from this district?"))return;setBusy(true);
  try{const {error}=await supabase.from("district_settings").delete().eq("district_id",districtId).eq("setting_key",settingKey);if(error)throw error;await loadDistrictData();setNotice("Setting deleted from the selected district.");}
  catch(e){setNotice("Setting could not be deleted: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }
 async function saveGlobalSettings(){
  if(!isGlobalAdmin){setNotice("Only the Super Admin can change global defaults or lock rules.");return;}
  setBusy(true);setNotice("Saving global defaults and policy locks…");
  try{
   const parse=(v:string):any=>{try{return JSON.parse(v);}catch{return v;}};
   const rows=Object.entries(globalSettingsDraft).map(([setting_key,d])=>({setting_key,setting_value:parse(d.value),is_locked:!!d.locked,updated_by:session?.user?.id||null}));
   if(newGlobalKey.trim())rows.push({setting_key:newGlobalKey.trim(),setting_value:parse(newGlobalValue),is_locked:false,updated_by:session?.user?.id||null} as any);
   if(rows.length){const {error}=await supabase.from("global_election_settings").upsert(rows,{onConflict:"setting_key"});if(error)throw error;}
   setNewGlobalKey("");setNewGlobalValue("");await loadDistrictData();setNotice("Global defaults saved. Locked settings are now enforced by the database for every district.");
  }catch(e){setNotice("Global settings were not saved: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 const isSettingLocked=(key:string)=>globalSettings.some((r:any)=>r.setting_key===key&&r.is_locked);
 const hasDistrictSetting=(key:string)=>districtSettingKeys.includes(key);
 async function saveSettingsAndRules(){
  if(!districtId)return;setBusy(true);setNotice("Saving district settings and training rules…");
  try{
   const asJsonValue=(value:string):any=>{try{return JSON.parse(value);}catch{return value;}};const lockedKeys=new Set(globalSettings.filter((r:any)=>r.is_locked).map((r:any)=>String(r.setting_key)));const records=[...Object.entries(settingsDraft).filter(([key])=>isGlobalAdmin||!lockedKeys.has(key)).map(([setting_key,value])=>({district_id:districtId,setting_key,setting_value:asJsonValue(value)})),...Object.entries(trainingDraft).filter(([key])=>isGlobalAdmin||!lockedKeys.has("training:"+key)).map(([key,value])=>({district_id:districtId,setting_key:"training:"+key,setting_value:asJsonValue(value)}))];
   for(let i=0;i<records.length;i+=100){for(const row of records.slice(i,i+100)){const {data:existing,error:findError}=await supabase.from("district_settings").select("id").eq("district_id",districtId).eq("setting_key",row.setting_key).maybeSingle();if(findError)throw findError;const result=existing?.id?await supabase.from("district_settings").update({setting_value:row.setting_value}).eq("id",existing.id):await supabase.from("district_settings").insert(row);if(result.error)throw result.error;}}
   for(const [id,edit] of Object.entries(ruleEdits)){const original=ruleRecords.find(r=>r.id===id);if(!original||original.is_locked&&!isGlobalAdmin)continue;const rule_data={...(original.rule_data||{}),...edit};const {error}=await supabase.from("demand_rules").update({role:edit["Duty Role"]??original.role,station_type:edit["Station Type"]??original.station_type,gender:edit["Required Gender"]??original.gender,basis:edit.Basis??original.basis,per_unit:edit["Posts per Unit"]??original.per_unit,adjustment:edit["Adjustment per Station"]??original.adjustment,is_active:edit.is_active??original.is_active,is_locked:isGlobalAdmin?(edit.is_locked??original.is_locked):original.is_locked,rule_data}).eq("id",id);if(error)throw error;}
   setRuleEdits({});
   await loadDistrictData();setNotice("Settings and demand rules saved. Updated values are now loaded from the district database.");
  }catch(e){setNotice("Settings were not fully saved: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 function downloadTemplate(){const headers=["District","Tehsil No","Tehsil","Tehsil PS No","NC/VC No","Council Type (NC / VC)","Council Name","NC/VC PS No","PS No","No & Name of Polling Station","PS Type (Male / Female / Combined)","Booths Male","Booths Female","Male Voters (block)","Female Voters (block)","Census Block Code","Electoral Area name"];const ws=XLSX.utils.aoa_to_sheet([headers]);ws["!cols"]=headers.map(h=>({wch:Math.max(16,h.length+2)}));const book=XLSX.utils.book_new();XLSX.utils.book_append_sheet(book,ws,"DATA Template");XLSX.writeFile(book,"KPK_Election_DATA_Template.xlsx");}
 async function sendLogin(){if(!email.trim()){setNotice("Enter your account email first.");return;}setBusy(true);const {error}=await supabase.auth.signInWithOtp({email:email.trim(),options:{emailRedirectTo:new URL(import.meta.env.BASE_URL,window.location.origin).toString()}});setNotice(error?"Sign-in error: "+error.message:"A secure sign-in link has been sent to "+email+". Open it on this device.");setBusy(false);}
 function pick(row:any,...keys:string[]){for(const k of keys){if(row[k]!==undefined&&row[k]!==null&&String(row[k]).trim()!=="")return row[k];}return "";}
 function norm(v:any){return String(v??"").trim().toLowerCase();}
 function dateValue(v:any):string|null{if(v===undefined||v===null||String(v).trim()==="")return null;if(v instanceof Date&&!Number.isNaN(v.getTime()))return v.toISOString().slice(0,10);if(typeof v==="number"){const p=XLSX.SSF.parse_date_code(v);if(p)return String(p.y).padStart(4,"0")+"-"+String(p.m).padStart(2,"0")+"-"+String(p.d).padStart(2,"0");}const raw=String(v).trim();if(/^\d{4}-\d{2}-\d{2}/.test(raw))return raw.slice(0,10);const d=new Date(raw);return Number.isNaN(d.getTime())?null:d.toISOString().slice(0,10);}
 function identity(kind:string,row:any){
  if(kind==="Staff Data")return norm(pick(row,"S.No","S No","Serial No","source_staff_id"))||[norm(pick(row,"Name of Officer/Official","Name","name")),norm(pick(row,"Gender","gender")),norm(pick(row,"Tehsil","Home Tehsil")),norm(pick(row,"Department","department")),norm(pick(row,"Designation","designation"))].join("|");
  if(kind==="Master Trainers")return norm(pick(row,"Trainer ID","trainer_id"))||[norm(pick(row,"Master Trainer Name","name","Name")),norm(pick(row,"Gender","gender")),norm(pick(row,"Designation","designation"))].join("|");
  if(kind==="Training Venues")return [norm(pick(row,"Gender","gender")),norm(pick(row,"Venue Name","venue_name")),norm(pick(row,"Classroom Name/No.","Classroom","classroom"))].join("|");
  if(kind==="Demand Rules"){const source=row.rule_data||row;return norm(pick(source,"Rule Key"))||[norm(pick(source,"Duty Role","role")),norm(pick(source,"Station Type","station_type")),norm(pick(source,"Required Gender","gender"))].join("|");}
  if(kind==="Training Plans")return norm(pick(row,"Plan Type","plan_type"));
  if(kind==="Training Settings")return norm(pick(row,"Training Setting Key","Setting Key","Key","setting_key")).replace(/^training:/,"");
  return norm(pick(row,"Setting Key","Key","setting_key"));
 }
 async function prepareUpload(file?:File,kind=section){
  if(!file||!uploadConfig[kind])return;
  setBusy(true);setUploadWarnings([]);setUploadRecords([]);setUploadFileName(file.name);setNotice("Reading "+file.name+" and locating the correct source sheet…");
  try{
   const wb=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:true}),cfg=uploadConfig[kind];
   const aliases:Record<string,string[]>={
    "S.No":["S.No","S No","Serial No","Sr No","Sr. No","Employee ID"],
    "Tehsil":["Tehsil","Home Tehsil","Sub District"],
    "Name of Officer/Official":["Name of Officer/Official","Officer Name","Employee Name","Name"],
    "Gender":["Gender","Sex"],
    "CNIC #":["CNIC #","CNIC","CNIC No","CNIC Number"],
    "Department":["Department","Institution","Office"],
    "Designation":["Designation","Post","Position"],
    "BPS":["BPS","Pay Scale","Basic Pay Scale"],
    "Place of Posting":["Place of Posting","Posting Place","Office School"],
    "Qualification":["Qualification","Education"],
    "Date of Retirement":["Date of Retirement","Retirement Date"],
    "Mobile #":["Mobile #","Mobile","Mobile Number","Contact Number","Phone"],
    "Availability (Y/N)":["Availability (Y/N)","Availability","Available"],"Remarks":["Remarks","Notes","Comments"],"Trainer ID":["Trainer ID","Master Trainer ID","Trainer Code"],"Assigned Training Category":["Assigned Training Category","Training Category","Category"],"Availability Status":["Availability Status","Trainer Availability","Available Status"],"Placeholder / Unverified":["Placeholder / Unverified","Is Placeholder","Synthetic Placeholder"],"Venue Address":["Venue Address","Address","Location"],
    "Master Trainer Name":["Master Trainer Name","Trainer Name","Name of Master Trainer","Name"],
    "Venue Name":["Venue Name","Venue","Training Venue","School Name"],
    "Classroom Name/No.":["Classroom Name/No.","Classroom","Classroom No","Room","Room Name"],
    "Maximum Capacity":["Maximum Capacity","Capacity","Seating Capacity"],
    "Availability (Yes/No)":["Availability (Yes/No)","Availability","Available"],
    "Available Sessions":["Available Sessions","Sessions","Session"],
    "Available From":["Available From","Start Date","Available Start Date"],
    "Available To":["Available To","End Date","Available End Date"],
    "Duty Role":["Duty Role","Role","Post","Position"],
    "Station Type":["Station Type","PS Type","Polling Station Type"],
    "Required Gender":["Required Gender","Gender","Gender Group"],
    "Basis":["Basis","Calculation Basis","Demand Basis"],
    "Posts per Unit":["Posts per Unit","Posts","Per Unit","Required Posts"],
    "Adjustment per Station":["Adjustment per Station","Adjustment","Per Station Adjustment"],
    "Active":["Active","Is Active","Status"],
    "Rule Key":["Rule Key","Key"],
    "Plan Type":["Plan Type","plan_type","Programme Type","Training Type"],
    "Plan Name":["Plan Name","Programme Name","Name"],
    "Start Date":["Start Date","Training Start Date"],
    "End Date":["End Date","Training End Date"],
    "Duration Days":["Duration Days","Duration","Days"],
    "Batch Capacity":["Batch Capacity","Capacity","Participants per Batch"],
    "Setting Key":["Setting Key","Key","setting_key","Configuration Key"],
    "Setting Value":["Setting Value","Value","setting_value","Configuration Value"],
    "Training Setting Key":["Training Setting Key","Setting Key","Key","setting_key"],
    "Training Setting Value":["Training Setting Value","Setting Value","Value","setting_value"]
   };
   const headerKey=(v:any)=>String(v??"").toLowerCase().replace(/[^a-z0-9]/g,"");
   const requiredAliases=(h:string)=>aliases[h]||[h];
   const preferred:Record<string,string[]>={"Staff Data":["staff data","staff"],"Master Trainers":["master trainers","trainers"],"Training Venues":["training venues","venues"],"Demand Rules":["demand rules","staffing demand rules"],"Training Plans":["training plans","training programme definitions"],"District Settings":["district settings","settings"],"Training Settings":["training settings"]};
   let selected:any=null;
   for(const sheetName of wb.SheetNames){
    const matrix=XLSX.utils.sheet_to_json<any[]>(wb.Sheets[sheetName],{header:1,defval:"",raw:false});
    for(let ri=0;ri<Math.min(matrix.length,40);ri++){
     const rawHeaders=(matrix[ri]||[]).map((v:any)=>String(v??"").trim()),keys=rawHeaders.map(headerKey);
     const score=cfg.required.filter(h=>requiredAliases(h).some(a=>keys.includes(headerKey(a)))).length;
     const allScore=cfg.headers.filter(h=>requiredAliases(h).some(a=>keys.includes(headerKey(a)))).length;
     const sheetRank=(preferred[kind]||[]).indexOf(headerKey(sheetName));const rank=sheetRank<0?999:sheetRank;
     const candidate={sheetName,matrix,headerIndex:ri,rawHeaders,score,allScore,rank};
     if(!selected||score>selected.score||(score===selected.score&&allScore>selected.allScore)||(score===selected.score&&allScore===selected.allScore&&rank<selected.rank))selected=candidate;
    }
   }
   if(!selected||selected.score<Math.min(2,cfg.required.length))throw new Error("Could not identify a reliable "+kind+" heading row. Download the matching template and keep its column names.");
   const normalized=selected.rawHeaders.map(headerKey),mapping:Record<string,number>={},ambiguousHeaders:string[]=[];
   for(const canonical of cfg.headers){const exact=normalized.map((k:string,i:number)=>k===headerKey(canonical)?i:-1).filter((i:number)=>i>=0),accepted=[canonical,...requiredAliases(canonical)].map(headerKey),matches=normalized.map((k:string,i:number)=>accepted.includes(k)?i:-1).filter((i:number)=>i>=0);if(exact.length===1)mapping[canonical]=exact[0];else if(exact.length>1){mapping[canonical]=-1;ambiguousHeaders.push(canonical);}else if(matches.length===1)mapping[canonical]=matches[0];else{mapping[canonical]=-1;if(matches.length>1)ambiguousHeaders.push(canonical);}}
   if(ambiguousHeaders.length)throw new Error("Ambiguous columns detected for: "+ambiguousHeaders.join(", ")+". Keep one unambiguous column for each field before importing.");
   const missing=cfg.required.filter(h=>mapping[h]===undefined||mapping[h]<0);
   const parsed=selected.matrix.slice(selected.headerIndex+1).map((r:any[],dataIndex:number)=>({r,dataIndex})).filter(({r}:any)=>r.some((v:any)=>String(v??"").trim()!=="")).map(({r,dataIndex}:any)=>{
    const rawRow:any={};selected.rawHeaders.forEach((h:string,j:number)=>{if(h)rawRow[h]=r[j]??"";});
    const canonical:any={};for(const h of cfg.headers){const idx=mapping[h];if(idx>=0)canonical[h]=r[idx]??"";}
    const merged={...rawRow,...canonical};if(merged.Gender!==undefined){const g=String(merged.Gender).trim().toLowerCase();if(g==="m")merged.Gender="Male";else if(g==="f")merged.Gender="Female";else if(g==="male")merged.Gender="Male";else if(g==="female")merged.Gender="Female";}merged.__excel_row=selected.headerIndex+dataIndex+2;return merged;
   });
   if(!parsed.length)throw new Error("No data rows found under the detected headings.");
   const warnings:string[]=[];if(missing.length)warnings.push("Missing required headings: "+missing.join(", ")+". Rows missing those values will be held for correction; no column positions will be guessed.");if(ambiguousHeaders.length)warnings.push("Ambiguous optional columns were not mapped: "+ambiguousHeaders.join(", ")+". Rename these columns to avoid placing values in the wrong database fields.");
   const seen=new Set<string>();
   parsed.forEach((r:any,i:number)=>{
    const rowNo=selected.headerIndex+i+2;
    cfg.required.forEach(h=>{if(!String(pick(r,h,...requiredAliases(h))??"").trim())warnings.push("Row "+rowNo+": required field '"+h+"' is blank.");});
    if(kind==="Staff Data"){
     const g=norm(pick(r,"Gender"));if(g&&!["male","female","m","f"].includes(g))warnings.push("Row "+rowNo+": Gender must be Male or Female.");
     const c=String(pick(r,"CNIC #","CNIC")||"").replace(/\D/g,"");if(c&&c.length!==13)warnings.push("Row "+rowNo+": CNIC should contain 13 digits.");
     const bps=String(pick(r,"BPS")||"").trim();if(bps&&!/^\d+(\.\d+)?$/.test(bps.replace(/,/g,"")))warnings.push("Row "+rowNo+": BPS '"+bps+"' is nonnumeric; it will be preserved and excluded from numeric BPS allocation.");
    }
    if(kind==="Master Trainers"){
     const g=norm(pick(r,"Gender"));if(g&&!["male","female","m","f"].includes(g))warnings.push("Row "+rowNo+": trainer Gender must be Male or Female.");
     const c=String(pick(r,"CNIC","CNIC #")||"").replace(/\D/g,"");if(c&&c.length!==13)warnings.push("Row "+rowNo+": CNIC should contain 13 digits.");
     const bps=String(pick(r,"BPS")||"").trim();if(bps&&!/^\d+(\.\d+)?$/.test(bps.replace(/,/g,"")))warnings.push("Row "+rowNo+": trainer BPS '"+bps+"' is nonnumeric; source value will be preserved for review.");
    }
    if(kind==="Training Venues"){
     const g=norm(pick(r,"Gender"));if(g&&!["male","female"].includes(g))warnings.push("Row "+rowNo+": venue Gender must be Male or Female.");
     const cap=pick(r,"Maximum Capacity","Capacity");if(cap!==""&&(!Number.isInteger(Number(String(cap).replace(/,/g,"")))||Number(String(cap).replace(/,/g,""))<1))warnings.push("Row "+rowNo+": Maximum Capacity must be a positive whole number.");
     const av=norm(pick(r,"Availability (Yes/No)"));if(av&&!["yes","no","available","unavailable"].includes(av))warnings.push("Row "+rowNo+": Availability must be Yes or No.");
     const sess=norm(pick(r,"Available Sessions"));if(sess&&!["both","morning","afternoon","evening","all"].includes(sess))warnings.push("Row "+rowNo+": review Available Sessions '"+sess+"'.");
     const from=pick(r,"Available From"),to=pick(r,"Available To"),fd=dateValue(from),td=dateValue(to);if(from&&!fd||to&&!td)warnings.push("Row "+rowNo+": Available From/To contains an invalid date.");if(fd&&td&&fd>td)warnings.push("Row "+rowNo+": Available To is earlier than Available From.");
    }
    if(kind==="Demand Rules"){const v=pick(r,"Posts per Unit"),a=pick(r,"Adjustment per Station");if(v!==""&&(!Number.isFinite(Number(v))||Number(v)<0))warnings.push("Row "+rowNo+": Posts per Unit must be non-negative numeric.");if(a!==""&&!Number.isFinite(Number(a)))warnings.push("Row "+rowNo+": Adjustment per Station must be numeric.");}
    if(kind==="Training Plans"){const cap=pick(r,"Batch Capacity"),dur=pick(r,"Duration Days"),from=pick(r,"Start Date"),to=pick(r,"End Date"),fd=dateValue(from),td=dateValue(to);if(cap!==""&&(!Number.isInteger(Number(cap))||Number(cap)<1))warnings.push("Row "+rowNo+": Batch Capacity must be a positive whole number.");if(dur!==""&&(!Number.isInteger(Number(dur))||Number(dur)<1))warnings.push("Row "+rowNo+": Duration Days must be a positive whole number.");if(from&&!fd||to&&!td)warnings.push("Row "+rowNo+": Start/End Date contains an invalid date.");if(fd&&td&&fd>td)warnings.push("Row "+rowNo+": End Date cannot be before Start Date.");}
    const key=identity(kind,r);if(key&&seen.has(key))warnings.push("Row "+rowNo+": duplicate identity in this workbook; this row will be held for manual review, not merged.");else if(key)seen.add(key);
   });
   if(["Staff Data","Master Trainers"].includes(kind)){
    const cnicCounts=new Map<string,number>();parsed.forEach((r:any)=>{const c=String(pick(r,"CNIC #","CNIC")||"").replace(/\D/g,"");if(c)cnicCounts.set(c,(cnicCounts.get(c)||0)+1);});
    cnicCounts.forEach((n,c)=>{if(n>1)warnings.push("CNIC "+c+" appears "+n+" times in this workbook. Records remain separate and must be manually reviewed.");});
    const db=await supabase.from(kind==="Staff Data"?"election_staff":"master_trainers").select("cnic").eq("district_id",districtId);if(db.error)throw db.error;
    const existingCnic=new Set((db.data||[]).map((x:any)=>String(x.cnic||"").replace(/\D/g,"")).filter(Boolean));
    parsed.forEach((r:any,i:number)=>{const c=String(pick(r,"CNIC #","CNIC")||"").replace(/\D/g,"");if(c&&existingCnic.has(c))warnings.push("Row "+(selected.headerIndex+i+2)+": CNIC already exists in this district. Import matches by source/profile identity, never by CNIC alone.");});
   }
   if(kind==="Staff Data"){const db=await supabase.from("election_tehsils").select("name").eq("district_id",districtId);if(db.error)throw db.error;const known=new Set((db.data||[]).map(x=>norm(x.name)));parsed.forEach((r:any,i:number)=>{const t=String(pick(r,"Tehsil")||"").trim();if(t&&!known.has(norm(t)))warnings.push("Row "+(selected.headerIndex+i+2)+": Tehsil '"+t+"' is not in this district; import will hold this row until the Tehsil is added.");});}
   setUploadRows(prev=>({...prev,[kind]:parsed}));setUploadWarnings(warnings.slice(0,1000));setNotice("Preview ready: "+parsed.length.toLocaleString()+" rows from '"+selected.sheetName+"'. "+warnings.length+" validation warning(s); invalid rows will be held for correction, and no column positions were guessed.");
  }catch(e){setNotice("Could not prepare upload: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);if(uploadInput.current)uploadInput.current.value="";}
 }
 function downloadUploadTemplate(kind=section){
  const cfg=uploadConfig[kind];if(!cfg)return;
  const ws=XLSX.utils.aoa_to_sheet([cfg.headers]);ws["!cols"]=cfg.headers.map(h=>({wch:Math.max(18,h.length+2)}));
  const book=XLSX.utils.book_new();XLSX.utils.book_append_sheet(book,ws,kind.slice(0,31));XLSX.writeFile(book,"KPK_"+kind.replace(/[^A-Za-z0-9]+/g,"_")+"_Template.xlsx");
 }
 async function commitUpload(kind=section){
  const cfg=uploadConfig[kind],raw=uploadRows[kind]||[];if(!cfg||!raw.length||!districtId)return;
  setBusy(true);setNotice("Validating and importing "+raw.length+" "+kind+" rows…");
  const rowErrors:string[]=[];let importId:string|null=null;
  try{
   importId=await beginImportAudit(kind,uploadFileName||kind,raw.length);
   const existingResult=await fetchAllDistrictRows(cfg.table,"*",districtId);if(existingResult.error)throw existingResult.error;
   const existing=existingResult.data||[];
   const tehsilQ=kind==="Staff Data"?await supabase.from("election_tehsils").select("id,name").eq("district_id",districtId):{data:[],error:null};
   if(tehsilQ.error)throw tehsilQ.error;
   const tehsilMap=new Map<string,string>((tehsilQ.data||[]).map((x:any):[string,string]=>[norm(x.name),x.id]));
   const existingByKey=new Map<string,any>(),ambiguous=new Set<string>();
   for(const old of existing){const src=old.source_data||old.rule_data||old.plan_data||old;const key=identity(kind,kind==="District Settings"?{"Setting Key":old.setting_key}:kind==="Training Settings"?{"Training Setting Key":String(old.setting_key||"").replace(/^training:/,"")}:src);if(!key)continue;if(existingByKey.has(key)){ambiguous.add(key);existingByKey.delete(key);}else if(!ambiguous.has(key))existingByKey.set(key,old);}
   const seen=new Set<string>(),prepared:any[]=[];
   const jsonValue=(v:any)=>{if(v===undefined||v===null||v==="")return null;if(typeof v==="string"){try{return JSON.parse(v);}catch{return v;}}return v;};
   raw.forEach((r:any,index:number)=>{
    const rowNo=Number(r.__excel_row)||index+2,key=identity(kind,r);let reason="";const sourceRow=Object.fromEntries(Object.entries(r).filter(([k]:[string,any])=>k!=="__excel_row"));
    if(cfg.required.some(h=>!String(pick(r,...(kind==="Master Trainers"&&h==="Master Trainer Name"?["Master Trainer Name","Name","name"]:kind==="Training Venues"&&h==="Venue Name"?["Venue Name","venue_name","Name"]:kind==="Demand Rules"&&h==="Duty Role"?["Duty Role","Role"]:kind==="District Settings"?["Setting Key","Key","setting_key"]:kind==="Training Settings"?["Training Setting Key","Setting Key","Key","setting_key"]:kind==="Training Plans"?["Plan Type","plan_type"]:[h]))??"").trim()))reason="Missing required field(s).";
    if(key&&seen.has(key))reason="Duplicate identity in this upload file; held for manual review.";
    if(key)seen.add(key);
    let payload:any=null;
    if(kind==="Staff Data"){
     const genderRaw=String(pick(r,"Gender")||"").trim(),gender=genderRaw.toLowerCase()==="m"?"Male":genderRaw.toLowerCase()==="f"?"Female":genderRaw,cnic=String(pick(r,"CNIC #","CNIC")||"").replace(/\D/g,""),bps=String(pick(r,"BPS")??"").trim(),tehsil=String(pick(r,"Tehsil")||"").trim();
     if(!reason&&!["male","female"].includes(gender.toLowerCase()))reason="Gender must be Male or Female.";
     if(!reason&&cnic&&cnic.length!==13)reason="CNIC must contain 13 digits.";
     const mobileRaw=String(pick(r,"Mobile #","Mobile")||"").trim(),mobileDigits=mobileRaw.replace(/\D/g,"");if(!reason&&mobileRaw&&(mobileDigits.length<10||mobileDigits.length>15))reason="Mobile number must contain 10–15 digits.";
     if(!reason&&tehsil&&!tehsilMap.has(norm(tehsil)))reason="Tehsil does not exist in the selected district.";
     const availabilityRaw=String(pick(r,"Availability (Y/N)","Availability")||"Y").trim().toLowerCase();if(!reason&&!["y","n","yes","no","available","unavailable"].includes(availabilityRaw))reason="Availability must be Y/N or Yes/No.";
     if(!reason){const src={...sourceRow,Tehsil:tehsil,BPS:bps};payload={district_id:districtId,tehsil_id:tehsilMap.get(norm(tehsil))||null,source_staff_id:String(pick(r,"S.No","S No","Serial No")||"").trim()||null,name:String(pick(r,"Name of Officer/Official","Name")||"").trim(),gender:gender||null,cnic:cnic||null,mobile:String(pick(r,"Mobile #","Mobile")||"").trim()||null,department:String(pick(r,"Department")||"").trim()||null,designation:String(pick(r,"Designation")||"").trim()||null,bps_text:bps||null,place_of_posting:String(pick(r,"Place of Posting")||"").trim()||null,qualification:String(pick(r,"Qualification")||"").trim()||null,date_of_retirement:String(pick(r,"Date of Retirement")||"").trim()||null,availability:["n","no","unavailable"].includes(availabilityRaw)?"N":"Y",source_data:src};}
    }else if(kind==="Master Trainers"){
     const genderRaw=String(pick(r,"Gender")||"").trim(),gender=genderRaw.toLowerCase()==="m"?"Male":genderRaw.toLowerCase()==="f"?"Female":genderRaw;if(!reason&&!["male","female"].includes(gender.toLowerCase()))reason="Gender must be Male or Female.";
     if(!reason){const cnic=String(pick(r,"CNIC","CNIC #","cnic")||"").replace(/\D/g,"");if(!reason&&cnic&&cnic.length!==13)reason="CNIC must contain exactly 13 digits.";const mobileRaw=String(pick(r,"Mobile Number","Mobile #","mobile")||"").trim(),mobileDigits=mobileRaw.replace(/\D/g,"");if(!reason&&mobileRaw&&(mobileDigits.length<10||mobileDigits.length>15))reason="Trainer mobile number must contain 10–15 digits.";const src={...sourceRow,"Master Trainer Name":String(pick(r,"Master Trainer Name","Name","name")||"").trim(),Gender:gender,gender:gender.toLowerCase(),cnic,mobile:String(pick(r,"Mobile Number","Mobile #","mobile")||"").trim()};if(!reason)payload={district_id:districtId,name:src["Master Trainer Name"],gender,cnic:src.cnic||null,mobile:src.mobile||null,designation:String(pick(r,"Designation")||"").trim()||null,department:String(pick(r,"Department")||"").trim()||null,bps_text:String(pick(r,"BPS")||"").trim()||null,source_data:src};}
    }else if(kind==="Training Venues"){
     const gender=String(pick(r,"Gender")||"").trim(),capacity=Number(String(pick(r,"Maximum Capacity","Capacity","capacity")??"").replace(/,/g,"")),name=String(pick(r,"Venue Name","venue_name","Name")||"").trim(),room=String(pick(r,"Classroom Name/No.","Classroom","classroom")||"").trim();
     const avRaw=String(pick(r,"Availability (Yes/No)","availability")||"Yes").trim().toLowerCase(),availability=["no","unavailable"].includes(avRaw)?"No":"Yes";
     const sessRaw=String(pick(r,"Available Sessions","sessions")||"Both").trim().toLowerCase(),sessions=sessRaw==="afternoon"?"Evening":sessRaw==="all"?"Both":sessRaw.charAt(0).toUpperCase()+sessRaw.slice(1);
     const fromRaw=pick(r,"Available From","available_from"),toRaw=pick(r,"Available To","available_to"),from=dateValue(fromRaw),to=dateValue(toRaw);
     if(!reason&&!["male","female"].includes(gender.toLowerCase()))reason="Venue Gender must be Male or Female; shared rooms are not eligible for gender-separated training.";
     if(!reason&&(!name||!room))reason="Venue Name and Classroom are required.";
     if(!reason&&(!Number.isInteger(capacity)||capacity<1))reason="Maximum Capacity must be a positive whole number.";
     if(!reason&&!["yes","no","available","unavailable"].includes(avRaw))reason="Availability must be Yes or No.";
     if(!reason&&!["Both","Morning","Evening"].includes(sessions))reason="Available Sessions must be Both, Morning or Evening.";
     if(!reason&&(fromRaw&&!from||toRaw&&!to))reason="Available From/To contains an invalid date.";
     if(!reason&&from&&to&&from>to)reason="Available To cannot be before Available From.";
     if(!reason){const src={...sourceRow,gender:gender.toLowerCase(),classroom:room,availability:availability.toLowerCase(),sessions,available_from:from,available_to:to};payload={district_id:districtId,name,address:[room,gender,sessions].filter(Boolean).join(" · "),capacity,gender_group:gender,classroom:room,availability,available_sessions:sessions,available_from:from,available_to:to,source_data:src};}
    }else if(kind==="Demand Rules"){
     const role=String(pick(r,"Duty Role","Role")||"").trim(),per=Number(pick(r,"Posts per Unit")),rawAdjustment=pick(r,"Adjustment per Station");if(!reason&&(!Number.isFinite(per)||per<0))reason="Posts per Unit must be zero or a positive number.";
     if(!reason&&rawAdjustment!==""&&!Number.isFinite(Number(rawAdjustment)))reason="Adjustment per Station must be numeric.";
     if(!reason){const active=String(pick(r,"Active")??"true").trim().toLowerCase();if(!reason&&!["true","false","yes","no","1","0","active","inactive"].includes(active))reason="Active must be Yes/No or True/False.";const rule_data={...sourceRow,"Rule Key":String(pick(r,"Rule Key")||[role,pick(r,"Station Type"),pick(r,"Required Gender")].join("|"))};payload={district_id:districtId,role,station_type:String(pick(r,"Station Type")||"").trim()||null,gender:String(pick(r,"Required Gender","Gender")||"").trim()||null,basis:String(pick(r,"Basis")||"").trim()||null,per_unit:per,adjustment:pick(r,"Adjustment per Station")===""?null:Number(pick(r,"Adjustment per Station")),is_active:["false","no","0","inactive"].includes(active)?false:true,rule_data};}
    }else if(kind==="Training Plans"){
     const type=String(pick(r,"Plan Type","plan_type")||"").trim(),dur=pick(r,"Duration Days"),cap=pick(r,"Batch Capacity"),rawStart=pick(r,"Start Date","start_date"),rawEnd=pick(r,"End Date","end_date"),start=dateValue(rawStart),end=dateValue(rawEnd);
     if(!reason&&(rawStart&&!start||rawEnd&&!end))reason="Start Date or End Date is not a valid date.";
     if(!reason&&dur!==""&&(!Number.isInteger(Number(dur))||Number(dur)<1))reason="Duration Days must be a positive whole number.";
     if(!reason&&cap!==""&&(!Number.isInteger(Number(cap))||Number(cap)<1))reason="Batch Capacity must be a positive whole number.";
     if(!reason&&start&&end&&start>end)reason="End Date cannot be before Start Date.";
     if(!reason)payload={district_id:districtId,plan_type:type,name:String(pick(r,"Plan Name","Name")||type).trim(),start_date:start,end_date:end,duration_days:dur===""?null:Number(dur),batch_capacity:cap===""?null:Number(cap),plan_data:sourceRow};
    }else if(kind==="District Settings"||kind==="Training Settings"){
     const settingKey=String((kind==="Training Settings"?pick(r,"Training Setting Key","Setting Key","Key","setting_key"):pick(r,"Setting Key","Key","setting_key"))||"").trim();
     if(!reason)payload={district_id:districtId,setting_key:(kind==="Training Settings"?"training:":"")+settingKey,setting_value:jsonValue(kind==="Training Settings"?pick(r,"Training Setting Value","Setting Value","Value","setting_value"):pick(r,"Setting Value","Value","setting_value"))??""};
    }
    if(reason||!payload){rowErrors.push("Excel row "+rowNo+": "+(reason||"Could not map this row."));return;}
    if(key&&ambiguous.has(key)){rowErrors.push("Excel row "+rowNo+": matching database identity is ambiguous; row was not overwritten.");return;}
    const old=key?existingByKey.get(key):null;
    if(old?.id)payload.id=old.id;
    prepared.push(payload);
   });
   if(!prepared.length){const issueCount=await persistImportIssues(importId,kind,rowErrors,raw);await finishImportAudit(importId,"Needs correction",{rows_received:raw.length,rows_inserted:0,rows_updated:0,issues:issueCount});setUploadWarnings(rowErrors.slice(0,1000));await loadDistrictData();setNotice("Import review saved: "+raw.length+" source rows retained in the validation register; "+issueCount+" issue(s) need correction. No master records were changed.");return;}
   let sent=0;
   for(let i=0;i<prepared.length;i+=100){const part=prepared.slice(i,i+100);const {error}=await (supabase as any).from(cfg.table).upsert(part,{onConflict:"id"});if(error)throw new Error("Database rejected rows "+(i+1)+"–"+(i+part.length)+": "+error.message);sent+=part.length;setNotice("Saved "+sent+" / "+prepared.length+" valid "+kind+" rows…");}
   const issueCount=await persistImportIssues(importId,kind,rowErrors,raw);await finishImportAudit(importId,rowErrors.length?"Imported with issues":"Imported",{rows_received:raw.length,rows_inserted:prepared.filter((p:any)=>!p.id).length,rows_updated:prepared.filter((p:any)=>!!p.id).length,valid_rows:prepared.length,issues:issueCount});
   await loadDistrictData();const refreshed=await fetchAllDistrictRows(cfg.table,"*",districtId);if(refreshed.error)throw refreshed.error;setUploadRecords(refreshed.data||[]);
   setUploadRows(prev=>({...prev,[kind]:raw.filter((r:any,i:number)=>rowErrors.some(e=>e.startsWith("Excel row "+(i+2)+":")))}));setUploadWarnings(rowErrors.slice(0,1000));
   setNotice(kind+" import finished: "+prepared.filter((p:any)=>!p.id).length+" new rows inserted, "+prepared.filter((p:any)=>!!p.id).length+" existing rows updated, "+rowErrors.length+" rows held for correction. Existing rows not present in this file were left unchanged.");
  }catch(e){if(importId){try{await finishImportAudit(importId,"Failed",{error:e instanceof Error?e.message:String(e),rows_received:raw.length});}catch{}}setNotice(kind+" import failed: "+(e instanceof Error?e.message:String(e))+". Any earlier committed batches remain saved; refresh before retrying.");}
  finally{setBusy(false);}
 }

 async function uploadBatchWithSplit(part:DataRow[],startRow:number,importId?:string):Promise<number>{
  const cleanPart=part.map((r:any)=>Object.fromEntries(Object.entries(r).filter(([k]:[string,any])=>k!=="__excel_row")));const {data,error}=await supabase.rpc("import_district_data_rows",{p_district_id:districtId,p_rows:cleanPart});
  if(!error){const result:any=data||{};if(Array.isArray(result.row_errors)&&result.row_errors.length){const messages=result.row_errors.map((x:any)=>"Excel row "+(Number(part[Number(x.batch_row||1)-1]?.__excel_row)||startRow+Number(x.batch_row||1)+1)+": "+x.reason);setIssues(prev=>[...prev,...messages.map((x:string)=>"DATA "+x)]);if(importId)await persistImportIssues(importId,"DATA",messages,part);}return Number(result.rows_processed??part.length);}
  const message=error.message||"Database import failed";
  const timedOut=/statement timeout|timeout|canceling statement/i.test(message);
  if(timedOut&&part.length>1){
   const middle=Math.ceil(part.length/2);
   setNotice("A database batch was slow. Automatically splitting rows "+(startRow+1)+"–"+(startRow+part.length)+" into smaller safe batches…");
   const first=await uploadBatchWithSplit(part.slice(0,middle),startRow,importId);
   const second=await uploadBatchWithSplit(part.slice(middle),startRow+middle,importId);
   return first+second;
  }
  throw new Error("Rows "+(startRow+1)+"–"+(startRow+part.length)+" failed: "+message);
 }
 async function generateDutyAssignments(){
  if(!districtId||!stations.length){setNotice("Import polling-station DATA before generating duty assignments.");return;}
  if(!staffRecords.length){setNotice("Import Staff Data first. No staff roster is available for allocation.");setSection("Staff Data");return;}
  if(!confirm("Generate duty assignments for "+(activeDistrict?.name||"this district")+"?\n\nOnly staff marked Present/Attended in training will be eligible. The engine will assign Presiding Officer and Senior APO first from eligible BPS 16+ staff, then APO and PO from BPS 7–15, followed by surplus BPS 16+ staff. Gender will never be interchanged; home Tehsil is used before cross-Tehsil staff. Existing active assignments will be retained as Superseded history after the new set is safely saved."))return;
  setBusy(true);setNotice("Preparing staff pools and station demand…");
  try{
   const {data:tehsils,error:tehsilError}=await supabase.from("election_tehsils").select("id,name").eq("district_id",districtId);
   if(tehsilError)throw tehsilError;
   const tehsilById=new Map<string,string>((tehsils||[]).map((t:any):[string,string]=>[t.id,String(t.name)]));const knownTehsils=new Set((tehsils||[]).map((t:any)=>String(t.name).trim().toLowerCase()));
   const trainedParticipantIds=new Set(participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase())&&attendanceRecords.some((a:any)=>a.participant_id===p.id&&["present","attended"].includes(String(a.status||"").toLowerCase()))).map((p:any)=>p.staff_id));
   const cnicCounts=new Map<string,number>();staffRecords.forEach((r:any)=>{const c=String(r.cnic??r.source_data?.["CNIC #"]??"").replace(/\D/g,"");if(c)cnicCounts.set(c,(cnicCounts.get(c)||0)+1);});const duplicateCnics=new Set([...cnicCounts].filter(([,count])=>count>1).map(([cnic])=>cnic));
   const seenStaffIdentity=new Set<string>();const eligible=staffRecords.map((r:any)=>{const src=r.source_data||{};const name=String(r.name??src["Name of Officer/Official"]??"").trim();const rawGender=String(r.gender??src.Gender??"").trim().toLowerCase();const gender=rawGender==="male"||rawGender==="m"?"Male":rawGender==="female"||rawGender==="f"?"Female":"";const rawBps=String(r.bps_text??src.BPS??"").trim();const bps=rawBps!==""&&Number.isInteger(Number(rawBps))?Number(rawBps):null;const rawAvailability=String(r.availability??src["Availability (Y/N)"]??"").trim().toLowerCase();const tehsil=String(src.Tehsil??(tehsilById.get(r.tehsil_id)||"")).trim();const cnic=String(r.cnic??src["CNIC #"]??"").trim();return {id:r.id,name,gender,bps,rawBps,tehsil,availability:rawAvailability,cnic,designation:String(r.designation??src.Designation??"").trim()};}).filter((r:any)=>{if(!(r.id&&trainedParticipantIds.has(r.id)&&r.name&&r.gender&&r.tehsil&&knownTehsils.has(r.tehsil.toLowerCase())&&r.bps!==null&&r.bps>=7&&["y","yes","available"].includes(r.availability)))return false;const normalizedCnic=r.cnic.replace(/\D/g,"");if(normalizedCnic&&duplicateCnics.has(normalizedCnic))return false;const key=normalizedCnic||r.id;if(seenStaffIdentity.has(key))return false;seenStaffIdentity.add(key);return true;});
   const settingNumber=(key:string,fallback:number)=>{const raw=settingsDraft["allocation:"+key];const n=Number(raw);return raw!==undefined&&raw!==""&&Number.isFinite(n)?n:fallback;};
   const presMin=settingNumber("presiding_min_bps",16),seniorApoMin=settingNumber("senior_apo_min_bps",16);
   const apoMin=settingNumber("apo_min_bps",7),apoMax=settingNumber("apo_max_bps",15),poMin=settingNumber("po_min_bps",7),poMax=settingNumber("po_max_bps",15);
   const allowSeniorSurplus=String(settingsDraft["allocation:allow_senior_surplus_to_junior"]??"true").toLowerCase()==="true";
   const homeTehsilFirst=String(settingsDraft["allocation:home_tehsil_first"]??"true").toLowerCase()==="true";
   const seniorPool=eligible.filter((r:any)=>r.bps>=Math.max(presMin,seniorApoMin));
   const presPool=eligible.filter((r:any)=>r.bps>=presMin),seniorApoPool=eligible.filter((r:any)=>r.bps>=seniorApoMin);
   const apoPool=eligible.filter((r:any)=>r.bps>=apoMin&&r.bps<=apoMax),poPool=eligible.filter((r:any)=>r.bps>=poMin&&r.bps<=poMax);
   for(const pool of [seniorPool,presPool,seniorApoPool,apoPool,poPool])pool.sort((a:any,b:any)=>b.bps-a.bps);
   const used=new Set<string>(),generated:any[]=[];
   const roleDemand=(d:any,role:string,gender:string)=>{const suffix=gender==="Male"?"Male":"Female";const key=role==="Presiding Officer"?"pres":role==="Senior APO"?"srapo":role==="APO"?"apo":"po";return Number(d[key+suffix]||0);};
   const candidate=(pool:any[],tehsil:string,gender:string,homeOnly:boolean)=>pool.find((r:any)=>!used.has(r.id)&&r.gender===gender&&(homeOnly?r.tehsil.toLowerCase()===tehsil.toLowerCase():true));
   const fillRole=(role:string,group:string,pool:any[])=>{
    const passes=homeTehsilFirst?2:1;
    for(let pass=0;pass<passes;pass++){
     const homeOnly=homeTehsilFirst&&pass===0;
     for(const d of calculated){
      if(!d.id)continue;
      for(const gender of ["Male","Female"]){
       const need=roleDemand(d,role,gender);if(!need)continue;
       const already=generated.filter(x=>x.station_id===d.id&&x.role===role&&x.gender===gender).length;
       for(let slot=already+1;slot<=need;slot++){
        const staff=candidate(pool,d.tehsil,gender,homeOnly);if(!staff)break;
        used.add(staff.id);
        generated.push({district_id:districtId,staff_id:staff.id,station_id:d.id,role,assignment_status:"Draft",assignment_data:{slot_no:slot,gender,staff_tehsil:staff.tehsil,station_tehsil:d.tehsil,is_cross_tehsil:staff.tehsil.toLowerCase()!==d.tehsil.toLowerCase(),role_group:group,bps_text:staff.rawBps,station_name:d.stationName,council_type:d.councilType,council_no:d.councilNo,council_name:d.councilName,tehsil_ps_no:d.tehsilStationNo,nc_vc_ps_no:d.ncVcStationNo}});
       }
      }
     }
    }
   };
   fillRole("Presiding Officer","Presiding/Sr APO",presPool);
   fillRole("Senior APO","Presiding/Sr APO",seniorApoPool);
   fillRole("APO","APO/PO",apoPool);
   fillRole("PO","APO/PO",poPool);
   if(allowSeniorSurplus){fillRole("APO","APO/PO",seniorPool);fillRole("PO","APO/PO",seniorPool);}
   if(!generated.length&&demand>0)throw new Error("No eligible staff could be assigned. Check staff gender, Tehsil, availability and numeric BPS values.");
   const insertedIds:string[]=[];
   for(let i=0;i<generated.length;i+=250){
    const part=generated.slice(i,i+250);const {data,error}=await supabase.from("staff_assignments").insert(part).select("id");
    if(error)throw new Error("Assignment rows "+(i+1)+"–"+(i+part.length)+" failed: "+error.message);
    insertedIds.push(...(data||[]).map((x:any)=>x.id));setNotice("Saving duty assignments: "+insertedIds.length.toLocaleString()+" / "+generated.length.toLocaleString()+"…");
   }
   if(insertedIds.length){
    const oldActive=await supabase.from("staff_assignments").update({assignment_status:"Superseded"}).eq("district_id",districtId).eq("assignment_status","Active");
    if(oldActive.error)throw new Error("New assignments are saved as Draft, but old active assignments could not be archived: "+oldActive.error.message);
    for(let i=0;i<insertedIds.length;i+=250){const {error}=await supabase.from("staff_assignments").update({assignment_status:"Active"}).in("id",insertedIds.slice(i,i+250));if(error)throw new Error("Could not activate the new assignment batch: "+error.message);}
   }
   const reserveTargets=reserveSummary.categories;
   const reserveGenerated:any[]=[];
   const reserveCandidate=(role:string,gender:string)=>{const pools=role==="Presiding Officer"?[presPool]:role==="Senior APO"?[seniorApoPool]:role==="APO"?(allowSeniorSurplus?[apoPool,seniorPool]:[apoPool]):(allowSeniorSurplus?[poPool,seniorPool]:[poPool]);for(const pool of pools){const found=pool.find((r:any)=>!used.has(r.id)&&r.gender===gender);if(found)return found;}return null;};
   for(const target of reserveTargets){for(let n=0;n<target.reserve;n++){const staff=reserveCandidate(target.role,target.gender);if(!staff)break;used.add(staff.id);reserveGenerated.push({district_id:districtId,staff_id:staff.id,reserve_role:target.role,reserve_status:"Draft",reserve_data:{gender:staff.gender,bps_text:staff.rawBps,home_tehsil:staff.tehsil,source:"automatic "+reserveSummary.reservePercent+"% reserve allocation"}});}}
   const reserveIds:string[]=[];
   for(let i=0;i<reserveGenerated.length;i+=250){const {data,error}=await supabase.from("reserve_staff").insert(reserveGenerated.slice(i,i+250)).select("id");if(error)throw new Error("Duty assignments were saved, but reserve rows could not be saved: "+error.message);reserveIds.push(...(data||[]).map((x:any)=>x.id));}
   const oldReserve=await supabase.from("reserve_staff").update({reserve_status:"Superseded"}).eq("district_id",districtId).eq("reserve_status","Available");
   if(oldReserve.error)throw new Error("Assignments saved, but previous reserve records could not be archived: "+oldReserve.error.message);
   for(let i=0;i<reserveIds.length;i+=250){const {error}=await supabase.from("reserve_staff").update({reserve_status:"Available"}).in("id",reserveIds.slice(i,i+250));if(error)throw new Error("Assignments saved, but the new reserve pool could not be activated: "+error.message);}
   const unfilled=Math.max(0,demand-generated.length),cross=generated.filter(x=>x.assignment_data.is_cross_tehsil).length;
   const refreshed=await loadDistrictData();
   if(!refreshed){setNotice("Duty assignments were saved: "+generated.length.toLocaleString()+" of "+demand.toLocaleString()+" posts assigned. The dashboard refresh timed out, but saved assignments remain in Supabase. Do not click Calculate again; refresh the page after a short wait.");return;}
   setNotice("Duty calculation completed. Assigned "+generated.length.toLocaleString()+" of "+demand.toLocaleString()+" required posts; "+unfilled.toLocaleString()+" remain vacant. Cross-Tehsil assignments: "+cross.toLocaleString()+". Added "+reserveGenerated.length.toLocaleString()+" reserve staff against a "+reserveSummary.reservePercent+"% target of "+reserveSummary.totalReserve.toLocaleString()+". Non-numeric BPS, unavailable, incomplete or gender/Tehsil-mismatched staff were not guessed or assigned.");
  }catch(e){setNotice("Duty calculation stopped: "+(e instanceof Error?e.message:String(e))+". Any earlier committed Draft rows are retained; active assignments are not deleted.");}
  finally{setBusy(false);}
 }
 async function markTrainingAttendance(participant:any,status:string){
  if(!districtId||!participant?.id)return;setBusy(true);
  try{
   const today=new Date().toISOString().slice(0,10),old=attendanceRecords.find((a:any)=>a.participant_id===participant.id);
   const q=old?await supabase.from("training_attendance").update({attendance_date:today,status,remarks:status==="Absent"?"Absent from scheduled training":null}).eq("id",old.id).eq("district_id",districtId):await supabase.from("training_attendance").insert({district_id:districtId,participant_id:participant.id,attendance_date:today,status,remarks:status==="Absent"?"Absent from scheduled training":null});
   if(q.error)throw q.error;
   if(status==="Absent"){
    const revoked=await supabase.from("staff_assignments").update({assignment_status:"Superseded"}).eq("district_id",districtId).eq("staff_id",participant.staff_id).eq("assignment_status","Active").contains("assignment_data",{source:"training attendance"});
    if(revoked.error)throw revoked.error;
   }
   if(status==="Present"||status==="Attended"){
    const staff=staffRecords.find((x:any)=>x.id===participant.staff_id),role=String(participant.participant_data?.role||""),gender=String(staff?.gender||participant.participant_data?.gender||"").toLowerCase();
    const already=assignmentRecords.some((a:any)=>a.staff_id===participant.staff_id&&String(a.assignment_status).toLowerCase()==="active");
    if(staff&&!already){
     const key=role==="Presiding Officer"?"pres":role==="Senior APO"?"srapo":role==="APO"?"apo":role==="PO"?"po":"",g=gender==="male"?"Male":"Female",bps=Number(staff.bps_text??staff.source_data?.BPS),home=String(staff.source_data?.Tehsil||dashboard.tehsils.find((t:any)=>t.id===staff.tehsil_id)?.name||"");
     const valid=!!key&&(gender==="male"||gender==="female")&&(key==="pres"||key==="srapo"?bps>=16:bps>=7&&bps<=15);
     const ordered=[...calculated].sort((a:any,b:any)=>Number(String(a.tehsil).toLowerCase()!==home.toLowerCase())-Number(String(b.tehsil).toLowerCase()!==home.toLowerCase()));
     let target:any=null;
     if(valid)for(const st of ordered){const required=Number((st as any)[key+g]||0),used=assignmentRecords.filter((a:any)=>a.station_id===st.id&&a.role===role&&String(a.assignment_status).toLowerCase()==="active"&&String(staffRecords.find((x:any)=>x.id===a.staff_id)?.gender||"").toLowerCase()===gender).length;if(used<required){target=st;break;}}
     if(target){const ins=await supabase.from("staff_assignments").insert({district_id:districtId,staff_id:participant.staff_id,station_id:target.id,role,assignment_status:"Active",assignment_data:{source:"training attendance",attendance_status:status,auto_assigned:true,gender,staff_tehsil:home,station_tehsil:target.tehsil}});if(ins.error)throw ins.error;}
    }
    await supabase.from("training_participants").update({status:"Trained"}).eq("id",participant.id).eq("district_id",districtId);
   }
   await loadDistrictData();setNotice(status+" saved. "+(status==="Absent"?"This staff member remains ineligible for duty.":"Present staff are now eligible for automatic duty allocation where a matching vacancy exists."));
  }catch(e){setNotice("Attendance update failed: "+(e instanceof Error?e.message:String(e)));}finally{setBusy(false);}
 }

 async function markSelectedAttendance(status:string){
  if(!districtId||attendanceSaving)return;
  const selected=attendanceView.filter((x:any)=>attendanceSelectedIds.has(x.p.id));
  if(!selected.length){setNotice("Select at least one participant first.");return;}
  setAttendanceSaving(true);setNotice("Saving attendance for "+selected.length+" selected participants…");
  try{
   const today=new Date().toISOString().slice(0,10),selectedIds=selected.map((x:any)=>x.p.id),oldRows=selected.map((x:any)=>x.a).filter(Boolean),oldIds=new Set(oldRows.map((x:any)=>x.participant_id));
   const updateIds=oldRows.map((x:any)=>x.id);
   const updateQ=updateIds.length?await supabase.from("training_attendance").update({attendance_date:today,status,remarks:status==="Absent"?"Absent from scheduled training":null}).eq("district_id",districtId).in("id",updateIds).select("*"):{data:[],error:null};
   if(updateQ.error)throw updateQ.error;
   const inserts=selected.filter((x:any)=>!oldIds.has(x.p.id)).map((x:any)=>({district_id:districtId,participant_id:x.p.id,attendance_date:today,status,remarks:status==="Absent"?"Absent from scheduled training":null}));
   const insertQ=inserts.length?await supabase.from("training_attendance").insert(inserts).select("*"):{data:[],error:null};
   if(insertQ.error)throw insertQ.error;
   if(status==="Absent"){
    const staffIds=[...new Set(selected.map((x:any)=>x.p.staff_id).filter(Boolean))];
    if(staffIds.length){const revoked=await supabase.from("staff_assignments").update({assignment_status:"Superseded"}).eq("district_id",districtId).eq("assignment_status","Active").contains("assignment_data",{source:"training attendance"}).in("staff_id",staffIds);if(revoked.error)throw revoked.error;}
   }else if(status==="Present"||status==="Attended"){
    const trained=await supabase.from("training_participants").update({status:"Trained"}).eq("district_id",districtId).in("id",selectedIds);
    if(trained.error)throw trained.error;
    const activeStaff=new Set(assignmentRecords.filter((a:any)=>String(a.assignment_status).toLowerCase()==="active").map((a:any)=>a.staff_id));
    const pendingAssignments:any[]=[];
    for(const x of selected){
     const staff=x.st,participant=x.p,role=x.role,gender=String(staff?.gender||participant.participant_data?.gender||"").toLowerCase();
     if(!staff||activeStaff.has(participant.staff_id))continue;
     const key=role==="Presiding Officer"?"pres":role==="Senior APO"?"srapo":role==="APO"?"apo":role==="PO"?"po":"",g=gender==="male"?"Male":"Female",bps=Number(staff.bps_text??staff.source_data?.BPS),home=String(staff.source_data?.Tehsil||dashboard.tehsils.find((t:any)=>t.id===staff.tehsil_id)?.name||"");
     const valid=!!key&&(gender==="male"||gender==="female")&&(key==="pres"||key==="srapo"?bps>=16:bps>=7&&bps<=15);
     if(!valid)continue;
     const ordered=[...calculated].sort((a:any,b:any)=>Number(String(a.tehsil).toLowerCase()!==home.toLowerCase())-Number(String(b.tehsil).toLowerCase()!==home.toLowerCase()));
     let target:any=null;
     for(const st of ordered){const required=Number((st as any)[key+g]||0),used=assignmentRecords.filter((a:any)=>a.station_id===st.id&&a.role===role&&String(a.assignment_status).toLowerCase()==="active"&&String(staffRecords.find((z:any)=>z.id===a.staff_id)?.gender||"").toLowerCase()===gender).length+pendingAssignments.filter((a:any)=>a.station_id===st.id&&a.role===role&&String(a.assignment_data?.gender||"").toLowerCase()===gender).length;if(used<required){target=st;break;}}
     if(target){pendingAssignments.push({district_id:districtId,staff_id:participant.staff_id,station_id:target.id,role,assignment_status:"Active",assignment_data:{source:"training attendance",attendance_status:status,auto_assigned:true,gender,staff_tehsil:home,station_tehsil:target.tehsil}});activeStaff.add(participant.staff_id);}
    }
    if(pendingAssignments.length){const assigned=await supabase.from("staff_assignments").insert(pendingAssignments).select("*");if(assigned.error)throw assigned.error;setAssignmentRecords((prev:any[])=>[...prev,...(assigned.data||[])]);}
   }
   const saved=[...(updateQ.data||[]),...(insertQ.data||[])];
   setAttendanceRecords((prev:any[])=>[...prev.filter((a:any)=>!selectedIds.includes(a.participant_id)),...saved]);
   if(status==="Present"||status==="Attended")setParticipantRecords((prev:any[])=>prev.map((p:any)=>selectedIds.includes(p.id)?{...p,status:"Trained"}:p));
   setAttendanceSelectedIds(new Set());
   setNotice(status+" attendance saved for "+selected.length+" participants. No full district reload was performed.");
  }catch(e){setNotice("Bulk attendance save failed: "+(e instanceof Error?e.message:String(e)));}
  finally{setAttendanceSaving(false);}
 }
 async function setMasterTrainerState(trainer:any,action:"verify"|"disable"|"enable"){
  if(!districtId||!trainer?.id)return;
  const nextStatus=action==="disable"?"Disabled":"Active";
  const nextPlaceholder=action==="verify"?false:Boolean(trainer.is_placeholder);
  if(action==="disable"&&!confirm("Disable "+(trainer.name||"this master trainer")+"? This trainer will be excluded from future training batches."))return;
  setTrainerSavingIds(p=>new Set(p).add(trainer.id));
  try{
   const nextSourceData={...(trainer.source_data||{}),"Verification Status":nextPlaceholder?"Pending":"Verified","Availability Status":nextStatus};
   const {data,error}=await supabase.from("master_trainers")
    .update({is_placeholder:nextPlaceholder,availability_status:nextStatus,source_data:nextSourceData})
    .eq("id",trainer.id).eq("district_id",districtId).select("id").maybeSingle();
   if(error)throw error;
   if(!data?.id)throw new Error("No trainer was updated. Refresh the page and try again.");
   // Update only this trainer in local state. Do not reload every district table
   // or fetch the entire master_trainers table after a single-row change.
   const updated={...trainer,is_placeholder:nextPlaceholder,availability_status:nextStatus,source_data:nextSourceData};
   setTrainerRecords((current:any[])=>current.map((item:any)=>item.id===trainer.id?{...item,...updated}:item));
   setUploadRecords((current:any[])=>current.map((item:any)=>item.id===trainer.id?{...item,...updated}:item));
   setNotice(action==="verify"?"Master trainer verified and enabled.":action==="disable"?"Master trainer disabled and excluded from future batches.":"Master trainer enabled.");
  }catch(e){setNotice("Master trainer update failed: "+(e instanceof Error?e.message:String(e)));}finally{setTrainerSavingIds(p=>{const n=new Set(p);n.delete(trainer.id);return n;});}
 }
 async function resetTrainingPlanBatches(planType:string){
  if(!districtId)return;
  const plan=trainingPlanRecords.find((p:any)=>p.plan_type===planType);
  if(!plan){setNotice("The selected training plan was not found.");return;}
  const selectedBatches=batchRecords.filter((b:any)=>b.plan_id===plan.id);
  if(!selectedBatches.length){setNotice("This training plan has no saved batches to reset.");return;}
  const batchIds=new Set(selectedBatches.map((b:any)=>b.id));
  const selectedParticipants=participantRecords.filter((p:any)=>batchIds.has(p.batch_id));
  const participantIds=new Set(selectedParticipants.map((p:any)=>p.id));
  const selectedAttendance=attendanceRecords.filter((a:any)=>participantIds.has(a.participant_id));
  const label=planType==="presiding_srapo"?"Presiding / Senior APO":"APO / PO";
  if(!confirm("RESET ONLY "+label+": Delete "+selectedBatches.length+" batches, "+selectedParticipants.length+" participants and "+selectedAttendance.length+" attendance records for this plan? The other training plan and its records will remain untouched. This cannot be undone."))return;
  setBusy(true);setNotice("Resetting only "+label+" batches…");
  try{
   const {error}=await supabase.from("training_batches").delete().eq("district_id",districtId).eq("plan_id",plan.id);
   if(error)throw error;
   await loadDistrictData();
   setAttendanceBatchFilter("all");setAttendanceGroupFilter("all");setAttendanceSelectedIds(new Set());
   setNotice(label+" reset complete. "+selectedBatches.length+" batches, "+selectedParticipants.length+" participants and "+selectedAttendance.length+" attendance records were deleted. The other training plan was preserved.");
  }catch(e){setNotice("Plan-specific reset failed: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 async function resetTrainingBatches(){
  if(!districtId||!batchRecords.length)return;
  const participantCount=participantRecords.length,attendanceCount=attendanceRecords.length,batchCount=batchRecords.length;
  if(!confirm("PERMANENT RESET: Delete all "+batchCount+" generated batches, "+participantCount+" linked participants and "+attendanceCount+" attendance records for "+(activeDistrict?.name||"this district")+"? This cannot be undone. Staff register, polling stations, assignments, master trainers, venues and training plan settings will remain unchanged."))return;
  setBusy(true);setNotice("Permanently deleting generated training data…");
  try{
   // training_batches -> training_participants -> training_attendance use ON DELETE CASCADE.
   // Deleting district-scoped batches therefore removes only generated training records.
   const {error}=await supabase.from("training_batches").delete().eq("district_id",districtId);
   if(error)throw error;
   await loadDistrictData();
   setAttendanceBatchFilter("all");setAttendanceGroupFilter("all");setAttendanceSelectedIds(new Set());
   setNotice("Training reset complete. "+batchCount+" batches, "+participantCount+" participants and "+attendanceCount+" attendance records were permanently deleted. Master data and training settings were kept.");
  }catch(e){setNotice("Training reset failed: "+(e instanceof Error?e.message:String(e)));}
  finally{setBusy(false);}
 }
 async function createManualTrainingBatch(){
  if(!districtId){setNotice("Select a district first.");return;}
  const isPres=manualBatchGroup==="Presiding / Senior APO",planType=isPres?"presiding_srapo":"apo_po";
  const plan=trainingPlanRecords.find((p:any)=>p.plan_type===planType);
  if(!plan){setNotice("The required training plan is missing. Add it in Settings & Rules first.");return;}
  const selected=staffRecords.filter((s:any)=>manualBatchSelectedIds.has(s.id));
  if(!selected.length){setNotice("Select at least one staff member for the manual batch.");return;}
  const venue=venueRecords.find((v:any)=>v.id===manualBatchVenueId);
  if(!venue){setNotice("Select a valid training venue/classroom.");return;}
  const gender=manualBatchGender.toLowerCase();
  const venueGender=String(venue.gender_group||venue.source_data?.gender||"").toLowerCase();
  const available=["yes","y","available","true","1"].includes(String(venue.availability??venue.source_data?.availability??"yes").toLowerCase());
  const capacity=Number(manualBatchCapacity),venueCapacity=Number(venue.capacity||0);
  if(venueGender!==gender||!available||!Number.isInteger(capacity)||capacity<1||capacity>venueCapacity){setNotice("The selected venue must be available for the same gender, and batch capacity cannot exceed its room capacity.");return;}
  if(selected.length>capacity){setNotice("Selected staff ("+selected.length+") exceed the batch capacity ("+capacity+").");return;}
  if(!manualBatchDate){setNotice("Choose the training date.");return;}
  if(plan.start_date&&manualBatchDate<plan.start_date||plan.end_date&&manualBatchDate>plan.end_date){setNotice("The manual batch date must be within the saved training plan dates.");return;}
  const dateObj=new Date(manualBatchDate+"T12:00:00");
  if(dateObj.getDay()===0&&String(trainingDraft.include_sunday??"false").toLowerCase()!=="true"){setNotice("Sunday training is disabled in Training Settings.");return;}
  const venueFrom=String(venue.available_from||venue.source_data?.available_from||""),venueTo=String(venue.available_to||venue.source_data?.available_to||"");
  if(venueFrom&&manualBatchDate<venueFrom||venueTo&&manualBatchDate>venueTo){setNotice("The selected venue is not available on "+manualBatchDate+".");return;}
  const sessions=String(venue.available_sessions||venue.source_data?.sessions||"Both").toLowerCase();
  if(sessions!=="both"&&sessions!==manualBatchSession.toLowerCase()){setNotice("The selected venue is not available for the "+manualBatchSession+" session.");return;}
  if(batchRecords.some((b:any)=>b.venue_id===venue.id&&String(b.training_date||"").slice(0,10)===manualBatchDate&&String(b.batch_data?.session||"").toLowerCase()===manualBatchSession.toLowerCase())){setNotice("This venue already has a batch in the selected session on that date.");return;}
  const alreadyAssigned=new Set(participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase())).map((p:any)=>p.staff_id));
  const read=(s:any,...keys:string[])=>{for(const k of keys){const v=s?.[k]??s?.source_data?.[k];if(v!==undefined&&v!==null&&String(v).trim()!=="")return String(v).trim();}return "";};
  const cnics=new Map<string,number>();staffRecords.forEach((s:any)=>{const n=read(s,"cnic","CNIC #").replace(/\D/g,"");if(n)cnics.set(n,(cnics.get(n)||0)+1);});
  for(const s of selected){
   const bps=Number(read(s,"bps_text","BPS")),g=read(s,"gender","Gender").toLowerCase(),cnic=read(s,"cnic","CNIC #").replace(/\D/g,""),availability=read(s,"availability","Availability (Y/N)").toLowerCase();
   if(g!==gender||!read(s,"name","Name of Officer/Official")||!Number.isInteger(bps)||bps<7||!["y","yes","available"].includes(availability)||alreadyAssigned.has(s.id)||cnic&&cnics.get(cnic)!==1){setNotice("Manual assignment blocked: "+read(s,"name","Name of Officer/Official")+" is not eligible, is already assigned, or has a duplicate CNIC.");return;}
   if(isPres&&bps<16){setNotice("Presiding / Senior APO batches require BPS 16 or above.");return;}
   if(!isPres&&bps>15&&!(bps===16&&String(trainingDraft.allow_bps16_surplus_for_apo??"true").toLowerCase()==="true")){setNotice("APO + PO batches accept BPS 7–15, plus surplus BPS 16 only when the district rule is enabled.");return;}
  }
  const activeTrainers=trainerRecords.filter((t:any)=>t.is_placeholder!==true&&String(t.availability_status||"").toLowerCase()==="active");
  const isPresBatch=manualBatchGroup==="Presiding / Senior APO";
  const firstTrainerGender=gender;
  const trainers=activeTrainers.filter((t:any)=>String(t.gender||"").toLowerCase()===firstTrainerGender);
  const trainer=manualBatchTrainerId?trainers.find((t:any)=>t.id===manualBatchTrainerId):null;
  const secondTrainers=activeTrainers.filter((t:any)=>String(t.gender||"").toLowerCase()===gender);
  const trainer2=manualBatchTrainer2Id?secondTrainers.find((t:any)=>t.id===manualBatchTrainer2Id):null;
  if(manualBatchTrainerId&&!trainer){setNotice("Select an active same-gender master trainer.");return;}
  if(isPresBatch&&(!trainer||!trainer2||trainer.id===trainer2.id)){setNotice("Presiding / Senior APO batches require two different active master trainers of the selected batch gender.");return;}
  if(!isPresBatch&&manualBatchTrainer2Id){setNotice("APO + PO batches require exactly one same-gender master trainer.");return;}
  const lastNumber=Math.max(0,...batchRecords.filter((b:any)=>b.plan_id===plan.id).map((b:any)=>Number(b.batch_number)||0));
  const roleGroup=isPres?"Presiding / Senior APO":"APO + PO combined";
  setBusy(true);setNotice("Creating manual training batch…");
  let batchId:string|null=null;
  try{
   const {data:batch,error:batchError}=await supabase.from("training_batches").insert({district_id:districtId,plan_id:plan.id,batch_number:lastNumber+1,training_date:manualBatchDate,start_time:manualBatchSession==="Morning"?(trainingDraft.morning_start||"09:00"):(trainingDraft.evening_start||"14:00"),end_time:manualBatchSession==="Morning"?(trainingDraft.morning_end||"12:00"):(trainingDraft.evening_end||"17:00"),gender_group:manualBatchGender,role_group:roleGroup,venue_id:venue.id,capacity,batch_data:{generation_status:"Active",manual:true,required_seats:selected.length,assigned_seats:selected.length,missing_staff_count:0,end_date:manualBatchDate,duration_days:1,session:manualBatchSession,venue_name:venue.name,classroom:venue.classroom||venue.source_data?.classroom||"",master_trainer_id:trainer?.id||null,master_trainer_name:trainer?.name||"",second_master_trainer_id:trainer2?.id||null,second_master_trainer_name:trainer2?.name||"",trainer_assignment_status:isPresBatch?(trainer&&trainer2?"Assigned":"Trainer Pair Required"):(trainer?"Assigned":"Trainer Required")}}).select("id").single();
   if(batchError)throw batchError;batchId=batch.id;
   const participantRows=selected.map((s:any)=>{const d=read(s,"designation","Designation").toLowerCase(),bps=Number(read(s,"bps_text","BPS"));let role="APO";if(isPres)role=d.includes("senior")&&d.includes("apo")?"Senior APO":"Presiding Officer";else if(bps===16)role="APO";else role=d.includes("polling officer")&&!d.includes("assistant")?"PO":"APO";return {district_id:districtId,plan_id:plan.id,batch_id:batchId,staff_id:s.id,status:"Assigned",participant_data:{role,gender:manualBatchGender,staff_name:read(s,"name","Name of Officer/Official"),source:"Manual Assignment",training_group:roleGroup}};});
   const {error:participantError}=await supabase.from("training_participants").insert(participantRows);
   if(participantError)throw participantError;
   await loadDistrictData();setManualBatchSelectedIds(new Set());setManualBatchSearch("");setManualBatchOpen(false);
   setNotice("Manual batch "+(lastNumber+1)+" created with "+participantRows.length+" staff members. Existing batches and attendance were preserved.");
  }catch(e){
   if(batchId){const cleanup=await supabase.from("training_batches").delete().eq("id",batchId).eq("district_id",districtId);if(cleanup.error)setNotice("Manual batch creation failed: "+(e instanceof Error?e.message:String(e))+". Cleanup failed: "+cleanup.error.message);else setNotice("Manual batch creation failed; its partial records were removed: "+(e instanceof Error?e.message:String(e)));}
   else setNotice("Manual batch creation failed: "+(e instanceof Error?e.message:String(e)));
  }finally{setBusy(false);}
 }
 async function generateTrainingBatches(){
  if(!districtId)return;
  if(!staffRecords.length){setNotice("Import staff register data before generating training batches.");setSection("Staff Data");return;}
  const plansQ=await supabase.from("training_plans").select("*").eq("district_id",districtId);
  if(plansQ.error){setNotice(plansQ.error.message);return;}
  const plans=plansQ.data||[];
  const presPlan=plans.find((p:any)=>p.plan_type==="presiding_srapo"),apoPlan=plans.find((p:any)=>p.plan_type==="apo_po");
  if(!presPlan||!apoPlan){setNotice("Both training programme definitions are required before batch generation.");return;}
  const normRole=(v:string)=>{const x=String(v||"").toLowerCase().replace(/[^a-z]/g,"");if(x==="presiding"||x==="presidingofficer"||x==="pro")return "Presiding Officer";if(x==="seniorapo"||x==="srapo")return "Senior APO";if(x==="apo")return "APO";if(x==="po"||x==="pollingofficer")return "PO";return String(v||"");};
  const staffById=new Map(staffRecords.map((x:any)=>[x.id,x]));
  const trainedStaffIds=new Set<string>();
  const allPeople:any[]=[];
  const readStaff=(st:any,...keys:string[])=>{for(const k of keys){const v=st?.[k]??st?.source_data?.[k];if(v!==undefined&&v!==null&&String(v).trim()!=="")return String(v).trim();}return "";};
  const duplicateCnic=new Map<string,number>();staffRecords.forEach((st:any)=>{const c=readStaff(st,"cnic","CNIC #").replace(/\D/g,"");if(c)duplicateCnic.set(c,(duplicateCnic.get(c)||0)+1);});
  const eligibleTrainingStaff=staffRecords.filter((st:any)=>{const name=readStaff(st,"name","Name of Officer/Official"),g=readStaff(st,"gender","Gender").toLowerCase(),bps=Number(readStaff(st,"bps_text","BPS")),av=readStaff(st,"availability","Availability (Y/N)").toLowerCase(),c=readStaff(st,"cnic","CNIC #").replace(/\D/g,"");return !!name&&(g==="male"||g==="female")&&Number.isInteger(bps)&&bps>=7&&["y","yes","available"].includes(av)&&(!c||duplicateCnic.get(c)===1);});
  const selectedTrainingStaff=new Set<string>();
  const targetFor=(role:string,gender:string)=>reserveSummary.categories.find((x:any)=>x.role===role&&String(x.gender).toLowerCase()===gender)?.training||0;
  const bpsOf=(st:any)=>Number(readStaff(st,"bps_text","BPS"));
  const addPeople=(pool:any[],role:string,gender:string,target:number)=>{
   const ordered=pool.filter(st=>!trainedStaffIds.has(st.id)&&!selectedTrainingStaff.has(st.id)).sort((a:any,b:any)=>bpsOf(b)-bpsOf(a)||String(readStaff(a,"name","Name of Officer/Official")).localeCompare(String(readStaff(b,"name","Name of Officer/Official"))));
   for(const st of ordered.slice(0,Math.max(0,target))){selectedTrainingStaff.add(st.id);allPeople.push({staff_id:st.id,role,gender,name:readStaff(st,"name","Name of Officer/Official"),source:"Staff Register"});}
  };
  const allowBps16Surplus=String(trainingDraft.allow_bps16_surplus_for_apo??"true").toLowerCase()==="true";
  for(const gender of ["male","female"]){
   const senior=eligibleTrainingStaff.filter(st=>readStaff(st,"gender","Gender").toLowerCase()===gender&&bpsOf(st)>=16);
   const junior=eligibleTrainingStaff.filter(st=>readStaff(st,"gender","Gender").toLowerCase()===gender&&bpsOf(st)>=7&&bpsOf(st)<=15);
   // Senior roles are filled first. This preserves the original Presiding + Senior APO group.
   addPeople(senior,"Presiding Officer",gender,targetFor("Presiding Officer",gender));
   addPeople(senior,"Senior APO",gender,targetFor("Senior APO",gender));
   // Keep PO posts on the BPS 7–15 pool first, then allocate the remaining junior pool to APO.
   // Any remaining BPS 16 staff are then used only for APO seats, as configured by the district rule.
   addPeople(junior,"PO",gender,targetFor("PO",gender));
   const juniorForApo=junior.filter(st=>!selectedTrainingStaff.has(st.id));
   const apoTarget=targetFor("APO",gender);
   addPeople(juniorForApo,"APO",gender,apoTarget);
   const apoAssigned=allPeople.filter(p=>p.gender===gender&&p.role==="APO").length;
   if(allowBps16Surplus&&apoAssigned<apoTarget){
    const surplusBps16=senior.filter(st=>bpsOf(st)===16&&!selectedTrainingStaff.has(st.id));
    addPeople(surplusBps16,"APO",gender,apoTarget-apoAssigned);
   }
  }
  const roomQ=await supabase.from("training_rooms").select("*").eq("district_id",districtId);if(roomQ.error)throw roomQ.error;const roomByVenue=new Map((roomQ.data||[]).map((r:any)=>[r.venue_id,r]));
  const usedPeople=new Set<string>();const batchesToSave:any[]=[],participantsToSave:any[]=[];const apoTrainerUse=new Set<string>();
  const includeSunday=String(trainingDraft.include_sunday??"false").toLowerCase()==="true";
  const dateObj=(v:string)=>{const [y,m,d]=String(v).split("-").map(Number);return new Date(Date.UTC(y,m-1,d,12));};
  const dateText=(d:Date)=>d.toISOString().slice(0,10);
  const addWorkingDays=(date:string,n:number)=>{const d=dateObj(date);let added=0;while(added<n){d.setUTCDate(d.getUTCDate()+1);if(includeSunday||d.getUTCDay()!==0)added++;}return dateText(d);};
  const workingDate=(date:string)=>includeSunday||dateObj(date).getUTCDay()!==0;
  const time=(key:string,fallback:string)=>String(trainingDraft[key]||fallback);
  const nextWorkingDate=(date:string)=>{let d=dateObj(date);do{d.setUTCDate(d.getUTCDate()+1);}while(!includeSunday&&d.getUTCDay()===0);return dateText(d);};
  const presEndForAuto=String(trainingDraft.pres_end_date||presPlan.end_date||"");
  let batchNumber=0;
  const savedPlanIds=new Set(batchRecords.filter((b:any)=>String(b.batch_data?.generation_status||"Active").toLowerCase()!=="superseded").map((b:any)=>b.plan_id));
  for(const plan of [presPlan,apoPlan]){
   // Generate only missing programme plans; keep the other plan untouched.
   if(savedPlanIds.has(plan.id))continue;
   const isPres=plan.plan_type==="presiding_srapo",roleGroup=isPres?"Presiding / Senior APO":"APO + PO combined";
   const apoPoCap=Math.min(Number(trainingDraft.apo_batch_size||plan.plan_data?.apo_batch_size||plan.batch_capacity||40),Number(trainingDraft.po_batch_size||plan.plan_data?.po_batch_size||plan.batch_capacity||40));
   const cap=Number(isPres?(trainingDraft.pres_batch_size||plan.plan_data?.pres_batch_size||plan.batch_capacity||25):apoPoCap);
   const duration=Number(isPres?(trainingDraft.pres_duration_days||plan.plan_data?.pres_duration_days||plan.duration_days||1):Math.max(Number(trainingDraft.apo_duration_days||plan.plan_data?.apo_duration_days||plan.duration_days||1),Number(trainingDraft.po_duration_days||plan.plan_data?.po_duration_days||plan.duration_days||1)));
   const autoApoStart=String(trainingDraft.apo_start_mode||"auto").toLowerCase()==="auto"&&presEndForAuto?nextWorkingDate(presEndForAuto):"";
   const start=String(isPres?(trainingDraft.pres_start_date||plan.start_date||""):(autoApoStart||trainingDraft.apo_start_date||plan.start_date||""));
   const end=String(trainingDraft[isPres?"pres_end_date":"apo_end_date"]||plan.end_date||"");
   if(!start||!end||!Number.isInteger(cap)||cap<1||!Number.isInteger(duration)||duration<1)throw new Error(roleGroup+" has invalid date, capacity or duration settings.");
   const planData=plan.plan_data||{};
   const morningStart=time("morning_start",planData.morning_start||"09:00"),morningEnd=time("morning_end",planData.morning_end||"12:00");
   const eveningStart=time("evening_start",planData.evening_start||"14:00"),eveningEnd=time("evening_end",planData.evening_end||"17:00");
   const batchStart:number[]=[];
   const venueRows=venueRecords.filter(v=>{const g=String(v.gender_group||v.source_data?.gender||"").toLowerCase();return (g==="male"||g==="female")&&String(v.availability??v.source_data?.availability??"yes").toLowerCase()!=="no"&&Number(v.capacity)>0&&!!String(v.classroom||v.source_data?.classroom||"").trim();});
   for(const gender of ["Male","Female"]){
    const g=gender.toLowerCase();
    const requiredSeats=trainingProjection.groups.find(x=>x.group===roleGroup&&x.gender===gender)?.seats||0;
    if(!requiredSeats)continue;
    const venues=venueRows.filter(v=>String(v.gender_group||v.source_data?.gender||"").toLowerCase()===g).sort((a,b)=>String(a.classroom||a.source_data?.classroom||a.address||"").localeCompare(String(b.classroom||b.source_data?.classroom||b.address||"")));
    if(!venues.length)throw new Error("No "+gender+" classroom is available for "+roleGroup+". Add or update its venue records.");
    const venueCapacity=Math.min(...venues.map(v=>Number(v.capacity)||cap));
    const effectiveCap=Math.max(1,Math.min(cap,venueCapacity));
    const neededBatches=Math.ceil(requiredSeats/effectiveCap);
    const people=allPeople.filter(p=>p.gender===g&&(isPres?["Presiding Officer","Senior APO"].includes(p.role):["APO","PO"].includes(p.role))&&!usedPeople.has(p.staff_id)&&!trainedStaffIds.has(p.staff_id));
    // Match the reference HTML mixedSlices rule: start each 25-seat batch
    // with floor(capacity/2) from each role, then give the remaining seat(s)
    // to the role with the larger remaining queue. If one role is exhausted,
    // the other role fills the available seats. This prevents role-by-role
    // blocks (all Presiding first, then all Senior APO) inside the batch.
    const mixedRoleSlices=(poolsInput:Record<string,any[]>,capacity:number)=>{
     const pools:Record<string,any[]>={};Object.keys(poolsInput).forEach(k=>pools[k]=[...poolsInput[k]]);
     const keys=Object.keys(pools),slices:any[][]=[];
     while(keys.some(k=>pools[k].length)){
      const active=keys.filter(k=>pools[k].length),slice:any[]=[];
      if(active.length===1)slice.push(...pools[active[0]].splice(0,capacity));
      else{
       const half=Math.floor(capacity/2);
       active.forEach(k=>slice.push(...pools[k].splice(0,half)));
       let left=capacity-slice.length;
       while(left>0){
        const available=keys.filter(k=>pools[k].length);
        if(!available.length)break;
        available.sort((a,b)=>pools[b].length-pools[a].length);
        const take=Math.min(left,pools[available[0]].length);
        slice.push(...pools[available[0]].splice(0,take));left-=take;
       }
      }
      if(slice.length)slices.push(slice);
     }
     // Keep each slice as a separate batch. Flattening here was the defect:
     // it placed all Presiding Officers into early batches and Senior APOs later.
     return slices;
    };
    const rolePools:Record<string,any[]>=isPres
     ?{"Presiding Officer":people.filter(p=>p.role==="Presiding Officer"),"Senior APO":people.filter(p=>p.role==="Senior APO")}
     :{"APO":people.filter(p=>p.role==="APO"),"PO":people.filter(p=>p.role==="PO")};
    const batchSlices=mixedRoleSlices(rolePools,effectiveCap);
    const activeTrainers=trainerRecords.filter(t=>t.is_placeholder!==true&&String(t.availability_status||"").toLowerCase()==="active");
    const trainersForGender=activeTrainers.filter(t=>String(t.gender||"").toLowerCase()===g);
    const trainerLoad=new Map<string,number>();
    for(let bi=0;bi<neededBatches;bi++){
     // Reference HTML rule: one two-day Presiding/Sr APO batch occupies one
     // classroom across Morning + Evening, with TWO trainers of that batch's
     // own gender. Male batches get two male trainers; female batches get two
     // female trainers. APO/PO remains one same-gender trainer per shift batch.
     const daySlot=isPres?Math.floor(bi/venues.length):Math.floor(bi/(venues.length*2));
     const roomSlot=isPres?bi%venues.length:Math.floor((bi%(venues.length*2))/2);
     const sessionNo=isPres?0:bi%2;
     let batchDate=start;for(let d=0;d<daySlot*duration;d++)batchDate=addWorkingDays(batchDate,1);
     let lastDate=batchDate;for(let d=1;d<duration;d++)lastDate=addWorkingDays(lastDate,1);
     if(!workingDate(batchDate)||lastDate>end||batchDate>end)throw new Error(roleGroup+" "+gender+" schedule exceeds its saved end date "+end+". Extend the plan dates or adjust capacity/duration.");
     const venue=venues[roomSlot%venues.length],vFrom=String(venue.available_from||venue.source_data?.available_from||"");const vTo=String(venue.available_to||venue.source_data?.available_to||"");
     if(vFrom&&batchDate<vFrom||vTo&&lastDate>vTo)throw new Error("Venue "+venue.name+" is not available for "+batchDate+" to "+lastDate+". Update venue availability or the plan dates.");
     const sessionName=isPres?"Morning + Evening":(sessionNo===0?"Morning":"Evening");
     const sessionValue=String(venue.available_sessions||venue.source_data?.sessions||"Both").toLowerCase();
     if(isPres&&sessionValue!=="both")throw new Error("Venue "+venue.name+" must be available for both morning and evening sessions for the two-day Presiding/Sr APO programme.");
     if(!isPres&&sessionValue!=="both"&&sessionValue!==sessionName.toLowerCase())throw new Error("Venue "+venue.name+" is not available for the "+sessionName+" session.");
     const targetSeats=Math.min(effectiveCap,Math.max(0,requiredSeats-bi*effectiveCap));
     const selected=batchSlices[bi]||[];
     let trainer:any=null,trainer2:any=null;
     if(isPres){
      const ranked=trainersForGender.map((t:any,index:number)=>({t,index,load:trainerLoad.get(t.id)||0}));
      ranked.sort((a,b)=>a.load-b.load||((a.index-bi)%Math.max(1,ranked.length))-((b.index-bi)%Math.max(1,ranked.length)));
      trainer=ranked[0]?.t||null;trainer2=ranked[1]?.t||null;
      if(trainer)trainerLoad.set(trainer.id,(trainerLoad.get(trainer.id)||0)+1);
      if(trainer2)trainerLoad.set(trainer2.id,(trainerLoad.get(trainer2.id)||0)+1);
     }else{
      trainer=trainersForGender.find(t=>!apoTrainerUse.has(batchDate+"|"+sessionName+"|"+g+"|"+t.id))||null;
      if(trainer)apoTrainerUse.add(batchDate+"|"+sessionName+"|"+g+"|"+trainer.id);
     }
     batchNumber++;
     const trainerAssigned=isPres?!!(trainer&&trainer2):!!trainer;
     const trainerStatus=isPres?(trainerAssigned?"Assigned":"Trainer Pair Required"):(trainerAssigned?"Assigned":"Trainer Required");
     const batch_data={generation_status:"Draft",required_seats:targetSeats,assigned_seats:selected.length,missing_staff_count:Math.max(0,targetSeats-selected.length),end_date:lastDate,duration_days:duration,session:sessionName,classroom:venue.classroom||venue.source_data?.classroom||venue.address,venue_name:venue.name,master_trainer_id:trainer?.id||null,master_trainer_name:trainer?.name||"",second_master_trainer_id:trainer2?.id||null,second_master_trainer_name:trainer2?.name||"",trainer_assignment_status:trainerStatus,trainer_pair_rule:isPres?"Two same-gender trainers":"One same-gender trainer",include_sunday:includeSunday};
     const room=roomByVenue.get(venue.id);
     batchesToSave.push({district_id:districtId,plan_id:plan.id,batch_number:batchNumber,training_date:batchDate,start_time:isPres?morningStart:(sessionNo===0?morningStart:eveningStart),end_time:isPres?eveningEnd:(sessionNo===0?morningEnd:eveningEnd),gender_group:gender,role_group:roleGroup,venue_id:venue.id,room_id:room?.id||null,capacity:effectiveCap,batch_data});
     selected.forEach(p=>{usedPeople.add(p.staff_id);participantsToSave.push({plan_id:plan.id,batch_number:batchNumber,staff_id:p.staff_id,status:"Assigned",participant_data:{role:p.role,gender,staff_name:p.name,source:p.source,training_group:roleGroup}});});
    }
   }
  }
  if(!batchesToSave.length){setNotice("No training batches are required by the current demand calculation.");return;}
  if(!confirm("Generate "+batchesToSave.length+" batches and "+participantsToSave.length+" participants for the missing training plan only? Existing batches in the other plan will be preserved."))return;
  setBusy(true);setNotice("Saving training batches and participants…");
  let insertedIds:string[]=[];
  try{
   const inserted:any[]=[];
   for(let i=0;i<batchesToSave.length;i+=100){
    const q=await supabase.from("training_batches").insert(batchesToSave.slice(i,i+100)).select("id,plan_id,batch_number");
    if(q.error)throw q.error;
    inserted.push(...(q.data||[]));
    setNotice("Saved "+inserted.length+" / "+batchesToSave.length+" batches…");
   }
   insertedIds=inserted.map(b=>b.id);
   const idByBatch=new Map(inserted.map(b=>[b.plan_id+":"+b.batch_number,b.id]));
   const participantRows=participantsToSave.map(p=>({district_id:districtId,plan_id:p.plan_id,batch_id:idByBatch.get(p.plan_id+":"+p.batch_number),staff_id:p.staff_id,status:p.status,participant_data:p.participant_data})).filter(p=>p.batch_id);
   if(participantRows.length!==participantsToSave.length)throw new Error("Some participants could not be linked to their generated batch.");
   for(let i=0;i<participantRows.length;i+=200){
    const q=await supabase.from("training_participants").insert(participantRows.slice(i,i+200)).select("id");
    if(q.error)throw q.error;
    if((q.data||[]).length!==participantRows.slice(i,i+200).length)throw new Error("Participant insert count did not match the submitted rows.");
    setNotice("Saved "+Math.min(i+200,participantRows.length)+" / "+participantRows.length+" participants…");
   }
   for(const b of inserted){
    const original=batchesToSave.find(x=>x.plan_id===b.plan_id&&x.batch_number===b.batch_number);
    const {error}=await supabase.from("training_batches").update({batch_data:{...original.batch_data,generation_status:"Active"}}).eq("id",b.id).eq("district_id",districtId);
    if(error)throw error;
   }
   await loadDistrictData();
   setNotice("Training batches generated successfully: "+inserted.length+" batches and "+participantRows.length+" participant records. The original four gender-specific groups and role mixing are unchanged.");
  }catch(e){
   if(insertedIds.length){
    const cleanup=await supabase.from("training_batches").delete().eq("district_id",districtId).in("id",insertedIds);
    if(cleanup.error)setNotice("Generation failed: "+(e instanceof Error?e.message:String(e))+". Automatic cleanup also failed: "+cleanup.error.message+". Please use Reset Generated Batches before retrying.");
    else {await loadDistrictData();setNotice("Generation failed and its partial batch/participant records were removed: "+(e instanceof Error?e.message:String(e)));}
   }else setNotice("Training generation stopped: "+(e instanceof Error?e.message:String(e)));
  }finally{setBusy(false);}
 }
 async function importData(file?:File){
  if(!file||!districtId)return;setBusy(true);setIssues([]);setNotice("Reading "+file.name+"…");let dataImportId:string|null=null;
  try{
   const wb=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:true});let parsed:DataRow[]=[],selectedSheet="",headerRow=1,bestScore=-1,bestRank=999;
   const dataAliases:Record<string,string[]>={"District":["District","District Name"],"Tehsil":["Tehsil","Tehsil Name"],"Council Type (NC / VC)":["Council Type (NC / VC)","Council Type","NC/VC Type"],"Council No":["Council No","Council Number","Council #"],"Council Name":["Council Name","Name of Council"],"PS No":["PS No","Polling Station No","PS Number","Polling Station Number"],"No & Name of Polling Station":["No & Name of Polling Station","Polling Station Name","Name of Polling Station"],"PS Type (Male / Female / Combined)":["PS Type (Male / Female / Combined)","Polling Station Type","Station Type"],"Census Block Code":["Census Block Code","Block Code","Census Block"],"Booths Male":["Booths Male","Male Booths"],"Booths Female":["Booths Female","Female Booths"],"Male Voters (block)":["Male Voters (block)","Male Voters","Male Voters Block"],"Female Voters (block)":["Female Voters (block)","Female Voters","Female Voters Block"],"Electoral Area name":["Electoral Area name","Electoral Area"]};
   const headerKey=(v:any)=>String(v??"").toLowerCase().replace(/[^a-z0-9]/g,"");let selected:any=null;
   for(const sheetName of wb.SheetNames){const matrix=XLSX.utils.sheet_to_json<any[]>(wb.Sheets[sheetName],{header:1,defval:"",raw:false});for(let h=0;h<Math.min(matrix.length,40);h++){const rawHeaders=(matrix[h]||[]).map((v:any)=>String(v??"").trim()),keys=rawHeaders.map(headerKey),score=required.filter(c=>(dataAliases[c]||[c]).some(a=>keys.includes(headerKey(a)))).length,rank=headerKey(sheetName)==="data"?0:999;if(score>bestScore||(score===bestScore&&rank<bestRank)){bestScore=score;bestRank=rank;selected={sheetName,matrix,headerIndex:h,rawHeaders};}}}
   if(!selected||bestScore<Math.min(4,required.length))throw new Error("No reliable DATA heading row was found. Download the DATA template and keep the district, Tehsil, council, station and block columns.");
   selectedSheet=selected.sheetName;headerRow=selected.headerIndex+1;const normalized=selected.rawHeaders.map(headerKey),mapping:Record<string,number>={};for(const canonical of Object.keys(dataAliases)){const accepted=[canonical,...dataAliases[canonical]].map(headerKey);mapping[canonical]=normalized.findIndex((k:string)=>accepted.includes(k));}
   const ambiguous=Object.keys(dataAliases).filter(c=>{const exact=normalized.filter((k:string)=>k===headerKey(c)).length,matches=normalized.filter((k:string)=>[c,...dataAliases[c]].map(headerKey).includes(k)).length;return exact===0&&matches>1;});if(ambiguous.length)throw new Error("Ambiguous DATA columns: "+ambiguous.join(", ")+". Keep one unambiguous column for each field.");const missing=required.filter(x=>mapping[x]===undefined||mapping[x]<0);if(missing.length)throw new Error("The selected worksheet "+selectedSheet+" is missing required headings: "+missing.join(", "));
   parsed=selected.matrix.slice(selected.headerIndex+1).map((r:any[],dataIndex:number)=>({r,dataIndex})).filter(({r}:any)=>r.some((v:any)=>String(v??"").trim()!=="")).map(({r,dataIndex}:any)=>{const rawRow:any={};selected.rawHeaders.forEach((h:string,j:number)=>{if(h)rawRow[h]=r[j]??"";});const canonical:any={};for(const key of Object.keys(dataAliases)){const idx=mapping[key];if(idx>=0)canonical[key]=r[idx]??"";}return {...rawRow,...canonical,__excel_row:selected.headerIndex+dataIndex+2} as DataRow;});
   if(!parsed.length)throw new Error("No DATA rows found in worksheet "+selectedSheet+".");
   const sourceDistricts=[...new Set(parsed.map((r:any)=>String(r.District||"").trim()).filter(Boolean))];if(sourceDistricts.length>1)throw new Error("This DATA workbook contains multiple districts ("+sourceDistricts.join(", ")+"). Upload one district at a time.");if(sourceDistricts.length===1&&norm(sourceDistricts[0])!==norm(activeDistrict?.name))throw new Error("The workbook belongs to "+sourceDistricts[0]+", but the selected district is "+(activeDistrict?.name||"unknown")+". Select the matching district before importing.");
   dataImportId=await beginImportAudit("DATA",file.name,parsed.length);
   const errors:string[]=[],valid:DataRow[]=[],seenAllocations=new Set<string>(),stationMeta=new Map<string,string>(),blockSegments=new Map<string,Map<string,string>>(),existingBlockSegments=new Map<string,Set<string>>();
   const normValue=(v:any)=>String(v??"").trim().toLowerCase();
   const blockCodeById=new Map(blockRecords.map((x:any)=>[x.id,normValue(x.block_code||x.source_data?.["Census Block Code"])]));
   allocationRecords.forEach((a:any)=>{const code=blockCodeById.get(a.block_id),block=blockRecords.find((x:any)=>x.id===a.block_id),tehsil=normValue(block?.source_data?.Tehsil);if(code){const key=tehsil+"|"+code;if(!existingBlockSegments.has(key))existingBlockSegments.set(key,new Set());existingBlockSegments.get(key)!.add(String(a.gender_group||"Combined"));}});
   parsed.forEach((r:any,i:number)=>{
    const rowNo=Number(r.__excel_row)||headerRow+i+1,issuesForRow:string[]=[];
    const districtName=String(r.District||"").trim(),tehsil=String(r.Tehsil||"").trim(),cType=String(r["Council Type (NC / VC)"]||"").trim().toUpperCase(),cNo=String(r["Council No"]||"").trim(),cName=String(r["Council Name"]||"").trim(),psNo=String(r["PS No"]||"").trim(),psName=String(r["No & Name of Polling Station"]||"").trim(),psTypeRaw=String(r["PS Type (Male / Female / Combined)"]||"").trim(),psType=psTypeRaw.toLowerCase()==="male"?"Male":psTypeRaw.toLowerCase()==="female"?"Female":psTypeRaw.toLowerCase()==="combined"?"Combined":psTypeRaw;
    const block=String(r["Census Block Code"]||"").trim();
    if(!districtName)issuesForRow.push("District is blank");if(districtName&&normValue(districtName)!==normValue(activeDistrict?.name))issuesForRow.push("District value does not match the selected district "+(activeDistrict?.name||""));if(!tehsil)issuesForRow.push("Tehsil is blank");if(!["NC","VC"].includes(cType))issuesForRow.push("Council Type must be NC or VC");if(!cNo)issuesForRow.push("Council No is blank");if(!cName)issuesForRow.push("Council Name is blank");if(!psNo)issuesForRow.push("PS No is blank");if(!psName)issuesForRow.push("Polling Station Name is blank");if(!["Male","Female","Combined"].includes(psType))issuesForRow.push("Station Type must be Male, Female or Combined");if(!block)issuesForRow.push("Census Block Code is blank");
    for(const key of ["Booths Male","Booths Female","Male Voters (block)","Female Voters (block)"]){const raw=String(r[key]??"").replace(/,/g,"").trim();if(raw==="")issuesForRow.push(key+" is blank; enter 0 when not applicable.");else if(!/^\d+$/.test(raw)||Number(raw)<0)issuesForRow.push(key+" must be a non-negative whole number");}
    const stationKey=[normValue(tehsil),cType,normValue(cNo),normValue(psNo)].join("|"),stationDesc=[psName,psType].join("|");
    if(stationKey&&stationMeta.has(stationKey)&&stationMeta.get(stationKey)!==stationDesc)issuesForRow.push("The same station number has conflicting name/type values in this workbook");
    else if(stationKey)stationMeta.set(stationKey,stationDesc);
    const allocationKey=stationKey+"|"+normValue(block),blockKey=normValue(tehsil)+"|"+normValue(block),previousSegments=blockSegments.get(blockKey)||new Map<string,string>();
    const existingSegments=existingBlockSegments.get(blockKey)||new Set<string>();const existingSegmentValues=new Set([...existingSegments].map((x:string)=>String(x).trim().toLowerCase()));if((psType==="Combined"&&existingSegmentValues.size>0)||existingSegmentValues.has("combined")||(psType!=="Combined"&&existingSegmentValues.has(psType.toLowerCase())))issuesForRow.push("This census block already has an allocation for the same or an incompatible station type in the database. Only one Male and one Female allocation may share a block; Combined cannot coexist with either, and a gender segment cannot be duplicated.");
    if((psType==="Combined"&&previousSegments.size>0)||(previousSegments.has("Combined")&&psType!=="Combined")||(previousSegments.has(psType)&&previousSegments.get(psType)!==stationKey))issuesForRow.push("This census block conflicts with another allocation: allow one Male and one Female segment, but Combined cannot coexist with either and the same gender cannot be assigned to two stations.");
    if(!issuesForRow.length&&blockKey){if(!blockSegments.has(blockKey))blockSegments.set(blockKey,new Map<string,string>());blockSegments.get(blockKey)!.set(psType,stationKey);}
    if(allocationKey&&seenAllocations.has(allocationKey))issuesForRow.push("Duplicate block-to-station row in this workbook");
    if(allocationKey)seenAllocations.add(allocationKey);
    if(issuesForRow.length)errors.push("Excel row "+rowNo+": "+issuesForRow.join("; "));
    else valid.push(r);
   });
   setIssues(errors.slice(0,1000));
   if(!valid.length){setRows([]);const issueCount=await persistImportIssues(dataImportId,"DATA",errors,parsed);await finishImportAudit(dataImportId,"Needs correction",{rows_received:parsed.length,rows_inserted:0,issues:issueCount});await loadDistrictData();setNotice("DATA import review saved: "+parsed.length+" source rows and "+issueCount+" validation issue(s) recorded. No master records were changed.");return;}
   let sent=0;for(let i=0;i<valid.length;i+=chunkSize){const part=valid.slice(i,i+chunkSize);setNotice("Uploading valid DATA rows "+(i+1)+"–"+Math.min(i+part.length,valid.length)+" of "+valid.length+"…");sent+=await uploadBatchWithSplit(part,i,dataImportId);}
   const numbering=await supabase.rpc("refresh_polling_station_numbers",{p_district_id:districtId});if(numbering.error)throw new Error("DATA rows imported, but polling-station numbering refresh failed: "+numbering.error.message);
   const issueCount=await persistImportIssues(dataImportId,"DATA",errors,parsed);await finishImportAudit(dataImportId,errors.length||issueCount?"Imported with issues":"Imported",{rows_received:parsed.length,valid_rows:valid.length,rows_processed:sent,issues:issueCount+errors.length});
   setRows(valid);await loadDistrictData();setNotice("DATA import completed: "+sent+" valid rows saved; "+(errors.length+issueCount)+" rows/issues recorded for correction. Original columns are retained in source_data. Existing omitted records were not deleted.");setSection("Overview");
  }catch(e){if(dataImportId){try{await finishImportAudit(dataImportId,"Failed",{error:e instanceof Error?e.message:String(e)});}catch{}}setNotice("Import stopped: "+(e instanceof Error?e.message:String(e))+". Rows already committed in earlier batches remain saved; refresh before retrying.");}
  finally{setBusy(false);if(input.current)input.current.value="";}
 }

 async function importLegacyBackup(file?:File){
  if(!file||!districtId)return;
  setBusy(true);setIssues([]);setNotice("Reading original Kohat HTML backup…");
  try{
   const html=await file.text();
   const marker="const DEFAULT_DATA = ";const markerAt=html.indexOf(marker);const scriptEnd=markerAt>=0?html.indexOf(";</script>",markerAt):-1;
   if(markerAt<0||scriptEnd<0)throw new Error("This file does not contain the original DEFAULT_DATA backup. Select the saved Kohat HTML version, not the deployed website.");
   const payload=JSON.parse(html.slice(markerAt+marker.length,scriptEnd));
   const dataRows=payload?.data?.rows||[],staffRows=payload?.staff?.rows||[],trainerRows=payload?.master_trainers||[],venueRows=payload?.training_venues||[];
   const districtName=String(dataRows[0]?.District||payload?.settings?.["District (auto from DATA)"]||"").trim();
   if(districtName.toLowerCase()!==(activeDistrict?.name||"").toLowerCase())throw new Error("Backup district is "+(districtName||"unspecified")+", but the selected workspace is "+(activeDistrict?.name||"unspecified")+". Select Kohat before importing.");
   if(!dataRows.length||!staffRows.length)throw new Error("Backup is incomplete: DATA and Staff sheets must both contain records.");
   if(!confirm("Import operational records from "+file.name+" into "+activeDistrict?.name+"?\n\nDATA source rows detected: "+dataRows.length.toLocaleString()+" (existing DATA will not be overwritten)\nStaff: "+staffRows.length.toLocaleString()+"\nMaster trainers: "+trainerRows.length+"\nVenue/classroom records: "+venueRows.length+"\n\nExisting records are preserved; matching CNICs and existing settings are skipped."))return;
   const {data:tehsilRows,error:tehsilError}=await supabase.from("election_tehsils").select("id,name").eq("district_id",districtId);
   if(tehsilError)throw tehsilError;
   const tehsilIds=new Map((tehsilRows||[]).map(x=>[String(x.name).trim().toLowerCase(),x.id]));
   const chunkInsert=async(table:string,records:any[],label:string)=>{
    let added=0;
    for(let i=0;i<records.length;i+=100){
     const part=records.slice(i,i+100);
     const {error}=await (supabase as any).from(table).insert(part);
     if(error)throw new Error(label+" rows "+(i+1)+"–"+(i+part.length)+" failed: "+error.message);
     added+=part.length;setNotice("Imported "+label+": "+added.toLocaleString()+" / "+records.length.toLocaleString()+"…");
    }
    return added;
   };
   const {data:existingStaff,error:existingStaffError}=await supabase.from("election_staff").select("cnic,source_staff_id").eq("district_id",districtId).limit(10000);
   if(existingStaffError)throw existingStaffError;
   const staffKeys=new Set((existingStaff||[]).map(x=>String(x.cnic||"").trim()).filter(Boolean));
   const incomingKeys=new Set<string>();
   const staffToInsert=staffRows.filter((r:any)=>{
    const cnic=String(r["CNIC #"]??r.CNIC??"").trim();
    const key=cnic||("source:"+String(r["S.No"]??""));
    if(incomingKeys.has(key)|| (cnic&&staffKeys.has(cnic)))return false;
    incomingKeys.add(key);return true;
   }).map((r:any)=>({
    district_id:districtId,tehsil_id:tehsilIds.get(String(r.Tehsil??"").trim().toLowerCase())||null,
    source_staff_id:String(r["S.No"]??"").trim()||null,name:String(r["Name of Officer/Official"]??"").trim()||null,
    gender:String(r.Gender??"").trim()||null,cnic:String(r["CNIC #"]??"").trim()||null,mobile:String(r["Mobile #"]??"").trim()||null,
    department:String(r.Department??"").trim()||null,designation:String(r.Designation??"").trim()||null,
    bps_text:String(r.BPS??"").trim()||null,availability:String(r["Availability (Y/N)"]??"").trim()||null,source_data:r
   }));
   const staffAdded=await chunkInsert("election_staff",staffToInsert,"staff");
   const {data:existingTrainers,error:trainerErr}=await supabase.from("master_trainers").select("cnic").eq("district_id",districtId).limit(1000);
   if(trainerErr)throw trainerErr;
   const trainerKeys=new Set((existingTrainers||[]).map(x=>String(x.cnic||"").trim()).filter(Boolean));
   const trainerToInsert=trainerRows.filter((r:any)=>!r.cnic||!trainerKeys.has(String(r.cnic).trim())).map((r:any)=>({district_id:districtId,name:String(r.name??"").trim()||null,gender:String(r.gender??"").trim()||null,cnic:String(r.cnic??"").trim()||null,mobile:String(r.mobile??"").trim()||null,source_data:r}));
   const trainersAdded=await chunkInsert("master_trainers",trainerToInsert,"master trainers");
   const {data:existingVenues,error:venueErr}=await supabase.from("training_venues").select("name,address,source_data").eq("district_id",districtId).limit(1000);
   if(venueErr)throw venueErr;
   const venueKey=(r:any)=>[String(r.gender??"").trim().toLowerCase(),String(r.venue_name??r.name??"").trim().toLowerCase(),String(r.classroom??"").trim().toLowerCase()].join("|");
   const venueKeys=new Set((existingVenues||[]).map((r:any)=>venueKey(r.source_data||{})));
   const venueToInsert=venueRows.filter((r:any)=>!venueKeys.has(venueKey(r))).map((r:any)=>({district_id:districtId,name:String(r.venue_name??r.name??"Unspecified").trim(),address:[r.venue_name,r.classroom,r.gender].filter(Boolean).join(" · "),capacity:Number.isFinite(Number(r.capacity))?Number(r.capacity):null,source_data:r}));
   const venuesAdded=await chunkInsert("training_venues",venueToInsert,"training venues");
   const {data:existingSettings,error:settingsErr}=await supabase.from("district_settings").select("setting_key").eq("district_id",districtId).limit(1000);
   if(settingsErr)throw settingsErr;
   const settingKeys=new Set((existingSettings||[]).map(x=>x.setting_key));
   const settingRows=Object.entries(payload.settings||{}).filter(([k])=>!settingKeys.has(k)).map(([setting_key,setting_value])=>({district_id:districtId,setting_key,setting_value}));
   const trainingSettingRows=Object.entries(payload.training_settings||{}).filter(([k])=>!settingKeys.has("training:"+k)).map(([k,v])=>({district_id:districtId,setting_key:"training:"+k,setting_value:v}));
   const settingsAdded=await chunkInsert("district_settings",[...settingRows,...trainingSettingRows],"district settings");
   const ruleRows=(payload.rules||[]).slice(1).map((r:any[])=>Object.fromEntries((payload.rules[0]||[]).map((h:string,i:number)=>[h,r[i]])));
   const {data:existingRules,error:rulesErr}=await supabase.from("demand_rules").select("rule_data").eq("district_id",districtId).limit(1000);
   if(rulesErr)throw rulesErr;
   const ruleKeys=new Set((existingRules||[]).map((r:any)=>String(r.rule_data?.["Rule Key"]??"")));
   const rulesToInsert=ruleRows.filter((r:any)=>!ruleKeys.has(String(r["Rule Key"]??""))).map((r:any)=>({district_id:districtId,role:String(r["Duty Role"]??""),station_type:String(r["Station Type"]??"")||null,gender:String(r["Required Gender"]??"")||null,basis:String(r.Basis??"")||null,per_unit:Number(r["Posts per Unit"])||0,adjustment:r["Adjustment per Station"]===""||r["Adjustment per Station"]==null?null:Number(r["Adjustment per Station"]),is_active:true,rule_data:r}));
   const rulesAdded=await chunkInsert("demand_rules",rulesToInsert,"demand rules");
   const {data:existingPlans,error:plansErr}=await supabase.from("training_plans").select("plan_type").eq("district_id",districtId).limit(100);
   if(plansErr)throw plansErr;
   const planTypes=new Set((existingPlans||[]).map(x=>x.plan_type));
   const ts=payload.training_settings||{};
   const planSpecs=[
    {plan_type:"presiding_srapo",name:"Presiding Officers / Senior APOs",start_date:ts.pres_start_date||null,end_date:ts.pres_end_date||null,duration_days:Number(ts.pres_duration_days)||null,batch_capacity:Number(ts.pres_batch_size)||null,plan_data:{...ts,category:"Presiding Officers / Senior APOs"}},
    {plan_type:"apo_po",name:"APO / PO Combined Training",start_date:ts.apo_start_date||null,end_date:ts.apo_end_date||null,duration_days:Number(ts.apo_duration_days)||null,batch_capacity:Number(ts.apo_batch_size)||null,plan_data:{...ts,category:"APO + PO combined"}}
   ].filter(p=>!planTypes.has(p.plan_type)).map(p=>({...p,district_id:districtId}));
   const plansAdded=await chunkInsert("training_plans",planSpecs,"training plans");
   await loadDistrictData();
   setSection("Overview");
   setNotice("Kohat operational backup imported safely. Added "+staffAdded.toLocaleString()+" staff, "+trainersAdded+" trainers, "+venuesAdded+" venue/classroom records, "+rulesAdded+" demand rules, "+settingsAdded+" settings and "+plansAdded+" training plans. Existing DATA and existing records were preserved; re-upload skips matching CNICs and settings.");
  }catch(e){setNotice("Operational import stopped: "+(e instanceof Error?e.message:String(e))+". Successfully committed earlier batches are retained; run the same import again to resume safely.");}
  finally{setBusy(false);if(legacyInput.current)legacyInput.current.value="";}
 }

 const dashboard=useMemo(()=>{
  const sum=(items:any[],key:string):number=>items.reduce((n:number,x:any)=>n+Number(x[key]||0),0);
  const councils=new Set(stations.map(s=>[String(s.source_data?.Tehsil??"").trim(),String(s.source_data?.["Council Type (NC / VC)"]??"").trim(),String(s.source_data?.["Council No"]??"").trim(),String(s.source_data?.["Council Name"]??"").trim()].join("|")));
  const ncCouncils=new Set(stations.filter(s=>String(s.source_data?.["Council Type (NC / VC)"]??"").trim().toUpperCase()==="NC").map(s=>[String(s.source_data?.Tehsil??"").trim(),String(s.source_data?.["Council No"]??"").trim()].join("|"))).size;
  const vcCouncils=new Set(stations.filter(s=>String(s.source_data?.["Council Type (NC / VC)"]??"").trim().toUpperCase()==="VC").map(s=>[String(s.source_data?.Tehsil??"").trim(),String(s.source_data?.["Council No"]??"").trim()].join("|"))).size;
  const tehsilMap=new Map<string,{name:string;stations:number;blocks:number;maleVoters:number;femaleVoters:number;maleBooths:number;femaleBooths:number;councils:Set<string>;demand:number;presMale:number;presFemale:number;srapoMale:number;srapoFemale:number;apoMale:number;apoFemale:number;poMale:number;poFemale:number}>();
  for(const s of stations){
   const name=String(s.source_data?.Tehsil??"").trim()||"Unspecified";
   if(!tehsilMap.has(name))tehsilMap.set(name,{name,stations:0,blocks:0,maleVoters:0,femaleVoters:0,maleBooths:0,femaleBooths:0,councils:new Set(),demand:0,presMale:0,presFemale:0,srapoMale:0,srapoFemale:0,apoMale:0,apoFemale:0,poMale:0,poFemale:0});
   const t=tehsilMap.get(name)!;t.stations++;t.maleVoters+=Number(s.male_voters||0);t.femaleVoters+=Number(s.female_voters||0);t.maleBooths+=Number(s.male_booths||0);t.femaleBooths+=Number(s.female_booths||0);
   t.councils.add([String(s.source_data?.["Council Type (NC / VC)"]??""),String(s.source_data?.["Council No"]??""),String(s.source_data?.["Council Name"]??"")].join("|"));
  }
  for(const r of rows){const name=String(r.Tehsil??"").trim()||"Unspecified";const t=tehsilMap.get(name);if(t)t.blocks++;}
  for(const d of calculated){const t=tehsilMap.get(d.tehsil||"Unspecified");if(!t)continue;for(const k of ["presMale","presFemale","srapoMale","srapoFemale","apoMale","apoFemale","poMale","poFemale"] as const)t[k]+=Number(d[k]||0);t.demand+=Number(d.totalDemand||0);}
  const tehsils=[...tehsilMap.values()].sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true,sensitivity:"base"}));
  const maleVoters=sum(stations,"male_voters"),femaleVoters=sum(stations,"female_voters"),maleBooths=sum(stations,"male_booths"),femaleBooths=sum(stations,"female_booths");
  const dataIssues=rows.filter(r=>!String(r.Tehsil??"").trim()||!String(r["Council Name"]??"").trim()||!String(r["Census Block Code"]??"").trim()).length;
  const maleStations=stations.filter(s=>s.station_type==="Male").length,femaleStations=stations.filter(s=>s.station_type==="Female").length,combinedStations=stations.filter(s=>s.station_type==="Combined").length;
  const demandKeys=["presMale","presFemale","srapoMale","srapoFemale","apoMale","apoFemale","poMale","poFemale"] as const;
  const demandTotal=calculated.reduce((n,s)=>n+Number(s.totalDemand||0),0);
  const roleTotals=[{label:"Presiding Officer",male:sum(calculated,"presMale"),female:sum(calculated,"presFemale")},{label:"Senior APO",male:sum(calculated,"srapoMale"),female:sum(calculated,"srapoFemale")},{label:"APO",male:sum(calculated,"apoMale"),female:sum(calculated,"apoFemale")},{label:"Polling Officer",male:sum(calculated,"poMale"),female:sum(calculated,"poFemale")}];
  return {tehsils,councils:councils.size,ncCouncils,vcCouncils,maleVoters,femaleVoters,totalVoters:maleVoters+femaleVoters,maleBooths,femaleBooths,totalBooths:maleBooths+femaleBooths,demandTotal,roleTotals,dataIssues,maleStations,femaleStations,combinedStations};
 },[stations,rows,calculated]);

 const councilSummary=useMemo(()=>{
  const map=new Map<string,{type:string;number:string;name:string;tehsil:string;stations:number;blocks:number;maleVoters:number;femaleVoters:number;maleBooths:number;femaleBooths:number}>();
  const keyOf=(d:DataRow)=>[String(d.Tehsil??"").trim(),String(d["Council Type (NC / VC)"]??"").trim().toUpperCase(),String(d["Council No"]??"").trim()].join("|");
  for(const s of stations){
   const d=s.source_data||{},key=keyOf(d);
   if(!map.has(key))map.set(key,{type:String(d["Council Type (NC / VC)"]??"Unspecified"),number:String(d["NC/VC No"]??d["Council No"]??"—"),name:String(d["Council Name"]??"Name not supplied"),tehsil:String(d.Tehsil??"Unspecified"),stations:0,blocks:0,maleVoters:0,femaleVoters:0,maleBooths:0,femaleBooths:0});
   const c=map.get(key)!;c.stations++;c.maleVoters+=Number(s.male_voters||0);c.femaleVoters+=Number(s.female_voters||0);c.maleBooths+=Number(s.male_booths||0);c.femaleBooths+=Number(s.female_booths||0);
  }
  for(const r of rows){const key=keyOf(r),c=map.get(key);if(c)c.blocks++;}
  return [...map.values()].sort((a,b)=>a.tehsil.localeCompare(b.tehsil,undefined,{numeric:true})||a.type.localeCompare(b.type)||a.number.localeCompare(b.number,undefined,{numeric:true}));
 },[stations,rows]);
 const ballotSummary=useMemo(()=>{
  const stationRows=stations.map((s:any,index:number)=>{
   const d=s.source_data||{};
   const maleVoters=Number(s.male_voters||0),femaleVoters=Number(s.female_voters||0);
   const totalVoters=maleVoters+femaleVoters;
   const ballotPapers=totalVoters>0?Math.ceil(totalVoters/100)*100:0;
   const ballotBooks=ballotPapers/100;
   const booths=Number(s.male_booths||0)+Number(s.female_booths||0);
   return {id:s.id||String(index),tehsil:String(d.Tehsil||"Unspecified").trim()||"Unspecified",type:String(d["Council Type (NC / VC)"]||"Unspecified").trim().toUpperCase()||"Unspecified",number:String(d["Council No"]??d["NC/VC No"]??"—").trim()||"—",name:String(d["Council Name"]||"Name not supplied").trim()||"Name not supplied",psNo:String(d["PS No"]??s.ps_number??"—"),station:String(s.name||d["No & Name of Polling Station"]||"Unnamed station"),maleVoters,femaleVoters,totalVoters,maleBooths:Number(s.male_booths||0),femaleBooths:Number(s.female_booths||0),booths,ballotPapers,ballotBooks,categoryPapers:ballotPapers*5,categoryBooks:ballotBooks*5,inkVials:Math.ceil(booths*1.5),plasticSeals:Math.ceil(booths*5),stampPads:Math.ceil(booths*2.5)};
  });
  const group=(keyOf:(x:any)=>string,make:(x:any)=>any)=>{
   const map=new Map<string,any>();
   for(const s of stationRows){const key=keyOf(s);if(!map.has(key))map.set(key,make(s));const x=map.get(key);x.stations++;x.maleVoters+=s.maleVoters;x.femaleVoters+=s.femaleVoters;x.totalVoters+=s.totalVoters;x.maleBooths+=s.maleBooths;x.femaleBooths+=s.femaleBooths;x.booths+=s.booths;x.ballotPapers+=s.ballotPapers;x.ballotBooks+=s.ballotBooks;x.categoryPapers+=s.categoryPapers;x.categoryBooks+=s.categoryBooks;x.inkVials+=s.inkVials;x.plasticSeals+=s.plasticSeals;x.stampPads+=s.stampPads;}
   return [...map.values()];
  };
  const tehsils=group(s=>s.tehsil,s=>({tehsil:s.tehsil,stations:0,councils:new Set<string>(),maleVoters:0,femaleVoters:0,totalVoters:0,maleBooths:0,femaleBooths:0,booths:0,ballotPapers:0,ballotBooks:0,categoryPapers:0,categoryBooks:0,inkVials:0,plasticSeals:0,stampPads:0}));
  for(const t of tehsils)t.councils=new Set(stationRows.filter(s=>s.tehsil===t.tehsil).map(s=>s.type+"|"+s.number));
  const councils=group(s=>[s.tehsil,s.type,s.number,s.name].join("|"),s=>({tehsil:s.tehsil,type:s.type,number:s.number,name:s.name,stations:0,maleVoters:0,femaleVoters:0,totalVoters:0,maleBooths:0,femaleBooths:0,booths:0,ballotPapers:0,ballotBooks:0,categoryPapers:0,categoryBooks:0,inkVials:0,plasticSeals:0,stampPads:0}));
  tehsils.sort((a,b)=>a.tehsil.localeCompare(b.tehsil,undefined,{numeric:true}));
  councils.sort((a,b)=>a.tehsil.localeCompare(b.tehsil,undefined,{numeric:true})||a.type.localeCompare(b.type)||a.number.localeCompare(b.number,undefined,{numeric:true}));
  const total=stationRows.reduce((a,s)=>{for(const k of ["stations","maleVoters","femaleVoters","totalVoters","maleBooths","femaleBooths","booths","ballotPapers","ballotBooks","categoryPapers","categoryBooks","inkVials","plasticSeals","stampPads"] as const)a[k]+=(k==="stations"?1:Number((s as any)[k]||0));return a;},{stations:0,maleVoters:0,femaleVoters:0,totalVoters:0,maleBooths:0,femaleBooths:0,booths:0,ballotPapers:0,ballotBooks:0,categoryPapers:0,categoryBooks:0,inkVials:0,plasticSeals:0,stampPads:0});
  const vc=councils.filter(x=>x.type==="VC"),nc=councils.filter(x=>x.type==="NC");
  return {stationRows,tehsils,councils,total,vcBallotPapers:vc.reduce((n,x)=>n+x.ballotPapers,0),ncBallotPapers:nc.reduce((n,x)=>n+x.ballotPapers,0),vcBooks:vc.reduce((n,x)=>n+x.ballotBooks,0),ncBooks:nc.reduce((n,x)=>n+x.ballotBooks,0),vcCount:vc.length,ncCount:nc.length};
 },[stations]);
 const reserveSummary=useMemo(()=>{
  const sum=(key:string)=>calculated.reduce((n,s)=>n+Number((s as any)[key]||0),0);
  const roles=[{role:"Presiding Officer",male:"presMale",female:"presFemale"},{role:"Senior APO",male:"srapoMale",female:"srapoFemale"},{role:"APO",male:"apoMale",female:"apoFemale"},{role:"PO",male:"poMale",female:"poFemale"}];
  const reservePercentRaw=Number(trainingDraft.reserve_percent??5);
  const reservePercent=Number.isFinite(reservePercentRaw)&&reservePercentRaw>=0&&reservePercentRaw<=100?reservePercentRaw:5;
  const categories=roles.flatMap(r=>[{role:r.role,gender:"Male",duty:sum(r.male)},{role:r.role,gender:"Female",duty:sum(r.female)}]).map(x=>({...x,label:x.role+" — "+x.gender,reserve:Math.ceil(x.duty*reservePercent/100),training:x.duty+Math.ceil(x.duty*reservePercent/100)}));
  return {categories,reservePercent,totalDuty:categories.reduce((n,x)=>n+x.duty,0),totalReserve:categories.reduce((n,x)=>n+x.reserve,0),totalTraining:categories.reduce((n,x)=>n+x.training,0)};
 },[calculated,trainingDraft]);
 const trainingProjection=useMemo(()=>{
  const value=(...keys:string[])=>{for(const k of keys){const n=Number(trainingDraft[k]);if(Number.isFinite(n)&&n>0)return n;}return 0;};
  const presSize=value("pres_batch_size","presiding_batch_size")||25;
  const apoSize=value("apo_batch_size","apo_po_batch_size")||40;
  const poSize=value("po_batch_size")||apoSize;
  const combinedApoPoSize=Math.min(apoSize,poSize);
  const role=(roleName:string,gender:"Male"|"Female")=>reserveSummary.categories.find(x=>x.role===roleName&&x.gender===gender)?.training||0;
  const roomCapacity=(gender:"Male"|"Female",configured:number)=>{const caps=venueRecords.filter(v=>String(v.gender_group||v.source_data?.gender||v.source_data?.Gender||"").toLowerCase()===gender.toLowerCase()&&["yes","y","available","true","1"].includes(String(v.availability??v.source_data?.availability??v.source_data?.["Availability (Yes/No)"]??"yes").toLowerCase())&&Number(v.capacity)>0&&String(v.classroom||v.source_data?.classroom||v.source_data?.["Classroom Name/No."]||"").trim()).map(v=>Number(v.capacity));return caps.length?Math.min(configured,...caps):configured;};
  const groups=[
   {group:"Presiding / Senior APO",gender:"Male" as const,seats:role("Presiding Officer","Male")+role("Senior APO","Male"),size:roomCapacity("Male",presSize)},
   {group:"Presiding / Senior APO",gender:"Female" as const,seats:role("Presiding Officer","Female")+role("Senior APO","Female"),size:roomCapacity("Female",presSize)},
   {group:"APO + PO combined",gender:"Male" as const,seats:role("APO","Male")+role("PO","Male"),size:roomCapacity("Male",combinedApoPoSize)},
   {group:"APO + PO combined",gender:"Female" as const,seats:role("APO","Female")+role("PO","Female"),size:roomCapacity("Female",combinedApoPoSize)}
  ].map(x=>({...x,batches:Math.ceil(x.seats/x.size)}));
  return {groups,presBatchSize:presSize,apoBatchSize:combinedApoPoSize,poBatchSize:poSize,totalSeats:groups.reduce((n,x)=>n+x.seats,0),totalBatches:groups.reduce((n,x)=>n+x.batches,0),parallelDays:Math.max(groups[0].batches,groups[1].batches)+Math.max(groups[2].batches,groups[3].batches)};
 },[trainingDraft,reserveSummary,venueRecords]);
 const seniorTrainingSeatsRequired=useMemo(()=>trainingProjection.groups.filter((g:any)=>g.group==="Presiding / Senior APO").reduce((n:number,g:any)=>n+Number(g.seats||0),0),[trainingProjection]);
 const seniorTrainingSeatsAssigned=useMemo(()=>{const ids=new Set(batchRecords.filter((b:any)=>String(b.role_group||"").toLowerCase().includes("presiding")).map((b:any)=>b.id));return participantRecords.filter((p:any)=>ids.has(p.batch_id)&&!["historical","superseded"].includes(String(p.status||"").toLowerCase())).length;},[batchRecords,participantRecords]);
 const staffSupply=useMemo(()=>{
  const read=(r:any,...keys:string[])=>{for(const k of keys){const v=r?.[k]??r?.source_data?.[k];if(v!==undefined&&v!==null&&String(v).trim()!=="")return String(v).trim();}return "";};
  const rows=["Male","Female"].flatMap(g=>["BPS 16+","BPS 7–15","Other / unclassified"].map(group=>{
   const matches=staffRecords.filter(r=>read(r,"gender","Gender").toLowerCase()===g.toLowerCase()&&(()=>{const raw=read(r,"bps_text","BPS");const n=Number(raw);return group==="BPS 16+"?Number.isFinite(n)&&n>=16:group==="BPS 7–15"?Number.isFinite(n)&&n>=7&&n<=15:!Number.isFinite(n)||n<7||n>15;})());
   return {gender:g,group,count:matches.length};
  }));
  return rows;
 },[staffRecords]);

 const masterReconciliation=useMemo(()=>{
  const read=(r:any,...keys:string[])=>{for(const k of keys){const v=r?.[k]??r?.source_data?.[k];if(v!==undefined&&v!==null&&String(v).trim()!=="")return String(v).trim();}return "";};
  const cnicCounts=new Map<string,number>();
  for(const r of staffRecords){const c=read(r,"cnic","CNIC #").replace(/[^0-9]/g,"");if(c)cnicCounts.set(c,(cnicCounts.get(c)||0)+1);}
  const duplicateCnic=new Set([...cnicCounts].filter(([,n])=>n>1).map(([c])=>c));
  const eligible=staffRecords.filter(r=>{
   const c=read(r,"cnic","CNIC #").replace(/[^0-9]/g,""),g=read(r,"gender","Gender").toLowerCase(),bps=Number(read(r,"bps_text","BPS"));
   const available=!["no","n","false","0","unavailable"].includes(read(r,"availability","Availability (Y/N)").toLowerCase());
   return c.length===13&&!duplicateCnic.has(c)&&(g==="male"||g==="female")&&Number.isFinite(bps)&&bps>=7&&available;
  });
  const eligibleByGender={Male:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="male").length,Female:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="female").length};
  const bpsPools={maleSenior:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="male"&&Number(read(r,"bps_text","BPS"))>=16).length,femaleSenior:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="female"&&Number(read(r,"bps_text","BPS"))>=16).length,maleJunior:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="male"&&Number(read(r,"bps_text","BPS"))>=7&&Number(read(r,"bps_text","BPS"))<=15).length,femaleJunior:eligible.filter(r=>read(r,"gender","Gender").toLowerCase()==="female"&&Number(read(r,"bps_text","BPS"))>=7&&Number(read(r,"bps_text","BPS"))<=15).length};
  const active=assignmentRecords.filter(a=>String(a.assignment_status||"Active").toLowerCase()==="active");
  const uniqueAppointed=new Set(active.map(a=>a.staff_id).filter(Boolean)).size;
  const dutyRequired=reserveSummary.totalDuty,reserveRequired=reserveSummary.totalReserve,totalRequired=dutyRequired+reserveRequired;
  const dutyByGender={Male:reserveSummary.categories.filter(x=>x.gender==="Male").reduce((n,x)=>n+x.duty,0),Female:reserveSummary.categories.filter(x=>x.gender==="Female").reduce((n,x)=>n+x.duty,0)};
  const remaining={Male:Math.max(0,eligibleByGender.Male-dutyByGender.Male),Female:Math.max(0,eligibleByGender.Female-dutyByGender.Female)};
  const categoryRows=reserveSummary.categories.map(x=>{
   const dutyShortfall=Math.max(0,x.duty-eligibleByGender[x.gender as "Male"|"Female"]);
   const reserveAvailable=Math.min(remaining[x.gender as "Male"|"Female"],x.reserve);
   remaining[x.gender as "Male"|"Female"]-=reserveAvailable;
   return {...x,dutyShortfall,reserveAvailable,reserveShortfall:x.reserve-reserveAvailable};
  });
  const roleOrder=["Presiding Officer","Senior APO","APO","PO"];
  const dutyCapacity={Male:eligibleByGender.Male,Female:eligibleByGender.Female};
  const dutyCapacityRows=roleOrder.flatMap(role=>["Male","Female"].map(gender=>{
   const item=reserveSummary.categories.find(x=>x.role===role&&x.gender===gender);
   if(!item)return null;
   const covered=Math.min(dutyCapacity[gender as "Male"|"Female"],item.duty);
   dutyCapacity[gender as "Male"|"Female"]-=covered;
   return {role,gender,duty:item.duty,covered,shortfall:item.duty-covered,reserve:item.reserve};
  })).filter(Boolean);
  const rawSurplus=Math.max(0,eligible.length-totalRequired);
  const overallShortage=Math.max(0,totalRequired-eligible.length);
  const appointmentVacancies=Math.max(0,dutyRequired-active.length);
  return {uploaded:staffRecords.length,eligible:eligible.length,eligibleByGender,bpsPools,dutyRequired,reserveRequired,totalRequired,overallShortage,rawSurplus,filledOrders:active.length,uniqueAppointed,duplicateAppointmentRecords:Math.max(0,active.length-uniqueAppointed),appointmentVacancies,categoryRows,dutyCapacityRows,projectedRemainingByGender:{Male:Math.max(0,eligibleByGender.Male-dutyByGender.Male),Female:Math.max(0,eligibleByGender.Female-dutyByGender.Female)},savedReserveRows:reserveRecords.length,availableSavedReserve:reserveRecords.filter(r=>String(r.reserve_status||"Available").toLowerCase()==="available").length};
 },[staffRecords,assignmentRecords,reserveRecords,reserveSummary]);
 const masterTehsilSummary=useMemo(()=>{
  const keys=[["presMale","Presiding Officer","Male"],["presFemale","Presiding Officer","Female"],["srapoMale","Senior APO","Male"],["srapoFemale","Senior APO","Female"],["apoMale","APO","Male"],["apoFemale","APO","Female"],["poMale","PO","Male"],["poFemale","PO","Female"]] as const;
  const reserves=new Map<string,Record<string,number>>();
  for(const t of dashboard.tehsils)reserves.set(t.name,{});
  for(const [key] of keys){
   const districtDemand=dashboard.tehsils.reduce((n,t)=>n+Number((t as any)[key]||0),0);
   const target=Math.ceil(districtDemand*reserveSummary.reservePercent/100);
   const weights=dashboard.tehsils.map(t=>({name:t.name,weight:Number((t as any)[key]||0)}));
   const weightTotal=weights.reduce((n,x)=>n+x.weight,0);
   let assigned=0;
   const shares=weights.map(x=>{const exact=weightTotal?target*x.weight/weightTotal:0;const base=Math.floor(exact);assigned+=base;return {...x,base,fraction:exact-base};});
   shares.sort((a,b)=>b.fraction-a.fraction||a.name.localeCompare(b.name,undefined,{numeric:true}));
   for(let i=0;i<target-assigned;i++)if(shares[i])shares[i].base++;
   for(const share of shares){const obj=reserves.get(share.name);if(obj)obj[key]=share.base;}
  }
  return dashboard.tehsils.map(t=>{
   const councils=councilSummary.filter(c=>c.tehsil===t.name);
   const vc=councils.filter(c=>c.type.toUpperCase()==="VC").length,nc=councils.filter(c=>c.type.toUpperCase()==="NC").length;
   const reserve=reserves.get(t.name)||{};
   const totalReserve=keys.reduce((n,[key])=>n+Number(reserve[key]||0),0);
   return {...t,vcCouncils:vc,ncCouncils:nc,totalCouncils:vc+nc,reserve,totalReserve,trainingRequired:t.demand+totalReserve};
  });
 },[dashboard,councilSummary,reserveSummary]);

 const dataQuality=useMemo(()=>{
  const missing=(key:string)=>rows.filter(r=>!String(r[key]??"").trim()).length;
  const stationMissingName=stations.filter(s=>!String(s.name??"").trim()).length;
  return {missingTehsil:missing("Tehsil"),missingCouncilType:missing("Council Type (NC / VC)"),missingCouncilNo:missing("Council No"),missingCouncilName:missing("Council Name"),missingBlockCode:missing("Census Block Code"),missingStationName:stationMissingName,missingStationType:stations.filter(s=>!String(s.station_type??"").trim()).length,missingVoterValues:rows.filter(r=>String(r["Male Voters (block)"]??"").trim()===""||String(r["Female Voters (block)"]??"").trim()==="").length};
 },[rows,stations]);
 const stationTypeCounts={male:stations.filter(s=>String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="male").length,female:stations.filter(s=>String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="female").length,combined:stations.filter(s=>String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="combined").length};
 const operationalSummary=useMemo(()=>{
  const val=(r:any,...keys:string[])=>{for(const k of keys){const v=r?.[k]??r?.source_data?.[k];if(v!==undefined&&v!==null&&String(v).trim()!=="")return String(v).trim();}return "";};
  const staffById=new Map<string,any>(staffRecords.map((x:any):[string,any]=>[x.id,x]));
  const stationById=new Map<string,any>(stations.map((x:any):[string,any]=>[x.id,x]));
  const cnicCountsForEligibility=new Map<string,number>();staffRecords.forEach(r=>{const c=val(r,"cnic","CNIC #").replace(/\D/g,"");if(c)cnicCountsForEligibility.set(c,(cnicCountsForEligibility.get(c)||0)+1);});
  const knownTehsils=new Set(dashboard.tehsils.map((t:any)=>String(t.name||"").trim().toLowerCase()));
  const isStaffDutyEligible=(st:any)=>{
   if(!st)return false;
   const name=val(st,"name","Name of Officer/Official"),gender=val(st,"gender","Gender").toLowerCase(),tehsil=val(st,"Tehsil","tehsil")||String(dashboard.tehsils.find((t:any)=>t.id===st.tehsil_id)?.name||"");
   const rawBps=val(st,"bps_text","BPS"),bps=rawBps!==""?Number(rawBps):NaN;
   const availability=val(st,"availability","Availability (Y/N)").toLowerCase();
   const cnic=val(st,"cnic","CNIC #").replace(/\D/g,"");
   return !!name&&(gender==="male"||gender==="female")&&!!tehsil&&knownTehsils.has(tehsil.toLowerCase())&&Number.isInteger(bps)&&bps>=7&&["y","yes","available"].includes(availability)&&(!cnic||cnicCountsForEligibility.get(cnic)===1);
  };
  const activeAssignments=assignmentRecords.filter(a=>String(a.assignment_status||"Active").toLowerCase()==="active"&&isStaffDutyEligible(staffById.get(a.staff_id)));
  const currentBatchRecords=batchRecords.filter(b=>String(b.batch_data?.generation_status||"Active").toLowerCase()!=="superseded");
  const roleName=(v:string)=>{const x=v.toLowerCase().replace(/\s+/g," ").trim();if(x==="po"||x==="polling officer")return "Polling Officer";if(x==="presiding"||x==="presiding officer"||x==="pro")return "Presiding Officer";if(x==="sr apo"||x==="senior apo")return "Senior APO";if(x==="nq"||x==="naib qasid")return "Naib Qasid";return v;};
  const assignedFor=(tehsil:string,role:string,gender:string)=>activeAssignments.filter(a=>{
   const st=staffById.get(a.staff_id),ps=stationById.get(a.station_id);
   const home=val(ps,"Tehsil")||"Unspecified",g=val(st,"Gender","gender");
   return roleName(String(a.role||""))===role&&g.toLowerCase()===gender.toLowerCase()&&(!tehsil||home.toLowerCase()===tehsil.toLowerCase());
  }).length;
  const roles=[{label:"Presiding Officer",m:"presMale",f:"presFemale"},{label:"Senior APO",m:"srapoMale",f:"srapoFemale"},{label:"APO",m:"apoMale",f:"apoFemale"},{label:"Polling Officer",m:"poMale",f:"poFemale"},{label:"Naib Qasid",m:"nqMale",f:"nqFemale"}];
  const assignedRows=dashboard.tehsils.flatMap(t=>roles.map(r=>{const male=assignedFor(t.name,r.label,"Male"),female=assignedFor(t.name,r.label,"Female");return {tehsil:t.name,role:r.label,male,female,total:male+female};}));
  const vacancyRows=dashboard.tehsils.flatMap(t=>roles.map(r=>{const male=Math.max(0,Number((t as any)[r.m]||0)-assignedFor(t.name,r.label,"Male")),female=Math.max(0,Number((t as any)[r.f]||0)-assignedFor(t.name,r.label,"Female"));return {tehsil:t.name,role:r.label,male,female,total:male+female};}));
  const cnicCounts=new Map<string,number>();staffRecords.forEach(r=>{const d=val(r,"cnic","CNIC #").replace(/\D/g,"");if(d)cnicCounts.set(d,(cnicCounts.get(d)||0)+1);});
  const duplicateCnic=[...cnicCounts.values()].filter(n=>n>1).reduce((n,x)=>n+x,0);
  const staffIssues=[
   {label:"Missing name",count:staffRecords.filter(r=>!val(r,"name","Name of Officer/Official")).length},
   {label:"Missing CNIC",count:staffRecords.filter(r=>!val(r,"cnic","CNIC #")).length},
   {label:"Missing mobile",count:staffRecords.filter(r=>!val(r,"mobile","Mobile #")).length},
   {label:"Missing gender",count:staffRecords.filter(r=>!val(r,"gender","Gender")).length},
   {label:"Missing BPS",count:staffRecords.filter(r=>!val(r,"bps_text","BPS")).length},
   {label:"Missing or unmatched Tehsil",count:staffRecords.filter(r=>!r.tehsil_id).length},
   {label:"Missing designation",count:staffRecords.filter(r=>!val(r,"designation","Designation")).length},
   {label:"Duplicate CNIC records",count:duplicateCnic}
  ];
  const invalidCnic=staffRecords.filter(r=>{const d=val(r,"cnic","CNIC #").replace(/\D/g,"");return d.length>0&&d.length!==13;}).length;
  const invalidMobile=staffRecords.filter(r=>{const d=val(r,"mobile","Mobile #").replace(/\D/g,"");return d.length>0&&!(d.length===11&&d.startsWith("03"));}).length;
  const trainerMale=trainerRecords.filter(r=>val(r,"gender","Gender").toLowerCase()==="male").length;
  const trainerFemale=trainerRecords.filter(r=>val(r,"gender","Gender").toLowerCase()==="female").length;
  const availableVenues=venueRecords.filter(r=>["yes","y","available","true","1"].includes(String(r.availability??r.source_data?.availability??r.source_data?.["Availability (Yes/No)"]??"Yes").toLowerCase())&&Number(r.capacity)>0&&!!String(r.classroom||r.source_data?.classroom||"").trim()&&["male","female"].includes(String(r.gender_group??r.source_data?.gender??r.source_data?.Gender??"").toLowerCase()));
  const venueMale=availableVenues.filter(r=>String(r.gender_group??r.source_data?.gender??r.source_data?.Gender??"").toLowerCase()==="male").length;
  const venueFemale=availableVenues.filter(r=>String(r.gender_group??r.source_data?.gender??r.source_data?.Gender??"").toLowerCase()==="female").length;
  const venueCapacity=availableVenues.reduce((n,r)=>n+Number(r.capacity||0),0);
  const present=effectiveAttendanceRows.filter(r=>["present","attended"].includes(String(r.effectiveStatus||"").toLowerCase())).length;
  const absent=effectiveAttendanceRows.filter(r=>String(r.effectiveStatus||"").toLowerCase()==="absent").length;
  const pending=effectiveAttendanceRows.filter(r=>String(r.effectiveStatus||"").toLowerCase()==="pending").length;
  const sundayBatches=currentBatchRecords.filter(b=>b.training_date&&new Date(b.training_date+"T00:00:00").getDay()===0).length;
  let venueConflicts=0;
  for(let i=0;i<currentBatchRecords.length;i++)for(let j=i+1;j<currentBatchRecords.length;j++){const a=currentBatchRecords[i],b=currentBatchRecords[j];if(!a.venue_id||a.venue_id!==b.venue_id||a.training_date!==b.training_date)continue;const as=String(a.start_time||"00:00"),ae=String(a.end_time||"23:59"),bs=String(b.start_time||"00:00"),be=String(b.end_time||"23:59");if(as<be&&bs<ae)venueConflicts++;}
  const crossAssignments=activeAssignments.filter(a=>{const st=staffById.get(a.staff_id),ps=stationById.get(a.station_id);const home=val(st,"Tehsil"),work=val(ps,"Tehsil");return !!home&&!!work&&home.toLowerCase()!==work.toLowerCase();}).length;
  const reserveByRole=new Map<string,number>();reserveRecords.forEach(r=>{const k=String(r.reserve_role||"Unspecified");reserveByRole.set(k,(reserveByRole.get(k)||0)+1);});
  const batchGroups=[{label:"Presiding / Senior APO",male:currentBatchRecords.filter(b=>String(b.role_group||b.batch_data?.role_group||"").toLowerCase().includes("pres")&&String(b.gender_group||"").toLowerCase()==="male").length,female:currentBatchRecords.filter(b=>String(b.role_group||b.batch_data?.role_group||"").toLowerCase().includes("pres")&&String(b.gender_group||"").toLowerCase()==="female").length},{label:"APO + PO",male:currentBatchRecords.filter(b=>/apo|po/i.test(String(b.role_group||b.batch_data?.role_group||""))&&String(b.gender_group||"").toLowerCase()==="male").length,female:currentBatchRecords.filter(b=>/apo|po/i.test(String(b.role_group||b.batch_data?.role_group||""))&&String(b.gender_group||"").toLowerCase()==="female").length}];
  const roleKey=(v:string)=>{const k=v.toLowerCase().replace(/[^a-z]/g,"");if(k==="pro"||k==="presiding"||k==="presidingofficer")return "Presiding Officer";if(k==="srapo"||k==="seniorapo"||k==="seniorassistantpresidingofficer")return "Senior APO";if(k==="apo"||k==="assistantpresidingofficer")return "APO";if(k==="po"||k==="pollingofficer")return "PO";return v;};
  const reserveRows=reserveSummary.categories.map(c=>{const actual=reserveRecords.filter(r=>{const st=staffById.get(r.staff_id);return String(r.reserve_status||"Available").toLowerCase()==="available"&&roleKey(String(r.reserve_role||""))===c.role&&val(st,"Gender","gender").toLowerCase()===c.gender.toLowerCase();}).length;return {...c,actual,shortage:Math.max(0,c.reserve-actual)};});
  const ineligibleActiveAssignments=assignmentRecords.filter(a=>String(a.assignment_status||"Active").toLowerCase()==="active"&&!isStaffDutyEligible(staffById.get(a.staff_id))).length;
  return {activeAssignments,ineligibleActiveAssignments,assignedRows,vacancyRows,staffIssues,invalidCnic,invalidMobile,duplicateCnic,trainerMale,trainerFemale,availableVenues:availableVenues.length,venueMale,venueFemale,venueCapacity,present,absent,pending,sundayBatches,venueConflicts,crossAssignments,reserveByRole,reserveRows,batchGroups};
 },[staffRecords,trainerRecords,venueRecords,assignmentRecords,reserveRecords,batchRecords,attendanceRecords,effectiveAttendanceRows,stations,dashboard]);

 const allocationConflicts=useMemo(()=>{
  const grouped=new Map<string,any[]>();
  allocationRecords.forEach((a:any)=>{const list=grouped.get(a.block_id)||[];list.push(a);grouped.set(a.block_id,list);});
  const issues:any[]=[];
  grouped.forEach((links,blockId)=>{
   if(links.length<2)return;
   const segments=links.map(a=>{const st=stations.find((x:any)=>x.id===a.station_id);return {station:st,segment:String(a.gender_group||st?.station_type||"").toLowerCase()};});
   const combined=segments.filter(x=>x.segment==="combined").length,male=segments.filter(x=>x.segment==="male").length,female=segments.filter(x=>x.segment==="female").length;
   if(combined>0||male>1||female>1){const block=blockRecords.find((x:any)=>x.id===blockId);issues.push({blockCode:block?.block_code||blockId,reason:combined>0?"Combined allocation cannot coexist with another allocation":male>1?"Male segment is assigned to more than one station":"Female segment is assigned to more than one station",stations:segments.map(x=>(x.station?.name||"Unknown station")+" ("+(x.station?.station_type||x.segment)+")").join("; ")});}
  });
  return issues;
 },[allocationRecords,stations,blockRecords]);
 const form3CouncilGroups=useMemo(()=>{
  const groups=new Map<string,any>();
  sortedStations.forEach((st:any)=>{
   const sd=st.source_data||{},tehsil=String(sd.Tehsil||""),type=String(sd["Council Type (NC / VC)"]||"NC/VC"),number=String(sd["Council No"]||""),name=String(sd["Council Name"]||""),key=[tehsil,type,number,name].join("|");
   if(!groups.has(key))groups.set(key,{key,tehsil,type,number,name,stations:[],maleVoters:0,femaleVoters:0,totalVoters:0,maleBooths:0,femaleBooths:0,totalBooths:0});
   const g:any=groups.get(key),links=allocationRecords.filter((a:any)=>a.station_id===st.id);
   const blocks=links.map((a:any)=>{const b=blockRecords.find((x:any)=>x.id===a.block_id),bd=b?.source_data||{};const type=String(st.station_type||"").toLowerCase();return {code:b?.block_code||"",ruralArea:bd["Rural Area"]||bd["Rural Electoral Area"]||bd["Electoral Area name"]||"",ruralBlock:bd["Rural Block"]||bd["Rural Block Code"]||"",urbanArea:bd["Urban Area"]||bd["Urban Electoral Area"]||"",urbanBlock:bd["Urban Block"]||bd["Urban Block Code"]||"",maleVoters:type==="female"?0:Number(b?.male_voters||0),femaleVoters:type==="male"?0:Number(b?.female_voters||0)};});
   const maleVoters=links.length?blocks.reduce((sum:number,b:any)=>sum+Number(b.maleVoters||0),0):Number(st.male_voters||0),femaleVoters=links.length?blocks.reduce((sum:number,b:any)=>sum+Number(b.femaleVoters||0),0):Number(st.female_voters||0);const row:any={id:st.id,psNo:st.ps_number||sd["PS No"]||"",tehsilPSNo:st.tehsil_ps_number||"",stationName:st.name||"",stationType:st.station_type||"",blocks,maleVoters,femaleVoters,totalVoters:maleVoters+femaleVoters,maleBooths:Number(st.male_booths||0),femaleBooths:Number(st.female_booths||0),totalBooths:Number(st.male_booths||0)+Number(st.female_booths||0)};
   g.stations.push(row);for(const k of ["maleVoters","femaleVoters","totalVoters","maleBooths","femaleBooths","totalBooths"])g[k]+=row[k];
  });
  return [...groups.values()].sort((a:any,b:any)=>a.tehsil.localeCompare(b.tehsil)||a.type.localeCompare(b.type)||a.number.localeCompare(b.number));
 },[sortedStations,allocationRecords,blockRecords]);
 const reportPageNames=new Set([
  "Tehsils Register","Councils (NC/VC)","Census Blocks (unique)","Staff Stations Feed","Staff Assignment Format","Staffing Gap Analysis","Vacant Posts","Vacant Stations","Cross-Tehsil Assignments","Tehsil Summary","Tehsil Duty Summary",
  "Form-I — List of Polling Staff","Form-II — Appointment Orders","Form-III (Council)","Form-III Per Station","Proforma-A (Mayor/Chairman Ballot)","Proforma-B (5 Categories Ballot)","Packing-Data","Packing-Invoice (Form-XIII)","Tehsil Export (Electoral Area Detail)",
  "Training Shortage Report","Batches Detail Summary","Training Plan - Pres & Sr APO","Training Plan - APO & PO","Pairs - Pres & Sr APO","Pairs - APO & PO","Batches of PROs & Sr.APOs (Male)","Batches of PROs & Sr.APOs (Female)","Batches of APOs & POs (Male)","Batches of APOs & POs (Female)"
 ]);
 const reportRows=useMemo(()=>{
  const meta=(s:any)=>s?.source_data||{};
  const n=(v:any)=>{const x=Number(String(v??0).replace(/,/g,""));return Number.isFinite(x)?x:0;};
  const total=(s:any)=>n(s.male_voters)+n(s.female_voters);
  const councilKey=(s:any)=>[meta(s).Tehsil,meta(s)["Council Type (NC / VC)"],meta(s)["Council No"],meta(s)["Council Name"]].join("|");
  const stationBase:any[]=sortedStations.map((s:any,i:number)=>{const links=allocationRecords.filter((a:any)=>a.station_id===s.id),stationType=String(s.station_type||"").toLowerCase();let male=n(s.male_voters),female=n(s.female_voters);if(links.length){male=0;female=0;links.forEach((a:any)=>{const b=blockRecords.find((x:any)=>x.id===a.block_id);if(!b)return;if(stationType==="male"||stationType==="combined")male+=n(b.male_voters);if(stationType==="female"||stationType==="combined")female+=n(b.female_voters);});}const totalVoters=male+female;return {StationID:s.id,Sr:i+1,District:meta(s).District||activeDistrict?.name||"",Tehsil:meta(s).Tehsil||"",CouncilType:meta(s)["Council Type (NC / VC)"]||"",CouncilNo:meta(s)["Council No"]||"",CouncilName:meta(s)["Council Name"]||"",TehsilPSNo:s.tehsil_ps_number??"",NCVCPSNo:s.nc_vc_ps_number??s.ps_number??"",PollingStation:s.name,StationType:s.station_type||"",MaleVoters:male,FemaleVoters:female,TotalVoters:totalVoters,MaleBooths:n(s.male_booths),FemaleBooths:n(s.female_booths),TotalBooths:n(s.male_booths)+n(s.female_booths)};});
  const ballot=(papers:number)=>papers>0?Math.ceil(papers/100)*100:0;
  const ballotRows=stationBase.map(s=>{const papers=ballot(s.TotalVoters);return {...s,BallotPapers:papers,BallotBooks:Math.ceil(papers/100)};});
  const assignmentRows=operationalSummary.activeAssignments.map((a:any,i:number)=>{const st=staffRecords.find((x:any)=>x.id===a.staff_id),ps=stations.find((x:any)=>x.id===a.station_id);return {Sr:i+1,PollingStation:ps?.name||a.assignment_data?.station_name||"",Tehsil:meta(ps).Tehsil||a.assignment_data?.station_tehsil||"",Role:a.role,StaffName:st?.name||a.assignment_data?.staff_name||"",Gender:st?.gender||a.assignment_data?.gender||"",CNIC:st?.cnic||"",BPS:st?.bps_text||"",HomeTehsil:meta(st).Tehsil||a.assignment_data?.staff_tehsil||"",Deployment:a.assignment_data?.is_cross_tehsil?"Cross-Tehsil":"Home Tehsil",Status:a.assignment_status};});
  const councilMap=new Map<string,any>();
  stationBase.forEach(s=>{const k=[s.Tehsil,s.CouncilType,s.CouncilNo,s.CouncilName].join("|");const v=councilMap.get(k)||{Tehsil:s.Tehsil,CouncilType:s.CouncilType,CouncilNo:s.CouncilNo,CouncilName:s.CouncilName,PollingStations:0,MaleVoters:0,FemaleVoters:0,TotalVoters:0,MaleBooths:0,FemaleBooths:0,TotalBooths:0};v.PollingStations++;for(const key of ["MaleVoters","FemaleVoters","TotalVoters","MaleBooths","FemaleBooths","TotalBooths"])v[key]+=n(s[key]);councilMap.set(k,v);});
  const tehsilMap=new Map<string,any>();stationBase.forEach(s=>{const k=String(s.Tehsil||"Unspecified");const v=tehsilMap.get(k)||{Tehsil:k,PollingStations:0,MaleVoters:0,FemaleVoters:0,TotalVoters:0,MaleBooths:0,FemaleBooths:0,TotalBooths:0};v.PollingStations++;for(const key of ["MaleVoters","FemaleVoters","TotalVoters","MaleBooths","FemaleBooths","TotalBooths"])v[key]+=n(s[key]);tehsilMap.set(k,v);});
  const blockRows=blockRecords.map((b:any,i:number)=>({Sr:i+1,BlockCode:b.block_code||meta(b)["Census Block Code"]||"",Tehsil:meta(b).Tehsil||"",MaleVoters:n(b.male_voters),FemaleVoters:n(b.female_voters),TotalVoters:n(b.male_voters)+n(b.female_voters),LinkedAllocations:allocationRecords.filter((a:any)=>a.block_id===b.id).length}));
  const allocationRows=allocationRecords.map((a:any,i:number)=>{const b=blockRecords.find((x:any)=>x.id===a.block_id),p=stations.find((x:any)=>x.id===a.station_id);return {Sr:i+1,BlockCode:b?.block_code||"",Tehsil:meta(b).Tehsil||"",GenderSegment:a.gender_group||"Combined",PollingStation:p?.name||"Missing station",TehsilPSNo:p?.tehsil_ps_number??"",NCVCPSNo:p?.nc_vc_ps_number??p?.ps_number??"",MaleVoters:n(b?.male_voters),FemaleVoters:n(b?.female_voters)};});
  const assignedByRoleGender=new Map<string,number>();operationalSummary.activeAssignments.forEach((a:any)=>{const st=staffRecords.find((x:any)=>x.id===a.staff_id);const k=String(a.role)+"|"+String(st?.gender||"");assignedByRoleGender.set(k,(assignedByRoleGender.get(k)||0)+1);});
  const gapRows=dashboard.roleTotals.map((r:any)=>({Role:r.label,MaleRequired:n(r.male),MaleAssigned:assignedByRoleGender.get(r.label+"|Male")||0,MaleVacant:Math.max(0,n(r.male)-(assignedByRoleGender.get(r.label+"|Male")||0)),FemaleRequired:n(r.female),FemaleAssigned:assignedByRoleGender.get(r.label+"|Female")||0,FemaleVacant:Math.max(0,n(r.female)-(assignedByRoleGender.get(r.label+"|Female")||0)),TotalRequired:n(r.male)+n(r.female),TotalAssigned:(assignedByRoleGender.get(r.label+"|Male")||0)+(assignedByRoleGender.get(r.label+"|Female")||0)}));
  const staffStationRows=assignmentRows;
  const trainingPlanRows=trainingPlanRecords.map((p:any)=>({PlanType:p.plan_type,PlanName:p.name,StartDate:p.start_date||"",EndDate:p.end_date||"",DurationDays:p.duration_days??"",BatchCapacity:p.batch_capacity??"",SavedBatches:batchRecords.filter((b:any)=>b.plan_id===p.id).length}));
  const batchDetailRows=batchRecords.map((b:any,i:number)=>({Sr:i+1,Batch:b.batch_number,Date:b.training_date||"",RoleGroup:b.role_group||"",Gender:b.gender_group||"",Venue:venueRecords.find((v:any)=>v.id===b.venue_id)?.name||"Not assigned",Capacity:b.capacity??"",Participants:participantRecords.filter((p:any)=>p.batch_id===b.id).length,MissingStaff:b.batch_data?.missing_staff_count??0}));
  const participantRows=participantRecords.map((p:any,i:number)=>{const st=staffRecords.find((x:any)=>x.id===p.staff_id),b=batchRecords.find((x:any)=>x.id===p.batch_id);return {Sr:i+1,StaffName:st?.name||p.participant_data?.staff_name||"",Role:p.participant_data?.role||"",Gender:st?.gender||p.participant_data?.gender||"",Batch:b?.batch_number??"",TrainingDate:b?.training_date||"",Status:p.status||""};});
  const attendanceRows=attendanceRecords.map((a:any)=>{const p=participantRecords.find((x:any)=>x.id===a.participant_id),st=staffRecords.find((x:any)=>x.id===p?.staff_id),b=batchRecords.find((x:any)=>x.id===p?.batch_id);return {StaffName:st?.name||p?.participant_data?.staff_name||"",Role:p?.participant_data?.role||"",Batch:b?.batch_number??"",Date:a.attendance_date||"",Attendance:a.status||"Pending",Remarks:a.remarks||""};});
  const crossRows=assignmentRows.filter((x:any)=>x.Deployment==="Cross-Tehsil");
  const form3Rows=[...councilMap.values()].map((x:any,i:number)=>({Sr:i+1,...x,FormStatus:"Generated from current polling-station and block-linked voter totals"}));
  const packingRows=ballotRows.map((s:any,i:number,arr:any[])=>{const books=s.BallotBooks;const prev=arr.slice(0,i).reduce((sum:any,x:any)=>sum+n(x.BallotBooks),0)+1;const end=prev+books-1;const booth=s.TotalBooths;return {Sr:i+1,Tehsil:s.Tehsil,TehsilPSNo:s.TehsilPSNo,NCVCPSNo:s.NCVCPSNo,Council:s.CouncilName,PollingStation:s.PollingStation,StationType:s.StationType,MaleVoters:s.MaleVoters,FemaleVoters:s.FemaleVoters,TotalVoters:s.TotalVoters,MaleBooths:s.MaleBooths,FemaleBooths:s.FemaleBooths,TotalBooths:booth,BallotPapers:s.BallotPapers,BallotBooks:books,BooksSerialFrom:books?prev:"",BooksSerialTo:books?end:"",PapersSerialFrom:books?(prev-1)*100+1:"",PapersSerialTo:books?end*100:"",CodeMarkQuantity:1,RubberStamps:1,BrassSeal:1,IndelibleInkVials:Math.ceil(booth*1.5),PlasticSeals:Math.ceil(booth*5),StampPads:Math.ceil(booth*2.5),StationeryPack:1};});
  const proformaA=ballotRows.map((s:any)=>({District:s.District,Tehsil:s.Tehsil,Council:s.CouncilName,PollingStation:s.PollingStation,RegisteredVoters:s.TotalVoters,BallotPapers:s.BallotPapers,BallotBooks:s.BallotBooks}));
  const proformaB=ballotRows.map((s:any)=>({District:s.District,Tehsil:s.Tehsil,Council:s.CouncilName,PollingStation:s.PollingStation,TotalVoters:s.TotalVoters,General:s.BallotPapers,Women:s.BallotPapers,PeasantWorker:s.BallotPapers,Youth:s.BallotPapers,Minority:s.BallotPapers,TotalBooks:s.BallotBooks*5,Categories:5}));
  const tehsilExport=stationBase.map(s=>({...s,ElectoralArea:allocationRecords.filter((a:any)=>a.station_id===s.StationID).map((a:any)=>{const b=blockRecords.find((x:any)=>x.id===a.block_id);return b?.source_data?.["Electoral Area name"]||b?.source_data?.["Electoral Area"]||b?.block_code||"";}).filter(Boolean).join("; "),BlockCodes:allocationRows.filter((a:any)=>a.PollingStation===s.PollingStation).map((a:any)=>a.BlockCode).join("; ")}));
  const byRole=(terms:string[])=>participantRows.filter((p:any)=>terms.some(t=>String(p.Role).toLowerCase().includes(t)));
  switch(section){
   case "Tehsils Register": return [...tehsilMap.values()];
   case "Councils (NC/VC)": return [...councilMap.values()];
   case "Census Blocks (unique)": return blockRows;
   case "Staff Stations Feed": case "Staff Assignment Format": return staffStationRows;
   case "Staffing Gap Analysis": case "Vacant Posts": return gapRows;
   case "Vacant Stations": return stationBase.filter(s=>!operationalSummary.activeAssignments.some((a:any)=>a.station_id===s.StationID)).map(s=>({...s,AssignmentStatus:"No active duty assignment"}));
   case "Cross-Tehsil Assignments": return crossRows;
   case "Tehsil Summary": return [...tehsilMap.values()];
   case "Tehsil Duty Summary": return [...tehsilMap.values()].map((t:any)=>{const required=calculated.filter((s:any)=>String(s.tehsil||"")===t.Tehsil).reduce((sum:number,s:any)=>sum+n(s.totalDemand),0);const assigned=assignmentRows.filter((a:any)=>a.Tehsil===t.Tehsil).length;return {...t,RequiredDutyPosts:required,AssignedDutyPosts:assigned,VacantDutyPosts:Math.max(0,required-assigned)};});
   case "Form-I — List of Polling Staff": case "Form-II — Appointment Orders": return assignmentRows;
   case "Form-III (Council)": return form3Rows;
   case "Form-III Per Station": return stationBase;
   case "Proforma-A (Mayor/Chairman Ballot)": return proformaA;
   case "Proforma-B (5 Categories Ballot)": return proformaB;
   case "Packing-Data": case "Packing-Invoice (Form-XIII)": return packingRows;
   case "Tehsil Export (Electoral Area Detail)": return tehsilExport;
   case "Training Shortage Report": return [{TrainingPlans:trainingPlanRecords.length,BatchesSaved:batchRecords.length,ParticipantsSaved:participantRecords.length,AttendanceRecords:attendanceRecords.length,AssignedDutyStaff:operationalSummary.activeAssignments.length,TrainingSeatsRequired:reserveSummary.totalTraining,Note:batchRecords.length?"Saved batch records shown below":"No training batches generated yet; shortage cannot be calculated from unscheduled participants."}];
   case "Batches Detail Summary": return batchDetailRows;
   case "Training Plan - Pres & Sr APO": return trainingPlanRows.filter((p:any)=>/pres|senior/i.test(p.PlanType+" "+p.PlanName));
   case "Training Plan - APO & PO": return trainingPlanRows.filter((p:any)=>/apo|po/i.test(p.PlanType+" "+p.PlanName));
   case "Pairs - Pres & Sr APO": case "Pairs - APO & PO": return batchDetailRows.map((b:any)=>({...b,PairingSource:"Saved batch record; no inferred pairings"}));
   case "Batches of PROs & Sr.APOs (Male)": return participantRows.filter((p:any)=>/pres|senior/i.test(p.Role)&&p.Gender==="Male");
   case "Batches of PROs & Sr.APOs (Female)": return participantRows.filter((p:any)=>/pres|senior/i.test(p.Role)&&p.Gender==="Female");
   case "Batches of APOs & POs (Male)": return participantRows.filter((p:any)=>/apo|po/i.test(p.Role)&&p.Gender==="Male");
   case "Batches of APOs & POs (Female)": return participantRows.filter((p:any)=>/apo|po/i.test(p.Role)&&p.Gender==="Female");
   default:return [];
  }
 },[section,sortedStations,activeDistrict,blockRecords,allocationRecords,stations,staffRecords,operationalSummary,dashboard,trainingPlanRecords,batchRecords,venueRecords,participantRecords,attendanceRecords,reserveSummary]);
 function exportForm3Excel(){
  const wb=XLSX.utils.book_new();
  const aoa:any[][]=[];
  const merges:any[]=[];
  const rowHeights:any[]=[];
  const colWidths=[8,24,18,13,18,13,13,12,12,12,11,11,12];
  const title=String(settingsDraft["Form title"]||"LIST OF POLLING STATIONS FOR LOCAL COUNCILS\n(LG BYE ELECTIONS IN KOHAT 2023)").trim();
  const add=(cells:any[],height?:number)=>{const r=aoa.length;aoa.push(cells);if(height)rowHeights[r]={hpt:height};return r;};
  const merge=(r:number,c1:number,c2:number)=>merges.push({s:{r,c:c1},e:{r,c:c2}});
  form3VisibleGroups.forEach((g:any,gi:number)=>{
   if(gi)add([],18);
   let r=add(["FORM-III"]);merge(r,0,12);
   r=add(["[See rule 13 (1)]"]);merge(r,0,12);
   const titleLines=title.split(/\r?\n/);titleLines.forEach((line:string)=>{const rr=add([line]);merge(rr,0,12);});
   r=add(["No. & Name of Local Council:",g.number+" - "+g.name+" ("+g.type+")","District:",districtName,"Tehsil:",g.tehsil]);merge(r,1,2);merge(r,3,4);merge(r,5,6);
   const header1=add(["Sr. No.","No. & Name of Polling Station","Rural Electoral Area","Rural Block","Urban Electoral Area","Urban Block","S. No. of voters on electoral roll","Male voters","Female voters","Total voters","Male booths","Female booths","Total booths"]);
   const sts=g.stations||[];
   sts.forEach((st:any,si:number)=>{
    const blocks=st.blocks?.length?st.blocks:[{}];
    blocks.forEach((b:any,bi:number)=>add([String(si+1)+"."+(bi+1),(st.stationType||g.type)+" PS No. "+(st.psNo||"—")+" — "+(st.stationName||""),b.ruralArea||"",b.ruralBlock||b.code||"",b.urbanArea||"",b.urbanBlock||"",Number(b.maleVoters||0)+Number(b.femaleVoters||0),Number(b.maleVoters||0),Number(b.femaleVoters||0),Number(b.maleVoters||0)+Number(b.femaleVoters||0),"","",""]));
    const total=add(["","","","","","Polling Station Total — "+(st.stationName||""),"",st.maleVoters,st.femaleVoters,st.totalVoters,st.maleBooths,st.femaleBooths,st.totalBooths]);
    merge(total,0,5);
   });
   const totals=sts.reduce((a:any,x:any)=>({male:a.male+Number(x.maleVoters||0),female:a.female+Number(x.femaleVoters||0),total:a.total+Number(x.totalVoters||0),mb:a.mb+Number(x.maleBooths||0),fb:a.fb+Number(x.femaleBooths||0),tb:a.tb+Number(x.totalBooths||0)}),{male:0,female:0,total:0,mb:0,fb:0,tb:0});
   const m=sts.filter((x:any)=>String(x.stationType).toLowerCase()==="male").length,f=sts.filter((x:any)=>String(x.stationType).toLowerCase()==="female").length,c=sts.filter((x:any)=>String(x.stationType).toLowerCase()==="combined").length;
   add(["VC/NC-wise Summary for "+g.number+" - "+g.name+":"]);
   add(["COUNCIL","TYPE","STATIONS","M STNS","F STNS","C STNS","M VOTERS","F VOTERS","TOTAL","M BOOTHS","F BOOTHS","TOTAL BOOTHS","BALLOT PAPERS"]);
   add([g.name,g.type,sts.length,m,f,c,totals.male,totals.female,totals.total,totals.mb,totals.fb,totals.tb,Math.ceil(totals.total/100)*100]);
   r=add(["CERTIFICATE"]);merge(r,0,12);
   ["It is hereby certified:-","1. That No Electoral Area forming part of Constituency is left out.","2. That all the polling stations are within the radius of two KM/from the residence of the voters.","3. That correct assignment of voters has been given against each polling station and total voters at each electoral area have been checked their correctness.","4. That all the buildings of polling stations were got verified by the committee and are in operative condition.","5. No polling station is located out side the boundaries of the constituency."].forEach((line:string)=>{const rr=add([line]);merge(rr,0,12);});
   add([]);
   r=add(["(Muhammad Nawaz)","","","","","","","","","","","(Abdul Wakeel)"]);merge(r,0,5);merge(r,7,12);
   r=add(["District Returning Officer / Deputy Commissioner, Kohat","","","","","","","","","","","Returning Officer / AD IT REC Kohat, Kohat"]);merge(r,0,5);merge(r,7,12);
  });
  if(!form3VisibleGroups.length) add(["No council records available for the selected filters."]);
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws["!merges"]=merges;ws["!cols"]=colWidths.map(w=>({wch:w}));ws["!rows"]=rowHeights;
  ws["!pageSetup"]={paperSize:5,orientation:"landscape",fitToWidth:1,fitToHeight:0,scale:85};
  ws["!margins"]={left:0.25,right:0.25,top:0.45,bottom:0.45,header:0.2,footer:0.2};
  ws["!autofilter"]={ref:"A1:M"+aoa.length};
  XLSX.utils.book_append_sheet(wb,ws,"Form-III Council");
  XLSX.writeFile(wb,"Form-III_Council_"+(activeDistrict?.code||"district")+".xlsx");
 }
 const trainingBatchView=useMemo(()=>{
  const q=trainingBatchSearch.trim().toLowerCase();
  return [...batchRecords].filter((b:any)=>{
   const gender=String(b.gender_group||"").toLowerCase(),group=String(b.role_group||"").toLowerCase();
   const venue=venueRecords.find((v:any)=>v.id===b.venue_id)?.name||"Not assigned";
   const matchesGender=trainingBatchGenderFilter==="all"||gender===trainingBatchGenderFilter.toLowerCase();
   const matchesGroup=trainingBatchGroupFilter==="all"||(trainingBatchGroupFilter==="pres"?(group.includes("pres")||group.includes("senior")):(group.includes("apo")||group.includes("po")));
   return matchesGender&&matchesGroup&&(!q||[b.batch_number,b.training_date,b.role_group,b.gender_group,venue].join(" ").toLowerCase().includes(q));
  }).sort((a:any,b:any)=>{
   const genderRank=(x:any)=>String(x.gender_group||"").toLowerCase().startsWith("m")?0:String(x.gender_group||"").toLowerCase().startsWith("f")?1:2;
   return genderRank(a)-genderRank(b)||String(a.batch_number??"").localeCompare(String(b.batch_number??""),undefined,{numeric:true,sensitivity:"base"})||String(a.training_date||"").localeCompare(String(b.training_date||""));
  });
 },[batchRecords,participantRecords,venueRecords,trainingBatchGenderFilter,trainingBatchGroupFilter,trainingBatchSearch]);
 function exportTrainingBatches(){
  const rows=trainingBatchView.map((b:any)=>({Batch:b.batch_number??"",Date:b.training_date||"", "Role Group":b.role_group||"",Gender:b.gender_group||"",Venue:venueRecords.find((v:any)=>v.id===b.venue_id)?.name||b.batch_data?.venue_name||"Not assigned","Master Trainer(s)":[b.batch_data?.master_trainer_name,b.batch_data?.second_master_trainer_name].filter(Boolean).join(" / ")||trainerRecords.filter((t:any)=>[b.batch_data?.master_trainer_id,b.batch_data?.second_master_trainer_id].includes(t.id)).map((t:any)=>t.name).filter(Boolean).join(" / ")||"Not assigned",Capacity:b.capacity??"",Participants:participantRecords.filter((p:any)=>p.batch_id===b.id).length,"Missing Staff":b.batch_data?.missing_staff_count??0}));
  const ws=XLSX.utils.json_to_sheet(rows.length?rows:[{Information:"No batches match the selected filters"}]);
  ws["!cols"]=[{wch:12},{wch:14},{wch:28},{wch:12},{wch:28},{wch:36},{wch:12},{wch:14},{wch:16}];
  if(rows.length)ws["!autofilter"]={ref:"A1:I"+(rows.length+1)};
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Training Batches");
  XLSX.writeFile(wb,"Training_Batches_"+(activeDistrict?.code||"District")+".xlsx");
  setNotice("Exported "+rows.length+" training batches using the current table filters.");
 }
 function exportCurrentReport(){const wb=XLSX.utils.book_new();const data=reportRows.map((r:any)=>({...r}));const ws=XLSX.utils.json_to_sheet(data.length?data:[{Status:"No records currently available"}]);XLSX.utils.book_append_sheet(wb,ws,section.slice(0,31));XLSX.writeFile(wb,(section.replace(/[^a-z0-9]+/gi,"_")||"Report")+"_"+(activeDistrict?.code||"district")+".xlsx");}
 const filteredReportRows=reportRows.filter((r:any)=>{const q=reportSearch.trim().toLowerCase();const t=reportTehsil.trim().toLowerCase();const values=Object.values(r).join(" ").toLowerCase();return (!q||values.includes(q))&&(!t||String(r.Tehsil||"").toLowerCase()===t);});
 const trainingPlanDetailRows=useMemo(()=>{
  const isPres=section==="Training Plan - Pres & Sr APO";
  if(!isPres&&section!=="Training Plan - APO & PO")return [];
  const roleGroup=isPres?"Presiding / Senior APO":"APO + PO combined";
  const plans=trainingPlanRecords.filter((p:any)=>{const type=String(p.plan_type||"").toLowerCase();return isPres?type==="presiding_srapo":type==="apo_po";});
  const planIds=new Set(plans.map((p:any)=>p.id));
  const activeParticipants=participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase()));
  const fmt=(v:any)=>v?String(v).slice(0,10):"—";
  return batchRecords
   .filter((b:any)=>b.role_group===roleGroup&&planIds.has(b.plan_id)&&String(b.batch_data?.generation_status||"Active").toLowerCase()!=="superseded")
   .sort((a:any,b:any)=>String(a.gender_group||"").localeCompare(String(b.gender_group||""))||String(a.training_date||"").localeCompare(String(b.training_date||""))||Number(a.batch_number||0)-Number(b.batch_number||0))
   .map((b:any,i:number)=>{
    const people=activeParticipants.filter((p:any)=>p.batch_id===b.id);
    const roleCount=(role:string)=>people.filter((p:any)=>String(p.participant_data?.role||"").trim().toLowerCase()===role.toLowerCase()).length;
    const pres=roleCount("Presiding Officer"),sr=roleCount("Senior APO"),apo=roleCount("APO"),po=roleCount("PO");
    const bd=b.batch_data||{},venue=venueRecords.find((v:any)=>v.id===b.venue_id);
    const trainerNames=[bd.master_trainer_name,bd.second_master_trainer_name].filter(Boolean).join(" / ")||trainerRecords.filter((t:any)=>[bd.master_trainer_id,bd.second_master_trainer_id].includes(t.id)).map((t:any)=>t.name).filter(Boolean).join(" / ");
    const required=Number(bd.required_seats??b.capacity??0),assigned=people.length,missing=Math.max(Number(bd.missing_staff_count||0),required>assigned?required-assigned:0);
    const hasTrainer1=!!(bd.master_trainer_id||bd.master_trainer_name),hasTrainer2=!!(bd.second_master_trainer_id||bd.second_master_trainer_name);
    const status=missing>0?"STAFF SHORTAGE: "+missing+" missing of "+required+" required":(isPres&&!(hasTrainer1&&hasTrainer2))?"TRAINER PAIR REQUIRED (TWO TRAINERS OF SAME GENDER)":bd.trainer_assignment_status==="Trainer Required"?"TRAINER REQUIRED":"OK";
    const base={Sr:i+1,Gender:b.gender_group||"—",Batch:b.batch_number??"—",District:activeDistrict?.name||"—",Tehsil:"All tehsils",Constituency:"All constituencies in district",Date:fmt(b.training_date)+(bd.end_date&&bd.end_date!==b.training_date?" to "+fmt(bd.end_date):""),Trainings:Number(bd.duration_days||1),MasterTrainers:trainerNames||"Not assigned",Venue:[venue?.name||bd.venue_name,venue?.classroom||bd.classroom].filter(Boolean).join(" — ")||"Not assigned",Status:status};
    return isPres?{...base,MPres:roleCount("Presiding Officer"),FPres:0,TotalPres:pres,MSrAPO:roleCount("Senior APO"),FSrAPO:0,TotalSrAPO:sr,GrandTotal:assigned,Required:required,Assigned:assigned}:{...base,MAPO:apo,FAPO:0,TotalAPO:apo,MPO:po,FPO:0,TotalPO:po,GrandTotal:assigned,Required:required,Assigned:assigned};
   });
 },[section,trainingPlanRecords,batchRecords,participantRecords,venueRecords,trainerRecords,activeDistrict]);
 const proformaASummary=useMemo(()=>{const m=new Map<string,any>();(reportRows||[]).forEach((r:any)=>{if(!("RegisteredVoters" in r))return;const t=String(r.Tehsil||"Unspecified");const x=m.get(t)||{Tehsil:t,PollingStations:0,RegisteredVoters:0,BallotPapers:0,BallotBooks:0};x.PollingStations++;x.RegisteredVoters+=Number(r.RegisteredVoters||0);x.BallotPapers+=Number(r.BallotPapers||0);x.BallotBooks+=Number(r.BallotBooks||0);m.set(t,x);});return [...m.values()].sort((a,b)=>a.Tehsil.localeCompare(b.Tehsil));},[reportRows]);
 const proformaBSummary=useMemo(()=>{const m=new Map<string,any>();(reportRows||[]).forEach((r:any)=>{if(!("General" in r))return;const t=String(r.Tehsil||"Unspecified");const x=m.get(t)||{Tehsil:t,PollingStations:0,TotalVoters:0,General:0,Women:0,PeasantWorker:0,Youth:0,Minority:0,TotalBooks:0};x.PollingStations++;for(const k of ["TotalVoters","General","Women","PeasantWorker","Youth","Minority","TotalBooks"])x[k]+=Number(r[k]||0);m.set(t,x);});return [...m.values()].sort((a,b)=>a.Tehsil.localeCompare(b.Tehsil));},[reportRows]);
 const packingInvoiceRows=useMemo(()=>{const rows=(reportRows||[]).filter((r:any)=>"BallotPapers" in r&&"BallotBooks" in r&&"PollingStation" in r);return packingTehsil?rows.filter((r:any)=>String(r.Tehsil||"")===packingTehsil):rows;},[reportRows,packingTehsil]);
 const packingInvoiceCurrent=packingInvoiceRows[Math.min(packingIndex,Math.max(0,packingInvoiceRows.length-1))];
 const districtName=activeDistrict?.name||String(rows[0]?.District||"District");
 const form3VisibleGroups=form3CouncilGroups.filter((g:any)=>(!reportTehsil||String(g.tehsil)===reportTehsil)&&(!reportSearch||[g.tehsil,g.name,g.number,g.type,...g.stations.map((x:any)=>x.stationName)].join(" ").toLowerCase().includes(reportSearch.toLowerCase())));
 function printEmsDocument(mode:string){document.body.classList.add(mode);const cleanup=()=>document.body.classList.remove(mode);window.addEventListener("afterprint",cleanup,{once:true});window.print();}
 const showDemand=rows.length?demand:0;
 const lgeNavigation=[
  {title:"",pages:[{label:"Master Dashboard",section:"Overview"}]},
  {title:"Settings & Basic Data",pages:[
   {label:"Settings & Rules",section:"Settings & Rules"},
   {label:"DATA Import (Blocks)",section:"DATA Import"},
   {label:"Tehsils Register",section:"Tehsils Register"},
   {label:"Councils (NC / VC)",section:"Councils (NC/VC)"},
   {label:"Census Blocks Register",section:"Census Blocks (unique)"},
   {label:"Upload New District",section:"Upload New District"},
   {label:"Download Templates",section:"Download Templates"},
   {label:"Checks & Validation",section:"Checks (validation)"},
   {label:"Problems / Issues List",section:"Problems list"},
   {label:"About / User Guide",section:"About / Guide"}
  ]},
  {title:"Polling Station",pages:[
   {label:"Polling Station Register & Block Transfers",section:"Polling Stations"},
   {label:"Staff Station Feed",section:"Staff Stations Feed"}
  ]},
  {title:"Ballot Paper",pages:[
   {label:"Form-III (Council)",section:"Form-III (Council)"},
   {label:"Form-III (Per Station)",section:"Form-III Per Station"},
   {label:"Proforma-A (Mayor / Chairman)",section:"Proforma-A (Mayor/Chairman Ballot)"},
   {label:"Proforma-B (5 Categories)",section:"Proforma-B (5 Categories Ballot)"}
  ]},
  {title:"Duty & Session",pages:[
   {label:"Staffing Demand / Duty Sessions",section:"Staff Demand"},
   {label:"Tehsil Duty Summary",section:"Tehsil Duty Summary"},
   {label:"Tehsil Summary",section:"Tehsil Summary"}
  ]},
  {title:"Packing & Invoice",pages:[
   {label:"Packing Data",section:"Packing-Data"},
   {label:"Packing Invoice (Form-XIII)",section:"Packing-Invoice (Form-XIII)"},
   {label:"Tehsil Export",section:"Tehsil Export (Electoral Area Detail)"}
  ]},
  {title:"Training",pages:[
   {label:"Staff Training Register",section:"Staff Data"},
   {label:"Master Trainers",section:"Master Trainers"},
   {label:"Training Venues",section:"Training Venues"},
   {label:"Training Dashboard",section:"Training Dashboard"},
   {label:"Training Plans — Presiding / Sr APO",section:"Training Plan - Pres & Sr APO"},
   {label:"Training Plans — APO / PO",section:"Training Plan - APO & PO"},
   {label:"Training Batches",section:"Training Batches"},
   {label:"Training Attendance",section:"Training Attendance"},
   {label:"Tehsil Absent Staff Summary",section:"Tehsil Absent Staff Summary"},
   {label:"Training Shortage Report",section:"Training Shortage Report"},
   {label:"Batch Detail Summary",section:"Batches Detail Summary"},
   {label:"Pairs — Presiding / Sr APO",section:"Pairs - Pres & Sr APO"},
   {label:"Pairs — APO / PO",section:"Pairs - APO & PO"},
   {label:"Presiding / Sr APO Batches (Male)",section:"Batches of PROs & Sr.APOs (Male)"},
   {label:"Presiding / Sr APO Batches (Female)",section:"Batches of PROs & Sr.APOs (Female)"},
   {label:"APO / PO Batches (Male)",section:"Batches of APOs & POs (Male)"},
   {label:"APO / PO Batches (Female)",section:"Batches of APOs & POs (Female)"}
  ]},
  {title:"Election Duty",pages:[
   {label:"Staff Register",section:"Staff Data"},
   {label:"Auto Duty Assignments",section:"Duty Assignments"},
   {label:"Manual Duty Adjustment",section:"Duty Assignments"},
   {label:"Form-I — Polling Staff List",section:"Form-I — List of Polling Staff"},
   {label:"Form-II — Appointment Orders",section:"Form-II — Appointment Orders"},
   {label:"Emergency / Reserve Staff",section:"Reserve Staff"},
   {label:"Unassigned Staff / Vacant Posts",section:"Vacant Posts"},
   {label:"Vacant Stations",section:"Vacant Stations"},
   {label:"Staff Assignment Format",section:"Staff Assignment Format"},
   {label:"Staffing Gap Analysis",section:"Staffing Gap Analysis"},
   {label:"Cross-Tehsil Assignments",section:"Cross-Tehsil Assignments"}
  ]},
  {title:"System Tools",pages:[
   {label:"Backup & Restore / Export All",section:"Export All"}
  ]}
 ];
 if(!session)return <div className="auth-screen"><div className="auth-card"><div className="brand-mark">E</div><h1>KPK Election EMS</h1><p>Secure district access · Supabase cloud database</p><label>Email address<input value={email} onChange={e=>setEmail(e.target.value)} type="email" placeholder="Your authorized account email"/></label><button className="btn primary" disabled={busy} onClick={sendLogin}>{busy?"Sending…":"Send secure sign-in link"}</button><small>Only authorized EMS accounts can access district records.</small><div className="notice">{notice}</div></div></div>;
 return <div className="app"><aside className="sidebar"><div className="brand"><div className="brand-mark">E</div><div><b>KPK Election</b><small>Management System</small></div></div><div className="district-label">ELECTION WORKSPACE</div><div style={{padding:"0 12px 10px"}}><div style={{background:"rgba(255,255,255,.08)",border:"1px solid rgba(255,255,255,.16)",borderRadius:9,padding:"10px 12px",color:"#fff",fontSize:13,fontWeight:700}}>Local Government Election (LGE)</div><div style={{fontSize:10,opacity:.65,color:"#fff",padding:"6px 2px 0"}}>General Election will be a separate workspace</div></div><div className="district-label">ACTIVE DISTRICT</div><select className="district-select" value={districtId} onChange={e=>setDistrictId(e.target.value)}>{districts.map(d=><option key={d.id} value={d.id}>{d.name}</option>)}</select><nav>{lgeNavigation.map(group=><div className="nav-group" key={group.title} style={{marginBottom:12}}>{group.title&&<div className="nav-group-title" style={{fontSize:11,fontWeight:700,textTransform:"uppercase",letterSpacing:".07em",padding:"10px 14px 3px",opacity:.78}}>{group.title}</div>}{group.pages.map(item=><button key={item.label} className={section===item.section?"nav active":"nav"} onClick={()=>setSection(item.section)}>{item.label}</button>)}</div>)}</nav><div className="side-foot"><span className="dot"></span> Supabase connected<small>{session.user.email}</small><button className="signout" onClick={()=>supabase.auth.signOut()}>Sign out</button></div></aside>
 <main className="main"><header><div><div className="eyebrow">ELECTION OPERATIONS / CLOUD DATABASE</div><h1>{section}</h1></div><div className="header-actions"><span className="local-pill">POSTGRESQL LIVE</span><button className="btn light" disabled={busy} onClick={exportDistrictWorkbook}>Export District Workbook</button><button className="btn light" onClick={loadDistrictData}>Refresh data</button></div></header><div className="notice">{notice}</div>
 {section==="Settings & Rules"&&<div className="panel"><div className="panel-head"><div><h3>Settings &amp; Rules</h3><p>District-specific form text, training schedule, staffing demand and BPS allocation settings. Changes are saved to Supabase and used by district pages.</p></div><div className="header-actions"><button className="btn light" disabled={busy||!districtId} onClick={exportSettingsWorkbook}>Export All Settings</button><button className="btn primary" disabled={busy} onClick={saveSettingsAndRules}>{busy?"Saving…":"Save Settings & Rules"}</button></div></div>{isGlobalAdmin&&<div className="panel" style={{marginBottom:18}}><div className="panel-head"><div><h3>Super Admin — Global Defaults &amp; Rule Locks</h3><p>These defaults apply to every district unless a district has its own override. Locking a key prevents district users from changing or overriding it.</p></div><span className="tag">SUPER ADMIN</span></div><div className="table-wrap"><table><thead><tr><th>Setting key</th><th>Global default value</th><th>Locked for all districts</th></tr></thead><tbody>{Object.entries(globalSettingsDraft).map(([key,d])=><tr key={key}><td>{key}</td><td><input value={d.value} onChange={e=>setGlobalSettingsDraft(p=>({...p,[key]:{...p[key],value:e.target.value}}))}/></td><td><label><input type="checkbox" checked={d.locked} onChange={e=>setGlobalSettingsDraft(p=>({...p,[key]:{...p[key],locked:e.target.checked}}))}/> Lock</label></td></tr>)}</tbody></table></div><div className="new-district-row"><input placeholder="New global setting key (e.g. training:include_sunday)" value={newGlobalKey} onChange={e=>setNewGlobalKey(e.target.value)}/><input placeholder="Default value (JSON or text)" value={newGlobalValue} onChange={e=>setNewGlobalValue(e.target.value)}/><button className="btn primary" disabled={busy||!newGlobalKey.trim()} onClick={saveGlobalSettings}>Save Global Defaults</button><button className="btn light" disabled={busy} onClick={saveGlobalSettings}>Save Changes / Locks</button></div></div>}{!isGlobalAdmin&&globalSettings.length>0&&<div className="notice">Global policy defaults are active. Settings marked as locked can only be changed by the Super Admin.</div>}<div className="panel-head"><h3>Election / Form-III / Form-II Settings</h3><button className="btn light" disabled={busy} onClick={()=>editMasterRecord("District Settings")}>Add Setting</button></div><div className="settings-grid">{Object.entries(settingsDraft).filter(([key])=>!key.startsWith("allocation:")).map(([key,value])=><div key={key} className="setting-field"><span>{key}</span><textarea rows={String(value).length>90?3:1} value={value} disabled={isSettingLocked(key)} onChange={e=>setSettingsDraft(p=>({...p,[key]:e.target.value}))}/><small>{isSettingLocked(key)?"Locked by Super Admin":hasDistrictSetting(key)?"District override":"Using global default"}</small><button className="btn danger" disabled={busy||isSettingLocked(key)||!hasDistrictSetting(key)} onClick={()=>deleteSetting(key)}>Remove district override</button></div>)}</div><div className="panel-head"><h3>Staff Eligibility &amp; Allocation Settings</h3><span className="tag">District overrides · Global defaults</span></div><p className="hint">These values define the BPS eligibility thresholds and allocation priorities. The Super Admin can set a global default and lock it for every district.</p><div className="settings-grid">{Object.entries(settingsDraft).filter(([key])=>key.startsWith("allocation:")).map(([key,value])=><div key={key} className="setting-field"><span>{key.replace("allocation:","").replaceAll("_"," ")}</span><input value={value} disabled={isSettingLocked(key)} onChange={e=>setSettingsDraft(p=>({...p,[key]:e.target.value}))}/><small>{isSettingLocked(key)?"Locked by Super Admin":hasDistrictSetting(key)?"District override":"Using global default"}</small><button className="btn danger" disabled={busy||isSettingLocked(key)||!hasDistrictSetting(key)} onClick={()=>deleteSetting(key)}>Remove district override</button></div>)}</div><div className="panel-head"><h3>Training Schedule Settings</h3><button className="btn light" disabled={busy} onClick={()=>editMasterRecord("Training Settings")}>Add Training Setting</button></div><div className="notice">Permanent allocation rule: after Presiding Officer and Senior APO requirements are filled, surplus BPS 16 staff can be assigned to APO seats. This setting is saved in the district database.</div><div className="setting-field"><span>Allow surplus BPS 16 staff to fill APO training seats</span><label><input type="checkbox" checked={String(trainingDraft.allow_bps16_surplus_for_apo??"true").toLowerCase()==="true"} disabled={isSettingLocked("training:allow_bps16_surplus_for_apo")} onChange={e=>setTrainingDraft(p=>({...p,allow_bps16_surplus_for_apo:String(e.target.checked)}))}/> Enabled</label><small>{isSettingLocked("training:allow_bps16_surplus_for_apo")?"Locked by Super Admin":hasDistrictSetting("training:allow_bps16_surplus_for_apo")?"Saved district rule":"Default enabled; save to persist for this district"}</small></div><div className="settings-grid">{Object.entries(trainingDraft).filter(([key])=>key!=="allow_bps16_surplus_for_apo").map(([key,value])=><div key={key} className="setting-field"><span>{key.replaceAll("_"," ")}</span><input type={key.includes("date")?"date":key.includes("start")||key.includes("end")?"time":"text"} value={value} disabled={isSettingLocked("training:"+key)} onChange={e=>setTrainingDraft(p=>({...p,[key]:e.target.value}))}/><small>{isSettingLocked("training:"+key)?"Locked by Super Admin":hasDistrictSetting("training:"+key)?"District override":"Using global default"}</small><button className="btn danger" disabled={busy||isSettingLocked("training:"+key)||!hasDistrictSetting("training:"+key)} onClick={()=>deleteSetting("training:"+key)}>Remove district override</button></div>)}</div><h3>Training Programme Definitions</h3><div className="header-actions"><button className="btn primary" disabled={busy} onClick={()=>editMasterRecord("Training Plans")}>Add Training Plan</button><span className="tag">{trainingPlanRecords.length} plans</span></div><div className="table-wrap"><table><thead><tr><th>Plan Type</th><th>Name</th><th>Start</th><th>End</th><th>Duration</th><th>Capacity</th><th>Actions</th></tr></thead><tbody>{trainingPlanRecords.map((p:any)=><tr key={p.id}><td>{p.plan_type}</td><td>{p.name}</td><td>{p.start_date||"—"}</td><td>{p.end_date||"—"}</td><td>{p.duration_days??"—"}</td><td>{p.batch_capacity??"—"}</td><td><div className="header-actions"><button className="btn light" onClick={()=>editMasterRecord("Training Plans",p)}>Edit</button><button className="btn danger" disabled={busy} onClick={()=>deleteMasterRecord("Training Plans",p)}>Delete</button></div></td></tr>)}</tbody></table>{!trainingPlanRecords.length&&<div className="empty">No training programme definitions have been imported.</div>}</div><div className="panel-head"><h3>Staffing Demand Rules</h3><button className="btn light" disabled={busy} onClick={()=>editMasterRecord("Demand Rules")}>Add Demand Rule</button></div><p className="hint">These are the active calculation rules imported for this district. Upload corrected rules from the Demand Rules page; the dashboard recalculates from the active rules.</p><div className="table-wrap"><table><thead><tr><th>Duty Role</th><th>Station Type</th><th>Gender</th><th>Basis</th><th>Posts / Unit</th><th>Adjustment</th><th>Rule Note</th><th>Status</th><th>Super Admin Lock</th><th>Actions</th></tr></thead><tbody>{ruleRecords.map((r:any,i:number)=>{const d={...(r.rule_data||r),...(ruleEdits[r.id]||{})};return <tr key={r.id||i}><td><input disabled={!!r.is_locked&&!isGlobalAdmin} value={d["Duty Role"]||r.role||""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Duty Role"]:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} value={d["Station Type"]||r.station_type||""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Station Type"]:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} value={d["Required Gender"]||r.gender||""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Required Gender"]:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} value={d.Basis||r.basis||""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),Basis:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} type="number" value={d["Posts per Unit"]??r.per_unit??""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Posts per Unit"]:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} type="number" value={d["Adjustment per Station"]??r.adjustment??""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Adjustment per Station"]:e.target.value}}))}/></td><td><input disabled={!!r.is_locked&&!isGlobalAdmin} value={d["Rule Note"]||""} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),["Rule Note"]:e.target.value}}))}/></td><td><select disabled={!!r.is_locked&&!isGlobalAdmin} value={d.is_active===false?"Inactive":"Active"} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),is_active:e.target.value==="Active"}}))}><option>Active</option><option>Inactive</option></select></td><td><label><input type="checkbox" disabled={!isGlobalAdmin} checked={!!(ruleEdits[r.id]?.is_locked??r.is_locked)} onChange={e=>setRuleEdits(p=>({...p,[r.id]:{...(p[r.id]||{}),is_locked:e.target.checked}}))}/> Lock</label></td><td><div className="header-actions"><button className="btn light" disabled={!!r.is_locked&&!isGlobalAdmin} onClick={()=>editMasterRecord("Demand Rules",r)}>Edit</button><button className="btn danger" disabled={busy||!!r.is_locked&&!isGlobalAdmin} onClick={()=>deleteMasterRecord("Demand Rules",r)}>Delete</button></div></td></tr>;})}</tbody></table>{!ruleRecords.length&&<div className="empty">No district demand rules have been imported yet.</div>}</div><h3>BPS Allocation Rules</h3><ul className="rule-list"><li>BPS 16 and above: Presiding Officer and Senior APO posts first.</li><li>BPS 7–15: APO and PO posts after senior roles.</li><li>Surplus BPS 16+ staff may fill remaining APO / PO vacancies.</li><li>Male staff are assigned only to male posts; female staff only to female posts.</li><li>Home-Tehsil staff are used before eligible cross-Tehsil staff.</li><li>Unclear or nonnumeric BPS values are preserved and flagged, never guessed.</li></ul></div>}
 {section==="Upload New District"&&<div className="panel"><h3>Upload New District</h3><p>Create a district workspace first, or select an existing district from the left sidebar. Each district has isolated records.</p><div className="new-district-row"><input placeholder="New district name" value={newDistrictName} onChange={e=>setNewDistrictName(e.target.value)}/><input placeholder="Unique code e.g. PES" value={newDistrictCode} onChange={e=>setNewDistrictCode(e.target.value)}/><button className="btn primary" disabled={busy||!newDistrictName.trim()||!newDistrictCode.trim()} onClick={createDistrict}>Create District</button></div><p>Then upload each source workbook below. Upload DATA, Staff, Master Trainers, Venues, Demand Rules, Training Plans and both settings workbooks here. Existing records are incrementally updated by identity; omitted rows are not deleted.</p><div className="warning-note">Before replacing an existing district dataset, download a backup. Do not clear a district unless you intend to remove its operational records and history.</div><div className="upload-cards">{["DATA Import","Staff Data","Master Trainers","Training Venues","Demand Rules","Training Plans","District Settings","Training Settings"].map(kind=>{const cfg=kind==="DATA Import"?null:uploadConfig[kind];return <div className="upload-card" key={kind}><h3>{kind}</h3><p>{cfg?.description||"Import polling station and census block source data for the selected district."}</p><div className="upload-actions">{cfg?<><button className="btn light" onClick={()=>downloadUploadTemplate(kind)}>Download Template</button><label className="btn primary">Choose File<input hidden type="file" accept=".xlsx,.xls,.csv" onChange={e=>prepareUpload(e.target.files?.[0],kind)}/></label><button className="btn light" disabled={!(uploadRows[kind]||[]).length} onClick={()=>{setSection(kind);setNotice("Review the "+kind+" preview below before importing.");}}>Review Preview ({(uploadRows[kind]||[]).length})</button></>:<><button className="btn light" onClick={downloadTemplate}>Download DATA Template</button><label className="btn primary">Choose DATA File<input hidden type="file" accept=".xlsx,.xls,.csv" onChange={e=>importData(e.target.files?.[0])}/></label></>}</div></div>;})}</div><div className="hint">After choosing a file, use the corresponding module page to inspect the preview and click Import. Importing does not generate duty assignments or training batches automatically.</div></div>}
 {section==="Download Templates"&&<div className="panel"><h3>Download Templates</h3><p>Blank Excel templates for all source tables. Each file includes the exact import headings.</p><div className="template-grid">{["DATA Import","Staff Data","Master Trainers","Training Venues","Demand Rules","Training Plans","District Settings","Training Settings"].map(kind=><div className="template-card" key={kind}><h3>{kind}</h3><p>{kind==="DATA Import"?"Polling stations, councils, blocks, booths and voters.":uploadConfig[kind]?.description}</p><button className="btn primary" onClick={()=>kind==="DATA Import"?downloadTemplate():downloadUploadTemplate(kind)}>Download {kind} Template</button></div>)}</div></div>}
 {section==="About / Guide"&&<div className="panel"><h3>KPK Local Government Election Management System</h3><p>This application uses Supabase PostgreSQL for district-isolated records. Upload original source tables, review checks, calculate summaries and only then generate duty assignments and training schedules.</p><h3>Recommended workflow</h3><ol><li>Select the district.</li><li>Upload DATA (census blocks / polling stations).</li><li>Upload Staff Data, Master Trainers and Training Venues.</li><li>Review and configure all demand rules, training programme definitions and district/training settings in Settings &amp; Rules.</li><li>Open Checks (validation) and resolve important issues.</li><li>Review the Master Dashboard, then calculate staffing demand and assignments.</li><li>Generate training batches only after duty assignments are verified.</li></ol><h3>Important distinction</h3><p>Training Plans are programme definitions (Presiding/Sr APO and APO/PO). They are not scheduled batches. Batches are generated separately from actual assigned training participants, gender, dates, room capacity and trainer availability.</p><h3>Data preservation</h3><p>Source values are retained. The system does not guess BPS values, invent staff assignments, or mark attendance before it is recorded.</p></div>}
 {section==="Checks (validation)"&&<div className="panel"><div className="panel-head"><div><h3>Checks (validation)</h3><p>Review these checks before using staffing, training or official reports.</p></div><button className="btn light" onClick={loadDistrictData}>Run Checks Again</button></div><div className="cards"><Metric label="Polling stations" value={stations.length}/><Metric label="Census blocks" value={rows.length}/><Metric label="Staff records" value={staffRecords.length}/><Metric label="Master trainers" value={trainerRecords.length}/><Metric label="Training venues" value={venueRecords.length}/><Metric label="Demand rules" value={ruleRecords.length}/></div>{allocationConflicts.length>0&&<div className="issue-box"><b>Block allocation conflicts detected: {allocationConflicts.length}</b>{allocationConflicts.map((x:any,i:number)=><div key={i}><b>{x.blockCode}</b> — {x.reason}. Stations: {x.stations}</div>)}</div>}<div className="table-wrap"><table><thead><tr><th>Check</th><th>Result</th><th>Status</th></tr></thead><tbody>{[{label:"District selected",n:districtId?1:0,ok:!!districtId},{label:"Polling stations imported",n:stations.length,ok:stations.length>0},{label:"Staff roster imported",n:staffRecords.length,ok:staffRecords.length>0},{label:"Master trainers imported",n:trainerRecords.length,ok:trainerRecords.length>0},{label:"Training venues imported",n:venueRecords.length,ok:venueRecords.length>0},{label:"Demand rules imported",n:ruleRecords.length,ok:ruleRecords.length>0},{label:"Block gender-segment allocation conflicts",n:allocationConflicts.length,ok:allocationConflicts.length===0},{label:"Unique census blocks linked",n:counts.allocatedBlocks,ok:counts.blocks>0&&counts.allocatedBlocks===counts.blocks},{label:"Training programme definitions imported",n:opsCounts.plans,ok:opsCounts.plans>=2},{label:"Staff with missing CNIC",n:staffRecords.filter(r=>!String(r.cnic||"").trim()).length,ok:staffRecords.length>0&&staffRecords.every(r=>String(r.cnic||"").trim())},{label:"Staff with invalid CNIC length",n:staffRecords.filter(r=>{const v=String(r.cnic||"").replace(/\D/g,"");return v.length>0&&v.length!==13;}).length,ok:staffRecords.length>0&&staffRecords.every(r=>{const v=String(r.cnic||"").replace(/\D/g,"");return v.length===13;})},{label:"Duplicate staff CNICs",n:(()=>{const m=new Map<string,number>();staffRecords.forEach(r=>{const v=String(r.cnic||"").replace(/\D/g,"");if(v)m.set(v,(m.get(v)||0)+1);});return [...m.values()].filter(v=>v>1).reduce((a,b)=>a+b,0);})(),ok:staffRecords.length>0&&new Set(staffRecords.map(r=>String(r.cnic||"").replace(/\D/g,"")).filter(Boolean)).size===staffRecords.length},{label:"Staff missing Tehsil link",n:staffRecords.filter(r=>!r.tehsil_id).length,ok:staffRecords.length>0&&staffRecords.every(r=>!!r.tehsil_id)},{label:"Staff with nonnumeric BPS",n:staffRecords.filter(r=>{const v=String(r.bps_text??"").trim();return v!==""&&!Number.isInteger(Number(v));}).length,ok:staffRecords.length>0&&staffRecords.every(r=>{const v=String(r.bps_text??"").trim();return v!==""&&Number.isInteger(Number(v));})},{label:"Master trainers without gender",n:trainerRecords.filter(r=>!String(r.gender||"").trim()).length,ok:trainerRecords.length>0&&trainerRecords.every(r=>String(r.gender||"").trim())},{label:"Training venues with zero capacity",n:venueRecords.filter(r=>Number(r.capacity||0)<=0).length,ok:venueRecords.length>0&&venueRecords.every(r=>Number(r.capacity||0)>0)}].map(x=><tr key={x.label}><td>{x.label}</td><td>{x.n.toLocaleString()}</td><td><span className={x.ok?"status-ok":"status-warn"}>{x.ok?"OK":"Review"}</span></td></tr>)}</tbody></table></div><div className="hint">A Review status means the relevant source data is missing or needs attention. It does not mean a duty assignment or attendance record has been created.</div></div>}
 {section==="Problems list"&&<><div className="panel"><div className="panel-head"><div><h3>Import history</h3><p>Saved import runs for this district, including rejected rows and correction details.</p></div><button className="btn light" disabled={busy} onClick={loadDistrictData}>Refresh import history</button></div><div className="table-wrap"><table><thead><tr><th>Date</th><th>Import type</th><th>File</th><th>Rows</th><th>Status</th><th>Issues</th></tr></thead><tbody>{importHistory.map((item:any)=><tr key={item.id}><td>{item.created_at?new Date(item.created_at).toLocaleString():"—"}</td><td>{item.import_type}</td><td>{item.filename||"—"}</td><td>{item.row_count??0}</td><td>{item.status}</td><td>{persistentImportIssues.filter((x:any)=>x.import_id===item.id).length}</td></tr>)}</tbody></table>{!importHistory.length&&<div className="empty">No import history is recorded yet. New imports will be tracked here.</div>}</div></div><div className="panel"><div className="panel-head"><div><h3>Problems list</h3><p>Data quality warnings and unresolved import issues for the selected district.</p></div><input className="search-input" value={problemFilter} onChange={e=>setProblemFilter(e.target.value)} placeholder="Search problems…"/></div><div className="table-wrap"><table><thead><tr><th>Problem</th><th>Count / Detail</th><th>Recommended action</th></tr></thead><tbody>{[{label:"Staff missing CNIC",count:staffRecords.filter(r=>!r.cnic).length,action:"Correct CNIC in Staff Data source and re-upload."},{label:"Staff missing mobile",count:staffRecords.filter(r=>!r.mobile).length,action:"Correct mobile number in Staff Data source."},{label:"Staff without Tehsil link",count:staffRecords.filter(r=>!r.tehsil_id).length,action:"Match staff Tehsil name to the district Tehsil register."},{label:"Staff duplicate CNIC",count:(()=>{const m=new Map<string,number>();staffRecords.forEach(r=>{const k=String(r.cnic||"").replace(/\D/g,"");if(k)m.set(k,(m.get(k)||0)+1);});return [...m.values()].filter(n=>n>1).reduce((a,b)=>a+b,0);})(),action:"Resolve duplicate staff identity before assigning duties."},{label:"Nonnumeric BPS",count:staffRecords.filter(r=>{const v=String(r.bps_text??"").trim();return v!==""&&!Number.isInteger(Number(v));}).length,action:"Review source BPS; do not guess or auto-correct."},{label:"Polling stations with no linked blocks",count:Math.max(0,counts.stations-counts.linkedStations),action:"Review relational block-to-station allocations; station names are not reliable link keys."},{label:"Training programme definitions missing",count:Math.max(0,2-opsCounts.plans),action:"Upload the Presiding/Sr APO and APO/PO programme definitions."},{label:"Training batches not generated",count:opsCounts.batches===0?1:0,action:opsCounts.assignments===0?"Generate and save duty assignments first; then create the training schedule.": "Generate gender-specific scheduled batches from active assignments, reserve staff, saved plans, trainers and classrooms."},...persistentImportIssues.map((item:any)=>({label:(item.entity||"Import")+" · Excel row "+(item.row_number??"—"),count:1,action:item.message||"Review source row"})),...issues.map((detail,i)=>({label:"DATA import warning "+(i+1),count:1,action:detail})),...uploadWarnings.map((detail,i)=>({label:"Upload warning "+(i+1),count:1,action:detail}))].filter(x=>(x.count>0||x.label==="Training batches not generated")&&(!problemFilter||x.label.toLowerCase().includes(problemFilter.toLowerCase())||x.action.toLowerCase().includes(problemFilter.toLowerCase()))).map(x=><tr key={x.label}><td>{x.label}</td><td>{x.count.toLocaleString()}</td><td>{x.action}</td></tr>)}</tbody></table></div></div></>}
 {section==="Overview"&&<><div className="welcome"><div><div className="eyebrow pale">DISTRICT ELECTION DASHBOARD</div><h2>{activeDistrict?.name||"Select district"}</h2><p>Live summaries calculated from the district's polling-station and census-block records.</p><p className="hint">Staffing assignments, reserves and training attendance will be activated after verified staff/trainer/venue imports.</p></div><button className="btn white" onClick={()=>setSection("DATA Import")}>Manage primary DATA →</button></div>
 <div className="dash-section-title"><h2>Election overview</h2><span>Live PostgreSQL figures</span></div>
 <div className="cards dash-kpis"><Metric label="POLLING STATIONS" value={stations.length}/><Metric label="NC / VC COUNCILS" value={dashboard.councils}/><Metric label="NC COUNCILS" value={dashboard.ncCouncils}/><Metric label="VC COUNCILS" value={dashboard.vcCouncils}/><Metric label="SOURCE DATA ROWS" value={counts.allocations}/><Metric label="UNIQUE CENSUS BLOCKS" value={rows.length}/><Metric label="TEHSILS" value={dashboard.tehsils.length}/><Metric label="REGISTERED VOTERS" value={dashboard.totalVoters}/><Metric label="MALE VOTERS" value={dashboard.maleVoters}/><Metric label="FEMALE VOTERS" value={dashboard.femaleVoters}/><Metric label="TOTAL BOOTHS" value={dashboard.totalBooths}/><Metric label="PROFORMA-A BALLOT PAPERS" value={ballotSummary.total.ballotPapers}/><Metric label="PROFORMA-A BOOKS" value={ballotSummary.total.ballotBooks}/><Metric label="PROFORMA-B CATEGORY PAPERS" value={ballotSummary.total.categoryPapers}/><Metric label="PROFORMA-B BOOKS" value={ballotSummary.total.categoryBooks}/><Metric label="MALE BOOTHS" value={dashboard.maleBooths}/><Metric label="FEMALE BOOTHS" value={dashboard.femaleBooths}/><Metric label="REQUIRED STAFF POSTS" value={dashboard.demandTotal}/><Metric label="ELIGIBLE ACTIVE ASSIGNMENTS" value={operationalSummary.activeAssignments.length}/><Metric label="NEEDS ELIGIBILITY REVIEW" value={operationalSummary.ineligibleActiveAssignments}/><Metric label="CURRENT VACANCIES" value={operationalSummary.vacancyRows.reduce((n,r)=>n+r.total,0)}/><Metric label={reserveSummary.reservePercent+"% RESERVE TARGET"} value={reserveSummary.totalReserve}/><Metric label="STAFF ROSTER" value={opsCounts.staff}/><Metric label="MASTER TRAINERS" value={opsCounts.trainers}/><Metric label="TRAINING VENUES / ROOMS" value={opsCounts.venues}/><Metric label="PROJECTED TRAINING BATCHES" value={trainingProjection.totalBatches}/><Metric label="SAVED TRAINING BATCHES" value={opsCounts.batches}/><Metric label="TRAINING PRESENT" value={operationalSummary.present}/><Metric label="DATA ROWS NEEDING REVIEW" value={dashboard.dataIssues}/></div>
 <div className="panel dash-wide"><div className="panel-head"><div><h3>Master reconciliation — polling requirement vs eligible staff supply</h3><p>Calculated from this district's polling-station rules, configured reserve target, live staff register and saved duty appointments.</p></div></div>
  <div className="cards"><Metric label="POLLING DATA LINKS" value={counts.allocations}/><Metric label="POLLING STATIONS" value={stations.length}/><Metric label="DUTY POSTS REQUIRED" value={masterReconciliation.dutyRequired}/><Metric label={reserveSummary.reservePercent+"% RESERVE TARGET"} value={masterReconciliation.reserveRequired}/><Metric label="DUTY + RESERVE REQUIRED" value={masterReconciliation.totalRequired}/><Metric label="UPLOADED STAFF RECORDS" value={masterReconciliation.uploaded}/><Metric label="UNIQUE ELIGIBLE STAFF" value={masterReconciliation.eligible}/><Metric label="OVERALL SHORTAGE" value={masterReconciliation.overallShortage}/></div>
  <div className="table-wrap"><table><thead><tr><th>Duty posts required</th><th>Filled duty orders</th><th>Unique staff appointed</th><th>Calculated vacant duty posts</th><th>Duplicate appointment identities</th></tr></thead><tbody><tr><td>{masterReconciliation.dutyRequired.toLocaleString()}</td><td>{masterReconciliation.filledOrders.toLocaleString()}</td><td>{masterReconciliation.uniqueAppointed.toLocaleString()}</td><td><b>{masterReconciliation.appointmentVacancies.toLocaleString()}</b></td><td>{masterReconciliation.duplicateAppointmentRecords.toLocaleString()}</td></tr></tbody></table></div>
  <div className="dash-note">The database currently contains {masterReconciliation.filledOrders.toLocaleString()} active duty appointment records and {masterReconciliation.availableSavedReserve.toLocaleString()} saved available reserve records. Vacancies above are calculated as duty requirement minus active appointment slots; no separate Vacant Posts Register table is currently present in Supabase. Raw eligible staff minus duty-plus-reserve requirement: {masterReconciliation.rawSurplus.toLocaleString()} surplus. Gender-specific supply: Male {masterReconciliation.eligibleByGender.Male.toLocaleString()}, Female {masterReconciliation.eligibleByGender.Female.toLocaleString()}.</div>
 </div>
 <div className="panel dash-wide"><h3>Category-wise duty requirement &amp; {reserveSummary.reservePercent}% reserve shortfall</h3><p>Roster capacity is allocated to duty posts first, in Presiding Officer, Senior APO, APO and PO order. Remaining staff by gender are then applied once to reserve targets in the same order.</p><div className="table-wrap"><table><thead><tr><th rowSpan={2}>Staff category</th><th colSpan={2}>Duty required</th><th colSpan={2}>Projected duty shortfall</th><th colSpan={2}>{reserveSummary.reservePercent}% reserve target</th><th colSpan={2}>Reserve shortfall</th></tr><tr><th>Male</th><th>Female</th><th>Male</th><th>Female</th><th>Male</th><th>Female</th><th>Male</th><th>Female</th></tr></thead><tbody>{["Presiding Officer","Senior APO","APO","PO"].map(role=>{const m=masterReconciliation.categoryRows.find(x=>x.role===role&&x.gender==="Male"),f=masterReconciliation.categoryRows.find(x=>x.role===role&&x.gender==="Female");return <tr key={role}><td><b>{role}</b></td><td>{(m?.duty||0).toLocaleString()}</td><td>{(f?.duty||0).toLocaleString()}</td><td>{(masterReconciliation.dutyCapacityRows.find(x=>x?.role===role&&x?.gender==="Male")?.shortfall||0).toLocaleString()}</td><td>{(masterReconciliation.dutyCapacityRows.find(x=>x?.role===role&&x?.gender==="Female")?.shortfall||0).toLocaleString()}</td><td>{(m?.reserve||0).toLocaleString()}</td><td>{(f?.reserve||0).toLocaleString()}</td><td>{(m?.reserveShortfall||0).toLocaleString()}</td><td>{(f?.reserveShortfall||0).toLocaleString()}</td></tr>})}</tbody><tfoot><tr><th>District total</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Male").reduce((n,x)=>n+x.duty,0).toLocaleString()}</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Female").reduce((n,x)=>n+x.duty,0).toLocaleString()}</th><th>{masterReconciliation.dutyCapacityRows.filter(x=>x?.gender==="Male").reduce((n,x)=>n+(x?.shortfall||0),0).toLocaleString()}</th><th>{masterReconciliation.dutyCapacityRows.filter(x=>x?.gender==="Female").reduce((n,x)=>n+(x?.shortfall||0),0).toLocaleString()}</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Male").reduce((n,x)=>n+x.reserve,0).toLocaleString()}</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Female").reduce((n,x)=>n+x.reserve,0).toLocaleString()}</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Male").reduce((n,x)=>n+x.reserveShortfall,0).toLocaleString()}</th><th>{masterReconciliation.categoryRows.filter(x=>x.gender==="Female").reduce((n,x)=>n+x.reserveShortfall,0).toLocaleString()}</th></tr></tfoot></table></div><div className="dash-note">Eligibility is checked using a unique 13-digit CNIC, recognized Male/Female gender, numeric BPS 7 or above, and available status. This is a roster-capacity projection, not proof of issued appointment orders. The live appointment table remains the authority for filled duty orders.</div></div>
 <div className="panel dash-wide"><h3>District-wise polling, voters, booths &amp; personnel summary</h3><p>Reserve targets are calculated at district level by post and gender, then apportioned to Tehsils using largest-remainder allocation so Tehsil totals reconcile exactly to the district targets. Naib Qasid is excluded from staffing demand.</p><div className="table-wrap"><table><thead><tr><th rowSpan={2}>Name of Tehsil</th><th colSpan={3}>Tehsil Councils</th><th colSpan={3}>Registered voters</th><th colSpan={4}>Polling stations</th><th colSpan={3}>Polling booths</th><th colSpan={8}>Personnel — post &amp; gender wise</th><th rowSpan={2}>Total personnel</th><th colSpan={8}>{reserveSummary.reservePercent}% reserve — post &amp; gender wise</th><th rowSpan={2}>Total reserve</th><th rowSpan={2}>Total training required</th></tr><tr><th>VCs</th><th>NCs</th><th>Total</th><th>Male</th><th>Female</th><th>Total</th><th>Male</th><th>Female</th><th>Combined</th><th>Total</th><th>Male</th><th>Female</th><th>Total</th><th>Pres M</th><th>Pres F</th><th>Sr APO M</th><th>Sr APO F</th><th>APO M</th><th>APO F</th><th>PO M</th><th>PO F</th><th>Pres M</th><th>Pres F</th><th>Sr APO M</th><th>Sr APO F</th><th>APO M</th><th>APO F</th><th>PO M</th><th>PO F</th></tr></thead><tbody>{masterTehsilSummary.map(t=>{const maleStations=stations.filter(s=>String(s.source_data?.Tehsil||"").trim()===t.name&&String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="male").length;const femaleStations=stations.filter(s=>String(s.source_data?.Tehsil||"").trim()===t.name&&String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="female").length;const combinedStations=stations.filter(s=>String(s.source_data?.Tehsil||"").trim()===t.name&&String(s.station_type||s.source_data?.["PS Type (Male / Female / Combined)"]||"").toLowerCase()==="combined").length;return <tr key={t.name}><td><b>{t.name}</b></td><td>{t.vcCouncils}</td><td>{t.ncCouncils}</td><td>{t.totalCouncils}</td><td>{t.maleVoters.toLocaleString()}</td><td>{t.femaleVoters.toLocaleString()}</td><td>{(t.maleVoters+t.femaleVoters).toLocaleString()}</td><td>{maleStations}</td><td>{femaleStations}</td><td>{combinedStations}</td><td>{t.stations}</td><td>{t.maleBooths}</td><td>{t.femaleBooths}</td><td>{(t.maleBooths+t.femaleBooths)}</td><td>{t.presMale}</td><td>{t.presFemale}</td><td>{t.srapoMale}</td><td>{t.srapoFemale}</td><td>{t.apoMale}</td><td>{t.apoFemale}</td><td>{t.poMale}</td><td>{t.poFemale}</td><td>{t.reserve.presMale||0}</td><td>{t.reserve.presFemale||0}</td><td>{t.reserve.srapoMale||0}</td><td>{t.reserve.srapoFemale||0}</td><td>{t.reserve.apoMale||0}</td><td>{t.reserve.apoFemale||0}</td><td>{t.reserve.poMale||0}</td><td>{t.reserve.poFemale||0}</td><td>{t.totalReserve.toLocaleString()}</td><td><b>{t.trainingRequired.toLocaleString()}</b></td></tr>})}</tbody><tfoot><tr><th>District total</th><th>{dashboard.vcCouncils}</th><th>{dashboard.ncCouncils}</th><th>{dashboard.councils}</th><th>{dashboard.maleVoters.toLocaleString()}</th><th>{dashboard.femaleVoters.toLocaleString()}</th><th>{dashboard.totalVoters.toLocaleString()}</th><th>{dashboard.maleStations}</th><th>{dashboard.femaleStations}</th><th>{dashboard.combinedStations}</th><th>{stations.length}</th><th>{dashboard.maleBooths}</th><th>{dashboard.femaleBooths}</th><th>{dashboard.totalBooths}</th><th>{reserveSummary.categories.find(x=>x.role==="Presiding Officer"&&x.gender==="Male")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="Presiding Officer"&&x.gender==="Female")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="Senior APO"&&x.gender==="Male")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="Senior APO"&&x.gender==="Female")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="APO"&&x.gender==="Male")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="APO"&&x.gender==="Female")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="PO"&&x.gender==="Male")?.duty||0}</th><th>{reserveSummary.categories.find(x=>x.role==="PO"&&x.gender==="Female")?.duty||0}</th><th>{dashboard.demandTotal.toLocaleString()}</th>{["presMale","presFemale","srapoMale","srapoFemale","apoMale","apoFemale","poMale","poFemale"].map(k=><th key={k}>{masterTehsilSummary.reduce((n,t)=>n+Number(t.reserve[k]||0),0)}</th>)}<th>{masterTehsilSummary.reduce((n,t)=>n+t.totalReserve,0).toLocaleString()}</th><th>{masterTehsilSummary.reduce((n,t)=>n+t.trainingRequired,0).toLocaleString()}</th></tr></tfoot></table></div></div>
 <div className="panel dash-wide"><h3>Summary of DROs, ROs, AROs &amp; ballot papers — Tehsil / VC / NC wise</h3><p>Ballot quantities are calculated per polling station and then summed to Tehsil and council. DRO/RO/ARO counts are not shown as numeric values because the current Supabase schema has no DRO, RO or ARO register.</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Tehsil ballot papers</th><th>Tehsil books</th><th>VC ballot papers</th><th>NC ballot papers</th><th>VC books</th><th>NC books</th><th>VCs</th><th>NCs</th><th>Total councils</th></tr></thead><tbody>{ballotSummary.tehsils.map(t=>{const vc=ballotSummary.councils.filter(c=>c.tehsil===t.tehsil&&c.type==="VC"),nc=ballotSummary.councils.filter(c=>c.tehsil===t.tehsil&&c.type==="NC");return <tr key={t.tehsil}><td><b>{t.tehsil}</b></td><td>{t.ballotPapers.toLocaleString()}</td><td>{t.ballotBooks.toLocaleString()}</td><td>{vc.reduce((n,c)=>n+c.ballotPapers,0).toLocaleString()}</td><td>{nc.reduce((n,c)=>n+c.ballotPapers,0).toLocaleString()}</td><td>{vc.reduce((n,c)=>n+c.ballotBooks,0).toLocaleString()}</td><td>{nc.reduce((n,c)=>n+c.ballotBooks,0).toLocaleString()}</td><td>{vc.length}</td><td>{nc.length}</td><td>{vc.length+nc.length}</td></tr>})}</tbody><tfoot><tr><th>District total</th><th>{ballotSummary.total.ballotPapers.toLocaleString()}</th><th>{ballotSummary.total.ballotBooks.toLocaleString()}</th><th>{ballotSummary.vcBallotPapers.toLocaleString()}</th><th>{ballotSummary.ncBallotPapers.toLocaleString()}</th><th>{ballotSummary.vcBooks.toLocaleString()}</th><th>{ballotSummary.ncBooks.toLocaleString()}</th><th>{ballotSummary.vcCount}</th><th>{ballotSummary.ncCount}</th><th>{ballotSummary.vcCount+ballotSummary.ncCount}</th></tr></tfoot></table></div></div>
 <div className="dash-grid"><div className="panel dash-wide"><div className="panel-head"><div><h3>Tehsil-wise election summary</h3><p>Stations, councils, blocks, voters, booths and calculated staffing demand</p></div></div><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Stations</th><th>Councils</th><th>Blocks</th><th>Male voters</th><th>Female voters</th><th>Total voters</th><th>Male booths</th><th>Female booths</th><th>Required staff</th></tr></thead><tbody>{dashboard.tehsils.map(t=><tr key={t.name}><td><b>{t.name}</b></td><td>{t.stations}</td><td>{t.councils.size}</td><td>{t.blocks}</td><td>{t.maleVoters.toLocaleString()}</td><td>{t.femaleVoters.toLocaleString()}</td><td><b>{(t.maleVoters+t.femaleVoters).toLocaleString()}</b></td><td>{t.maleBooths}</td><td>{t.femaleBooths}</td><td>{t.demand.toLocaleString()}</td></tr>)}</tbody></table></div></div>
 <div className="panel"><h3>Polling station types</h3><p>Distribution by station classification</p><div className="dash-stat"><span>Male only</span><b>{dashboard.maleStations}</b></div><div className="dash-stat"><span>Female only</span><b>{dashboard.femaleStations}</b></div><div className="dash-stat"><span>Combined</span><b>{dashboard.combinedStations}</b></div><div className="dash-stat total"><span>Total stations</span><b>{stations.length}</b></div></div>
 <div className="panel"><h3>Staffing demand by role and gender</h3><p>Demand calculated using the current audited election rules</p><div className="table-wrap"><table><thead><tr><th>Role</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>{dashboard.roleTotals.map(r=><tr key={r.label}><td>{r.label}</td><td>{r.male.toLocaleString()}</td><td>{r.female.toLocaleString()}</td><td><b>{(r.male+r.female).toLocaleString()}</b></td></tr>)}</tbody></table></div><div className="dash-note">Demand is calculated from station and booth requirements. Assignment and vacancy figures use saved duty assignments; an imported roster alone is not treated as assigned staff.</div></div>
 <div className="panel"><h3>Data completeness</h3><p>Informational checks only; imported source records are not discarded.</p><div className="dash-stat"><span>Source DATA rows</span><b>{counts.allocations.toLocaleString()}</b></div><div className="dash-stat"><span>Unique census block codes</span><b>{rows.length.toLocaleString()}</b></div><div className="dash-stat"><span>Polling station records</span><b>{stations.length.toLocaleString()}</b></div><div className="dash-stat"><span>Unique block records missing tehsil / council / block code</span><b>{dashboard.dataIssues.toLocaleString()}</b></div><div className="dash-note">Staff records: {opsCounts.staff.toLocaleString()} · Master trainers: {opsCounts.trainers} · Venue/classroom rows: {opsCounts.venues} · Attendance rows: {opsCounts.attendance.toLocaleString()}. Values refresh from this district database.</div></div></div>

 <div className="dash-grid">
 <div className="panel dash-wide"><div className="panel-head"><div><h3>NC / VC-wise polling station register summary</h3><p>Council type, council number and full council name are kept as separate fields</p></div></div><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>NC/VC Type</th><th>NC/VC No</th><th>NC/VC Name</th><th>Stations</th><th>Blocks</th><th>Male voters</th><th>Female voters</th><th>Total voters</th><th>Male booths</th><th>Female booths</th></tr></thead><tbody>{councilSummary.map((c,i)=><tr key={c.tehsil+"|"+c.type+"|"+c.number+"|"+i}><td>{c.tehsil}</td><td><b>{c.type}</b></td><td>{c.number}</td><td>{c.name}</td><td>{c.stations}</td><td>{c.blocks}</td><td>{c.maleVoters.toLocaleString()}</td><td>{c.femaleVoters.toLocaleString()}</td><td><b>{(c.maleVoters+c.femaleVoters).toLocaleString()}</b></td><td>{c.maleBooths}</td><td>{c.femaleBooths}</td></tr>)}</tbody></table>{!councilSummary.length&&<Empty/>}</div></div>
 <div className="panel"><h3>{reserveSummary.reservePercent}% reserve and total training requirement</h3><p>Reserve is rounded up separately for each staffing category</p><div className="table-wrap"><table><thead><tr><th>Role</th><th>Gender</th><th>Duty Posts</th><th>{reserveSummary.reservePercent}% Required</th><th>Reserve Pool</th><th>Shortage</th><th>Training Required</th></tr></thead><tbody>{operationalSummary.reserveRows.map(x=><tr key={x.label}><td>{x.role}</td><td>{x.gender}</td><td>{x.duty.toLocaleString()}</td><td>{x.reserve.toLocaleString()}</td><td>{x.actual.toLocaleString()}</td><td>{x.shortage.toLocaleString()}</td><td><b>{x.training.toLocaleString()}</b></td></tr>)}</tbody><tfoot><tr><th colSpan={2}>Total</th><th>{reserveSummary.totalDuty.toLocaleString()}</th><th>{reserveSummary.totalReserve.toLocaleString()}</th><th>{operationalSummary.reserveRows.reduce((n,x)=>n+x.actual,0).toLocaleString()}</th><th>{operationalSummary.reserveRows.reduce((n,x)=>n+x.shortage,0).toLocaleString()}</th><th>{reserveSummary.totalTraining.toLocaleString()}</th></tr></tfoot></table></div><div className="dash-note">This is a demand-side target. It does not imply that staff have been imported, assigned or trained.</div></div>
 <div className="panel"><h3>Staffing and training data status</h3><p>Live counts from normalized district tables</p><div className="dash-stat"><span>Staff roster</span><b>{opsCounts.staff.toLocaleString()}</b></div><div className="dash-stat"><span>Active duty assignments</span><b>{operationalSummary.activeAssignments.length.toLocaleString()}</b></div><div className="dash-stat"><span>Current vacancies</span><b>{operationalSummary.vacancyRows.reduce((n,r)=>n+r.total,0).toLocaleString()}</b></div><div className="dash-stat"><span>Master trainers / venues</span><b>{opsCounts.trainers} / {opsCounts.venues}</b></div><div className="dash-stat"><span>Training batches / attendance rows</span><b>{opsCounts.batches} / {opsCounts.attendance}</b></div><div className="dash-note">Vacancies equal current staffing demand minus active valid assignments. They will reduce when appointments are entered.</div></div>
 <div className="panel"><h3>Data quality checks</h3><p>Missing values are counted from the imported source records</p><div className="dash-stat"><span>Missing Tehsil</span><b>{dataQuality.missingTehsil.toLocaleString()}</b></div><div className="dash-stat"><span>Missing NC/VC type</span><b>{dataQuality.missingCouncilType.toLocaleString()}</b></div><div className="dash-stat"><span>Missing NC/VC number</span><b>{dataQuality.missingCouncilNo.toLocaleString()}</b></div><div className="dash-stat"><span>Missing NC/VC name</span><b>{dataQuality.missingCouncilName.toLocaleString()}</b></div><div className="dash-stat"><span>Missing census block code</span><b>{dataQuality.missingBlockCode.toLocaleString()}</b></div><div className="dash-stat"><span>Missing station name / type</span><b>{(dataQuality.missingStationName+dataQuality.missingStationType).toLocaleString()}</b></div><div className="dash-stat"><span>Unique block records missing voter values</span><b>{dataQuality.missingVoterValues.toLocaleString()}</b></div></div>
 <div className="panel"><h3>Polling station classification</h3><p>Male, female and combined station counts</p><div className="dash-stat"><span>Male only</span><b>{stationTypeCounts.male}</b></div><div className="dash-stat"><span>Female only</span><b>{stationTypeCounts.female}</b></div><div className="dash-stat"><span>Combined</span><b>{stationTypeCounts.combined}</b></div><div className="dash-stat total"><span>Total classified</span><b>{stationTypeCounts.male+stationTypeCounts.female+stationTypeCounts.combined}</b></div></div>
 </div>

 <div className="dash-grid">
 <div className="panel dash-wide"><h3>Staffing demand — Tehsil × Role × Gender</h3><p>Calculated from the polling-station and booth demand rules</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Role</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>{dashboard.tehsils.flatMap(t=>[{label:"Presiding Officer",male:t.presMale,female:t.presFemale},{label:"Senior APO",male:t.srapoMale,female:t.srapoFemale},{label:"APO",male:t.apoMale,female:t.apoFemale},{label:"Polling Officer",male:t.poMale,female:t.poFemale}].map(r=><tr key={t.name+"|"+r.label}><td>{t.name}</td><td>{r.label}</td><td>{r.male.toLocaleString()}</td><td>{r.female.toLocaleString()}</td><td><b>{(r.male+r.female).toLocaleString()}</b></td></tr>))}</tbody></table></div></div>
 <div className="panel"><h3>Staffing assigned — Tehsil × Role × Gender</h3><p>Counted from active staff assignments and the linked staff and station records</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Role</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>{operationalSummary.assignedRows.map((r,i)=><tr key={r.tehsil+"|"+r.role+"|"+i}><td>{r.tehsil}</td><td>{r.role}</td><td>{r.male}</td><td>{r.female}</td><td><b>{r.total}</b></td></tr>)}</tbody></table></div><div className="dash-stat total"><span>Active assignments</span><b>{operationalSummary.activeAssignments.length.toLocaleString()}</b></div></div>
 <div className="panel"><h3>Staffing vacancy — Tehsil × Role × Gender</h3><p>Demand minus active assigned staff; vacancies never become negative</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Role</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>{operationalSummary.vacancyRows.map((r,i)=><tr key={r.tehsil+"|"+r.role+"|"+i}><td>{r.tehsil}</td><td>{r.role}</td><td>{r.male}</td><td>{r.female}</td><td><b>{r.total}</b></td></tr>)}</tbody></table></div><div className="dash-stat total"><span>Total vacancies</span><b>{operationalSummary.vacancyRows.reduce((n,r)=>n+r.total,0).toLocaleString()}</b></div></div>
 <div className="panel"><h3>Training summary</h3><p>Verified trainers, available classrooms and configured plans</p><div className="dash-stat"><span>Male / Female master trainers</span><b>{operationalSummary.trainerMale} / {operationalSummary.trainerFemale}</b></div><div className="dash-stat"><span>Available classrooms (Male / Female)</span><b>{operationalSummary.venueMale} / {operationalSummary.venueFemale}</b></div><div className="dash-stat"><span>Total available venue / classroom records</span><b>{operationalSummary.availableVenues}</b></div><div className="dash-stat"><span>Available classroom capacity</span><b>{operationalSummary.venueCapacity.toLocaleString()}</b></div><div className="dash-stat"><span>Training programme definitions (not batches)</span><b>{opsCounts.plans}</b></div></div>
 <div className="panel"><h3>Training batches by category</h3><p>Generated batches split by gender; batch schedule is not reduced by staff shortages</p><div className="table-wrap"><table><thead><tr><th>Category</th><th>Male batches</th><th>Female batches</th><th>Total</th></tr></thead><tbody>{operationalSummary.batchGroups.map(r=><tr key={r.label}><td>{r.label}</td><td>{r.male}</td><td>{r.female}</td><td><b>{r.male+r.female}</b></td></tr>)}</tbody></table></div><div className="dash-stat total"><span>All batches</span><b>{opsCounts.batches.toLocaleString()}</b></div></div>
 <div className="panel"><h3>Training attendance summary</h3><p>Actual attendance records; no attendance is assumed for unscheduled staff</p><div className="dash-stat"><span>Participants</span><b>{opsCounts.participants.toLocaleString()}</b></div><div className="dash-stat"><span>Present</span><b>{operationalSummary.present.toLocaleString()}</b></div><div className="dash-stat"><span>Absent</span><b>{operationalSummary.absent.toLocaleString()}</b></div><div className="dash-stat"><span>Pending</span><b>{operationalSummary.pending.toLocaleString()}</b></div><div className="dash-stat total"><span>Attendance rows</span><b>{opsCounts.attendance.toLocaleString()}</b></div></div>
 <div className="panel"><h3>Schedule conflict summary</h3><p>Classroom double-booking and Sunday batch checks</p><div className="dash-stat"><span>Venue/time overlaps</span><b>{operationalSummary.venueConflicts}</b></div><div className="dash-stat"><span>Sunday batches</span><b>{operationalSummary.sundayBatches}</b></div><div className="dash-stat total"><span>Total schedule issues</span><b>{operationalSummary.venueConflicts+operationalSummary.sundayBatches}</b></div></div>
 <div className="panel"><h3>Cross-tehsil assignment summary</h3><p>Staff deployed outside their home Tehsil, counted from linked roster and station</p><div className="dash-stat"><span>Cross-tehsil assignments</span><b>{operationalSummary.crossAssignments.toLocaleString()}</b></div><div className="dash-stat"><span>Home-tehsil assignments</span><b>{Math.max(0,operationalSummary.activeAssignments.length-operationalSummary.crossAssignments).toLocaleString()}</b></div></div>
 <div className="panel"><h3>Staff data completeness</h3><p>Missing and invalid values in the imported roster</p>{operationalSummary.staffIssues.map(r=><div className="dash-stat" key={r.label}><span>{r.label}</span><b>{r.count.toLocaleString()}</b></div>)}<div className="dash-stat"><span>Invalid CNIC format</span><b>{operationalSummary.invalidCnic.toLocaleString()}</b></div><div className="dash-stat"><span>Invalid mobile format</span><b>{operationalSummary.invalidMobile.toLocaleString()}</b></div><div className="dash-stat total"><span>Total staff records</span><b>{opsCounts.staff.toLocaleString()}</b></div></div>
 <div className="panel"><h3>Registered voters by Tehsil</h3><p>Tehsil comparison using male and female voter totals</p>{dashboard.tehsils.map(t=>{const total=t.maleVoters+t.femaleVoters;const max=Math.max(1,...dashboard.tehsils.map(x=>x.maleVoters+x.femaleVoters));return <div className="voter-bar-row" key={t.name}><div><span>{t.name}</span><b>{total.toLocaleString()}</b></div><div className="voter-bar"><i style={{width:(total/max*100)+"%"}}/></div><small>Male {t.maleVoters.toLocaleString()} · Female {t.femaleVoters.toLocaleString()}</small></div>;})}</div>
 <div className="panel"><h3>Data quality at a glance</h3><p>Informational checks only; source rows are retained</p><div className="dash-stat"><span>Missing council type</span><b>{dataQuality.missingCouncilType.toLocaleString()}</b></div><div className="dash-stat"><span>Missing council name</span><b>{dataQuality.missingCouncilName.toLocaleString()}</b></div><div className="dash-stat"><span>Missing block code</span><b>{dataQuality.missingBlockCode.toLocaleString()}</b></div><div className="dash-stat"><span>Missing station type</span><b>{dataQuality.missingStationType.toLocaleString()}</b></div></div>
 </div>
 <div className="dash-grid">
 <div className="panel dash-wide"><h3>Projected training batches by programme and gender</h3><p>Demand-driven estimate: duty posts plus the separately rounded configured reserve. Male and female groups are calculated independently and can run in parallel.</p><div className="table-wrap"><table><thead><tr><th>Training programme</th><th>Gender</th><th>Required seats</th><th>Batch capacity</th><th>Projected batches</th><th>Generated batches</th></tr></thead><tbody>{trainingProjection.groups.map((g,i)=>{const actual=operationalSummary.batchGroups.find(x=>g.group.startsWith("Presiding")?x.label==="Presiding / Senior APO":x.label==="APO + PO");const generated=actual?(g.gender==="Male"?actual.male:actual.female):0;return <tr key={g.group+"|"+g.gender}><td>{g.group}</td><td>{g.gender}</td><td>{g.seats.toLocaleString()}</td><td>{g.size}</td><td><b>{g.batches}</b></td><td>{generated}</td></tr>;})}</tbody></table></div><div className="dash-stat total"><span>Projected total batches</span><b>{trainingProjection.totalBatches.toLocaleString()}</b></div><div className="dash-stat"><span>Actually generated batch records</span><b>{opsCounts.batches.toLocaleString()}</b></div><div className="dash-note">Projected batches are calculated immediately from polling-station demand and training settings. Generated batches are separate saved schedule records; they remain zero until the scheduling process creates them. Presiding/Sr APO capacity: {trainingProjection.presBatchSize}; combined APO/PO capacity: {trainingProjection.apoBatchSize}.</div></div>
 <div className="panel"><h3>Staff roster supply by gender and BPS</h3><p>Raw staff availability; BPS text is preserved and nonnumeric values are not guessed.</p><div className="table-wrap"><table><thead><tr><th>Gender</th><th>BPS category</th><th>Roster count</th></tr></thead><tbody>{staffSupply.map(x=><tr key={x.gender+x.group}><td>{x.gender}</td><td>{x.group}</td><td><b>{x.count.toLocaleString()}</b></td></tr>)}</tbody></table></div><div className="dash-note">Allocation priority remains BPS 16+ for Presiding/Senior APO, then BPS 7–15 for APO/PO; gender matching is strict. This is roster supply, not an assertion that staff have been assigned.</div></div>
 <div className="panel"><h3>Training schedule settings</h3><p>Configured programme dates and durations</p><div className="dash-stat"><span>Presiding / Sr APO start</span><b>{trainingDraft.pres_start_date||"Not set"}</b></div><div className="dash-stat"><span>Presiding / Sr APO end</span><b>{trainingDraft.pres_end_date||"Calculated during scheduling"}</b></div><div className="dash-stat"><span>Presiding / Sr APO duration</span><b>{trainingDraft.pres_duration_days||2} day(s)</b></div><div className="dash-stat"><span>APO / PO start</span><b>{trainingDraft.apo_start_date||"After Presiding / Sr APO"}</b></div><div className="dash-stat"><span>APO / PO end</span><b>{trainingDraft.apo_end_date||"Calculated during scheduling"}</b></div><div className="dash-stat"><span>APO / PO duration</span><b>{trainingDraft.apo_duration_days||1} day(s)</b></div></div>
 </div>
 <div className="dash-section-title"><h2>Ballot papers, books & packing summary</h2><span>Calculated from each polling station — same rounding rule as original HTML</span></div>
 <div className="cards dash-kpis"><Metric label="PROFORMA-A PAPERS" value={ballotSummary.total.ballotPapers}/><Metric label="PROFORMA-A BOOKS" value={ballotSummary.total.ballotBooks}/><Metric label="PROFORMA-B PAPERS (5 CATEGORIES)" value={ballotSummary.total.categoryPapers}/><Metric label="PROFORMA-B BOOKS (5 CATEGORIES)" value={ballotSummary.total.categoryBooks}/><Metric label="VC BALLOT PAPERS" value={ballotSummary.vcBallotPapers}/><Metric label="NC BALLOT PAPERS" value={ballotSummary.ncBallotPapers}/></div>
 <div className="dash-grid">
  <div className="panel dash-wide"><h3>Proforma-A — Mayor / Chairman ballot summary by Tehsil</h3><p>For every polling station, total male and female voters are added, ballot papers are rounded up to the next 100, and one book is counted per 100 papers. Tehsil totals add the already-rounded station quantities.</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Stations</th><th>Male voters</th><th>Female voters</th><th>Total voters</th><th>Ballot papers</th><th>Ballot books</th></tr></thead><tbody>{ballotSummary.tehsils.map(t=><tr key={t.tehsil}><td><b>{t.tehsil}</b></td><td>{t.stations}</td><td>{t.maleVoters.toLocaleString()}</td><td>{t.femaleVoters.toLocaleString()}</td><td>{t.totalVoters.toLocaleString()}</td><td><b>{t.ballotPapers.toLocaleString()}</b></td><td>{t.ballotBooks.toLocaleString()}</td></tr>)}</tbody><tfoot><tr><th>DISTRICT TOTAL</th><th>{ballotSummary.total.stations.toLocaleString()}</th><th>{ballotSummary.total.maleVoters.toLocaleString()}</th><th>{ballotSummary.total.femaleVoters.toLocaleString()}</th><th>{ballotSummary.total.totalVoters.toLocaleString()}</th><th>{ballotSummary.total.ballotPapers.toLocaleString()}</th><th>{ballotSummary.total.ballotBooks.toLocaleString()}</th></tr></tfoot></table></div></div>
  <div className="panel"><h3>Proforma-B — Five ballot categories</h3><p>Each category receives the same station-level rounded paper quantity as Proforma-A.</p><div className="table-wrap"><table><thead><tr><th>Category</th><th>Ballot papers</th><th>Books</th></tr></thead><tbody>{["General","Women","Peasant / Worker","Youth","Minority"].map(label=><tr key={label}><td>{label}</td><td>{ballotSummary.total.ballotPapers.toLocaleString()}</td><td>{ballotSummary.total.ballotBooks.toLocaleString()}</td></tr>)}</tbody><tfoot><tr><th>ALL FIVE CATEGORIES</th><th>{ballotSummary.total.categoryPapers.toLocaleString()}</th><th>{ballotSummary.total.categoryBooks.toLocaleString()}</th></tr></tfoot></table></div><div className="dash-note">Proforma-B total books are five category book quantities per station, calculated from that station's rounded paper quantity.</div></div>
  <div className="panel dash-wide"><h3>NC / VC-wise ballot papers and books</h3><p>Council type, number and full name are shown separately. Totals are grouped by Tehsil and council identity.</p><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>NC / VC</th><th>Council No.</th><th>Council Name</th><th>Stations</th><th>Total voters</th><th>Ballot papers</th><th>Books</th><th>Proforma-B papers (5 categories)</th><th>Proforma-B books</th></tr></thead><tbody>{ballotSummary.councils.map((x,i)=><tr key={x.tehsil+"|"+x.type+"|"+x.number+"|"+x.name+"|"+i}><td>{x.tehsil}</td><td><b>{x.type}</b></td><td>{x.number}</td><td>{x.name}</td><td>{x.stations}</td><td>{x.totalVoters.toLocaleString()}</td><td><b>{x.ballotPapers.toLocaleString()}</b></td><td>{x.ballotBooks.toLocaleString()}</td><td>{x.categoryPapers.toLocaleString()}</td><td>{x.categoryBooks.toLocaleString()}</td></tr>)}</tbody><tfoot><tr><th colSpan={4}>DISTRICT TOTAL</th><th>{ballotSummary.total.stations.toLocaleString()}</th><th>{ballotSummary.total.totalVoters.toLocaleString()}</th><th>{ballotSummary.total.ballotPapers.toLocaleString()}</th><th>{ballotSummary.total.ballotBooks.toLocaleString()}</th><th>{ballotSummary.total.categoryPapers.toLocaleString()}</th><th>{ballotSummary.total.categoryBooks.toLocaleString()}</th></tr></tfoot></table></div></div>
  <div className="panel"><h3>VC / NC ballot reconciliation</h3><p>Totals from the same station-level ballot records.</p><div className="dash-stat"><span>VC councils</span><b>{ballotSummary.vcCount}</b></div><div className="dash-stat"><span>NC councils</span><b>{ballotSummary.ncCount}</b></div><div className="dash-stat"><span>VC ballot papers / books</span><b>{ballotSummary.vcBallotPapers.toLocaleString()} / {ballotSummary.vcBooks.toLocaleString()}</b></div><div className="dash-stat"><span>NC ballot papers / books</span><b>{ballotSummary.ncBallotPapers.toLocaleString()} / {ballotSummary.ncBooks.toLocaleString()}</b></div><div className="dash-stat total"><span>District papers / books</span><b>{ballotSummary.total.ballotPapers.toLocaleString()} / {ballotSummary.total.ballotBooks.toLocaleString()}</b></div></div>
  <div className="panel dash-wide"><h3>Packing material summary</h3><p>Calculated station by station using the original Packing-Data quantities. These are district totals for procurement and packing checks.</p><div className="table-wrap"><table><thead><tr><th>Material</th><th>Calculation rule</th><th>District quantity</th></tr></thead><tbody><tr><td>Ballot paper books</td><td>One book per 100 Proforma-A papers</td><td>{ballotSummary.total.ballotBooks.toLocaleString()}</td></tr><tr><td>Code mark sets</td><td>1 per polling station</td><td>{ballotSummary.total.stations.toLocaleString()}</td></tr><tr><td>Rubber stamps</td><td>1 per polling station</td><td>{ballotSummary.total.stations.toLocaleString()}</td></tr><tr><td>Brass seals</td><td>1 per polling station</td><td>{ballotSummary.total.stations.toLocaleString()}</td></tr><tr><td>Indelible ink vials</td><td>Ceiling of 1.5 × booths, separately per station</td><td>{ballotSummary.total.inkVials.toLocaleString()}</td></tr><tr><td>Plastic seals</td><td>5 × booths, rounded up per station</td><td>{ballotSummary.total.plasticSeals.toLocaleString()}</td></tr><tr><td>Stamp pads</td><td>Ceiling of 2.5 × booths, separately per station</td><td>{ballotSummary.total.stampPads.toLocaleString()}</td></tr><tr><td>Stationery packs</td><td>1 per polling station</td><td>{ballotSummary.total.stations.toLocaleString()}</td></tr></tbody></table></div><div className="dash-note">This dashboard reports calculated quantities. Serial-number ranges and per-station packing invoices remain detailed operational records and are not generated by this summary.</div></div>
 </div>
 <div className="panel"><h3>Database relationship check</h3><p>{counts.allocatedBlocks===counts.blocks&&counts.allocations>=counts.blocks?"Every unique census block has at least one station allocation. Multiple allocations per block are valid where the source assigns the block across stations.":"Some unique census blocks may be missing station allocations; review the allocation register."}</p><div className="cards"><Metric label="TEHSILS" value={counts.tehsils}/><Metric label="POLLING STATIONS" value={counts.stations}/><Metric label="UNIQUE BLOCK CODES" value={counts.blocks}/><Metric label="BLOCK–STATION LINKS" value={counts.allocations}/><Metric label="UNIQUE ALLOCATED BLOCKS" value={counts.allocatedBlocks}/></div></div></>}
 {section==="DATA Import"&&<div className="panel import-panel"><div className="upload-icon">⇧</div><h2>Upload primary polling station DATA</h2><p>Upload the district DATA Excel/CSV file. It is sent to Supabase in batches of up to 20 rows; slow batches are automatically split and linked to Tehsils, Councils, Polling Stations, Census Blocks and allocations.</p><input ref={input} hidden type="file" accept=".xlsx,.xls,.csv" onChange={e=>importData(e.target.files?.[0])}/><div className="header-actions"><button className="btn light" onClick={downloadTemplate}>Download Excel Template</button><button className="btn primary" disabled={busy||!districtId} onClick={()=>input.current?.click()}>{busy?"Uploading…":"Choose DATA Excel / CSV"}</button></div><div className="hint">Required: Tehsil, Council Type, Council No, Council Name, PS No, station name/type, booths, Census Block Code and voter columns. Original row fields are retained.</div>{issues.length>0&&<div className="issue-box"><b>Rows requiring review ({issues.length}{issues.length===300?"+":""})</b>{issues.slice(0,30).map((x,i)=><div key={i}>{x}</div>)}</div>}</div>}
 {section==="Master Trainers"&&<section className="panel trainer-control-panel master-trainer-workspace">
  <div className="panel-head"><div><div className="eyebrow">TRAINING MANAGEMENT</div><h2>Master Trainer Verification &amp; Availability</h2><p>Review each trainer against the authorized source. Verify identity and manage availability independently.</p></div><span className="tag">{trainerRecords.filter((r:any)=>r.is_placeholder===true).length} pending verification · {trainerRecords.length} total</span></div>
  <div className="upload-hint">Live records are taken from the selected district in Supabase. The table below is the verification register.</div>
  <div className="table-wrap trainer-master-table"><table><thead><tr><th>S.No</th><th>Master Trainer Name</th><th>Designation</th><th>BPS</th><th>CNIC</th><th>Gender</th><th>Department</th><th>Mobile Number</th><th>Assigned Training Category</th><th>Verification Status</th><th>Availability Status</th><th>Remarks</th><th>Actions</th></tr></thead><tbody>{[...trainerRecords].sort((a:any,b:any)=>{const serial=(r:any)=>{const s=r.source_data||{};const v=s["S.No"]??s["Trainer ID"]??r.trainer_id;const n=Number(String(v??"").replace(/[^0-9.-]/g,""));return Number.isFinite(n)&&String(v??"").trim()!==""?n:Number.MAX_SAFE_INTEGER;};return serial(a)-serial(b)||String(a.name||"").localeCompare(String(b.name||""),undefined,{numeric:true,sensitivity:"base"});}).map((r:any,i:number)=>{const src=r.source_data||{};return <tr key={r.id}><td>{src["S.No"]??src["Trainer ID"]??r.trainer_id??i+1}</td><td>{r.name||src.name||src["Master Trainer Name"]||"—"}</td><td>{r.designation||src.designation||src.Designation||"—"}</td><td>{r.bps_text||src.bps||src.BPS||"—"}</td><td>{r.cnic||src.cnic||src.CNIC||"—"}</td><td>{r.gender||src.gender||src.Gender||"—"}</td><td>{r.department||src.department||src.Department||"—"}</td><td>{r.mobile||src.mobile||src["Mobile Number"]||"—"}</td><td>{r.assigned_training_category||src["Assigned Training Category"]||"—"}</td><td>{r.is_placeholder===true?<span className="status-pending">Pending</span>:<span className="status-verified">Verified</span>}</td><td>{r.availability_status||src["Availability Status"]||"Review Required"}</td><td>{r.remarks||src.Remarks||"—"}</td><td><div className="header-actions"><button className="btn primary" disabled={trainerSavingIds.has(r.id)||r.is_placeholder===false} onClick={()=>setMasterTrainerState(r,"verify")}>{r.is_placeholder===false?"Verified":"Verify"}</button>{String(r.availability_status||"").toLowerCase()==="disabled"?<button className="btn light" disabled={trainerSavingIds.has(r.id)} onClick={()=>setMasterTrainerState(r,"enable")}>Enable</button>:<button className="btn danger" disabled={trainerSavingIds.has(r.id)} onClick={()=>setMasterTrainerState(r,"disable")}>Disable</button>}</div></td></tr>;})}</tbody></table>{!trainerRecords.length&&<div className="empty">No master trainer records are loaded for this district. Check the selected district and database connection, then refresh the page.</div>}</div>
 </section>}
 {uploadConfig[section]&&<div className="panel upload-workspace">
  <div className="panel-head"><div><div className="eyebrow">DISTRICT DATA MANAGEMENT</div><h2>{uploadConfig[section].title}</h2><p>{uploadConfig[section].description}</p></div><span className="tag">{section==="Training Plans"?opsCounts.plans.toLocaleString()+" programme definitions · not batches":(opsCounts[section==="Staff Data"?"staff":section==="Master Trainers"?"trainers":section==="Training Venues"?"venues":section==="Demand Rules"?"rules":["District Settings","Training Settings"].includes(section)?"settings":"plans"]?.toLocaleString?.()||"—")+" records in overview"}</span></div>
  <div className="upload-actions"><input ref={uploadInput} hidden type="file" accept=".xlsx,.xls,.csv" onChange={e=>prepareUpload(e.target.files?.[0],section)}/><button className="btn light" onClick={()=>downloadUploadTemplate(section)}>Download {section} Template</button><button className="btn primary" disabled={busy||!districtId} onClick={()=>uploadInput.current?.click()}>{busy?"Reading…":"Choose Excel / CSV"}</button><button className="btn primary" disabled={busy||!(uploadRows[section]||[]).length} onClick={()=>commitUpload(section)}>Import {uploadRows[section]?.length||0} rows</button><button className="btn light" disabled={busy} onClick={async()=>{const q=await fetchAllDistrictRows(uploadConfig[section].table,"*",districtId);if(q.error)setNotice(q.error.message);else setUploadRecords(q.data||[]);}}>Refresh records</button></div>
\n  <div className="upload-hint">Incremental import: existing records are updated only when a reliable source/profile identity matches. Duplicate CNICs are flagged for manual review and are never merged. New records are inserted; records omitted from a workbook are never deleted. Original source columns are preserved.</div>
  {(uploadRows[section]||[]).length>0&&<><h3>Import preview — {uploadRows[section].length.toLocaleString()} rows</h3><div className="table-wrap preview-table"><table><thead><tr>{Object.keys(uploadRows[section][0]||{}).filter(h=>h!=="__excel_row").map(h=><th key={h}>{h}</th>)}</tr></thead><tbody>{uploadRows[section].slice(0,8).map((r:any,i:number)=><tr key={i}>{Object.keys(uploadRows[section][0]||{}).filter(h=>h!=="__excel_row").map(h=><td key={h}>{String(r[h]??"")}</td>)}</tr>)}</tbody></table></div><p className="hint">Showing the first 8 non-empty rows and all detected source columns. Only rows that pass validation are saved; rejected rows remain available for correction.</p></>}
  {uploadWarnings.length>0&&<div className="issue-box"><b>Validation warnings ({uploadWarnings.length}{uploadWarnings.length>=500?"+":""})</b>{uploadWarnings.slice(0,35).map((w,i)=><div key={i}>{w}</div>)}</div>}
  <div className="panel-head records-heading"><div><h3>Saved {section} records</h3><p>{uploadRecords.length?("Showing "+uploadRecords.length+" records loaded from the selected district."): "No records loaded yet. Refresh records after import."}</p></div><div className="header-actions"><input value={recordSearch} onChange={e=>setRecordSearch(e.target.value)} placeholder="Search name, CNIC, mobile, tehsil…" /><button className="btn primary" disabled={busy} onClick={()=>editMasterRecord(section)}>Add new record</button></div></div>
  {section==="Training Venues"&&uploadRecords.some((r:any)=>!r.name||!r.classroom||!Number(r.capacity)||!["Male","Female"].includes(String(r.gender_group||"")))&&<p className="upload-warning">One or more saved venue records have missing or invalid operational fields. Invalid rows are highlighted; edit them or delete them after checking the source record.</p>}{uploadRecords.length>0?<div className={section==="Master Trainers"?"table-wrap master-trainer-records-table":"table-wrap preview-table"}><table><thead><tr>{Object.keys(displayUploadRecord(uploadRecords[0],section)).map(k=><th key={k}>{k}</th>)}<th>Actions</th></tr></thead><tbody>{uploadRecords.filter((r:any)=>!recordSearch||JSON.stringify(displayUploadRecord(r,section)).toLowerCase().includes(recordSearch.toLowerCase())).slice(0,500).map((r:any,i:number)=><tr key={r.id||i} className={section==="Training Venues"&&(!r.name||!r.classroom||!Number(r.capacity)||!["Male","Female"].includes(String(r.gender_group||"")))?"row-invalid":""}>{Object.keys(displayUploadRecord(r,section)).map(k=><td key={k}>{String(displayUploadRecord(r,section)[k]??"")}</td>)}<td><div className="header-actions"><button className="btn light" disabled={trainerSavingIds.has(r.id)} onClick={()=>editMasterRecord(section,r)}>Edit</button>{section==="Master Trainers"&&<><button className="btn primary" disabled={busy||r.is_placeholder===false} onClick={()=>setMasterTrainerState(r,"verify")}>{r.is_placeholder===false?"Verified":"Verify"}</button>{String(r.availability_status||"").toLowerCase()==="disabled"?<button className="btn light" disabled={trainerSavingIds.has(r.id)} onClick={()=>setMasterTrainerState(r,"enable")}>Enable</button>:<button className="btn danger" disabled={trainerSavingIds.has(r.id)} onClick={()=>setMasterTrainerState(r,"disable")}>Disable</button>}</>}<button className="btn danger" disabled={busy} onClick={()=>deleteMasterRecord(section,r)}>Delete</button></div></td></tr>)}</tbody></table></div>:<Empty/>}
 </div>}
 {section==="Polling Stations"&&<div className="panel"><div className="panel-head"><div><h3>Polling station register</h3><p>Live records. Duplicate PS numbers within a Tehsil and Council are blocked.</p></div><div className="header-actions"><button className="btn primary" onClick={addPollingStation}>Add polling station</button><span className="tag">{stations.length} shown</span></div></div>{allocationConflicts.length>0&&<div className="issue-box"><b>Block allocation conflicts ({allocationConflicts.length})</b>{allocationConflicts.map((x:any,i:number)=><div key={i}><b>{x.blockCode}</b> — {x.reason}. Stations: {x.stations}</div>)}</div>}<div className="table-wrap"><table><thead><tr><th>#</th><th>Tehsil No</th><th>Tehsil</th><th>Tehsil PS No</th><th>NC/VC Type</th><th>NC/VC No</th><th>NC/VC Name</th><th>NC/VC PS No</th><th>Polling Station</th><th>Type</th><th>Male booths</th><th>Female booths</th><th>Male voters</th><th>Female voters</th><th>Actions</th></tr></thead><tbody>{sortedStations.map((s,i)=><tr key={s.id}><td>{i+1}</td><td>{tehsilOrder.indexOf(String(s.source_data?.Tehsil??"").trim())+1}</td><td>{String(s.source_data?.Tehsil??"—")}</td><td>{String(s.tehsil_ps_number??s.source_data?.["Tehsil PS No"]??"—")}</td><td><b>{String(s.source_data?.["Council Type (NC / VC)"]??"—")}</b></td><td>{String(s.source_data?.["NC/VC No"]??s.source_data?.["Council No"]??"—")}</td><td>{String(s.source_data?.["Council Name"]??"—")}</td><td>{String(s.nc_vc_ps_number||s.source_data?.["NC/VC PS No"]||s.ps_number||"—")}</td><td>{s.name}</td><td>{s.station_type}</td><td>{s.male_booths??0}</td><td>{s.female_booths??0}</td><td>{Number(s.male_voters||0).toLocaleString()}</td><td>{Number(s.female_voters||0).toLocaleString()}</td><td><div className="header-actions"><button className="btn light" onClick={()=>editPollingStation(s)}>Edit</button><button className="btn danger" disabled={busy} onClick={()=>deletePollingStation(s)}>Delete</button></div></td></tr>)}</tbody></table>{!stations.length&&<Empty/>}</div><div className="panel-head"><div><h3>Block allocation manager</h3><p>Search a block code or station name, then move Male, Female or Combined links separately. Conflicting moves are rejected by the database.</p></div><input value={allocationSearch} onChange={e=>setAllocationSearch(e.target.value)} placeholder="Search block / station…" /><div className="header-actions"><button className="btn light" disabled={busy} onClick={addCensusBlock}>Add census block</button><button className="btn primary" disabled={busy} onClick={addBlockAllocation}>Add block allocation</button></div><span className="tag">{allocationRecords.length} links</span></div><div className="table-wrap"><table><thead><tr><th>Block code</th><th>Gender segment</th><th>Current station</th><th>Move to station</th><th>Action</th></tr></thead><tbody>{allocationRecords.filter((a:any)=>{const b=blockRecords.find(x=>x.id===a.block_id),p=stations.find(x=>x.id===a.station_id);const q=allocationSearch.toLowerCase();return !q||String(b?.block_code||"").toLowerCase().includes(q)||String(p?.name||"").toLowerCase().includes(q)||String(p?.ps_number||"").toLowerCase().includes(q);}).slice(0,150).map((a:any)=>{const b=blockRecords.find(x=>x.id===a.block_id),cur=stations.find(x=>x.id===a.station_id);return <tr key={a.id}><td>{b?.block_code||b?.source_data?.["Census Block Code"]||"—"}</td><td>{a.gender_group||"Combined"}</td><td>{cur?.name||"Missing station"}</td><td><select value={allocationTargets[a.id]||a.station_id} onChange={e=>setAllocationTargets(p=>({...p,[a.id]:e.target.value}))}><option value="">Select station</option>{stations.filter(x=>String(x.source_data?.Tehsil||"").toLowerCase()===String(cur?.source_data?.Tehsil||"").toLowerCase()).map(x=><option key={x.id} value={x.id}>{x.ps_number} — {x.name} ({x.station_type})</option>)}</select></td><td><div className="header-actions"><button className="btn light" disabled={busy||!allocationTargets[a.id]||allocationTargets[a.id]===a.station_id} onClick={()=>moveBlockAllocation(a,allocationTargets[a.id])}>Move</button><button className="btn danger" disabled={busy} onClick={()=>deleteBlockAllocation(a)}>Remove</button></div></td></tr>;})}</tbody></table></div><h3>Census Block Register</h3><div className="table-wrap"><table><thead><tr><th>Block Code</th><th>Tehsil</th><th>Male Voters</th><th>Female Voters</th><th>Actions</th></tr></thead><tbody>{blockRecords.filter((b:any)=>!allocationSearch||String(b.block_code||"").toLowerCase().includes(allocationSearch.toLowerCase())||String(b.source_data?.Tehsil||"").toLowerCase().includes(allocationSearch.toLowerCase())).slice(0,250).map((b:any)=><tr key={b.id}><td>{b.block_code||"—"}</td><td>{b.source_data?.Tehsil||"—"}</td><td>{Number(b.male_voters||0).toLocaleString()}</td><td>{Number(b.female_voters||0).toLocaleString()}</td><td><div className="header-actions"><button className="btn light" onClick={()=>editMasterRecord("Census Blocks",b)}>Edit</button><button className="btn danger" disabled={busy} onClick={()=>deleteCensusBlock(b)}>Delete</button></div></td></tr>)}</tbody></table></div></div>}
 {section==="Staff Demand"&&<><div className="panel"><div className="panel-head"><div><h3>Staffing demand and duty allocation</h3><p>Demand is calculated from the current district polling stations and imported demand rules.</p></div><button className="btn primary" disabled={busy||!staffRecords.length||!stations.length} onClick={generateDutyAssignments}>{busy?"Calculating…":"Calculate & Save Duty Assignments"}</button></div><div className="cards"><Metric label="REQUIRED DUTY POSTS" value={demand}/><Metric label="STAFF IN ROSTER" value={opsCounts.staff}/><Metric label="ELIGIBLE ACTIVE ASSIGNMENTS" value={operationalSummary.activeAssignments.length}/><Metric label="NEEDS ELIGIBILITY REVIEW" value={operationalSummary.ineligibleActiveAssignments}/><Metric label="CURRENT VACANCIES" value={operationalSummary.vacancyRows.reduce((n,r)=>n+r.total,0)}/><Metric label={reserveSummary.reservePercent+"% RESERVE TARGET"} value={reserveSummary.totalReserve}/><Metric label="RESERVE POOL" value={reserveRecords.filter(r=>r.reserve_status==="Available").length}/></div><div className="table-wrap"><table><thead><tr><th>Duty Role</th><th>Male Required</th><th>Female Required</th><th>Total Required</th></tr></thead><tbody>{dashboard.roleTotals.map(r=><tr key={r.label}><td>{r.label}</td><td>{r.male.toLocaleString()}</td><td>{r.female.toLocaleString()}</td><td><b>{(r.male+r.female).toLocaleString()}</b></td></tr>)}</tbody></table></div><div className="dash-note">Allocation order follows the original HTML rules: BPS 16+ Presiding Officers first, then BPS 16+ Senior APOs; BPS 7–15 staff fill APO and PO posts next; surplus BPS 16+ staff may fill remaining APO/PO posts. Male and female staff are never interchanged. Home-Tehsil staff are used before cross-Tehsil staff. Non-numeric BPS values are preserved but excluded from automatic allocation rather than guessed. Naib Qasid is excluded as in the current original allocation policy.</div><div className="dash-stat"><span>Eligible numeric-BPS staff (available, BPS 7+)</span><b>{staffRecords.filter(r=>{const raw=String(r.bps_text??r.source_data?.BPS??"").trim(),g=String(r.gender??r.source_data?.Gender??"").toLowerCase(),a=String(r.availability??r.source_data?.["Availability (Y/N)"]??"").toLowerCase();return raw!==""&&Number.isInteger(Number(raw))&&Number(raw)>=7&&(g==="male"||g==="female")&&["y","yes","available"].includes(a);}).length.toLocaleString()}</b></div><div className="dash-stat"><span>Non-numeric BPS values requiring review</span><b>{staffRecords.filter(r=>{const raw=String(r.bps_text??r.source_data?.BPS??"").trim();return raw!==""&&!(Number.isInteger(Number(raw)));}).length.toLocaleString()}</b></div><div className="hint">Generating assignments saves new rows as a draft first, then archives the previous active set and activates the new set. Earlier assignment records are retained as history.</div></div></>}
 {section==="Duty Assignments"&&<div className="panel"><div className="panel-head"><div><h3>Active Duty Assignments</h3><p>One employee can hold only one active role. Superseded assignment versions remain in history.</p></div><span className="tag">{operationalSummary.activeAssignments.length.toLocaleString()} active</span></div><div className="table-wrap"><table><thead><tr><th>Sr.</th><th>Polling Station</th><th>Tehsil</th><th>Role</th><th>Gender</th><th>Staff Name</th><th>CNIC</th><th>BPS</th><th>Home Tehsil</th><th>Deployment</th></tr></thead><tbody>{operationalSummary.activeAssignments.slice(0,1000).map((a:any,i:number)=>{const st=staffRecords.find(x=>x.id===a.staff_id),ps=stations.find(x=>x.id===a.station_id),sd=st?.source_data||{},ad=a.assignment_data||{};return <tr key={a.id}><td>{i+1}</td><td>{ps?.name||ad.station_name||"—"}</td><td>{ps?.source_data?.Tehsil||ad.station_tehsil||"—"}</td><td>{a.role}</td><td>{st?.gender||ad.gender||"—"}</td><td>{st?.name||sd["Name of Officer/Official"]||"—"}</td><td>{st?.cnic||sd["CNIC #"]||"—"}</td><td>{st?.bps_text||sd.BPS||"—"}</td><td>{sd.Tehsil||ad.staff_tehsil||"—"}</td><td>{ad.is_cross_tehsil?"Cross-Tehsil":"Home Tehsil"}</td></tr>;})}</tbody></table></div>{!operationalSummary.activeAssignments.length&&<div className="empty">No active duty assignments have been generated yet.</div>}</div>}
 {section==="Reserve Staff"&&<div className="panel"><div className="panel-head"><div><h3>{reserveSummary.reservePercent}% Emergency Reserve Pool</h3><p>Only eligible surplus staff are placed in the reserve pool after duty assignments; reserve targets are calculated separately by role and gender.</p></div><span className="tag">{reserveRecords.filter(r=>r.reserve_status==="Available").length.toLocaleString()} available</span></div><div className="table-wrap"><table><thead><tr><th>Sr.</th><th>Reserve Role</th><th>Staff Name</th><th>Gender</th><th>BPS</th><th>CNIC</th><th>Home Tehsil</th><th>Status</th></tr></thead><tbody>{reserveRecords.filter(r=>r.reserve_status==="Available").map((r:any,i:number)=>{const st=staffRecords.find(x=>x.id===r.staff_id),sd=st?.source_data||{},rd=r.reserve_data||{};return <tr key={r.id}><td>{i+1}</td><td>{r.reserve_role}</td><td>{st?.name||sd["Name of Officer/Official"]||"—"}</td><td>{st?.gender||rd.gender||"—"}</td><td>{st?.bps_text||sd.BPS||"—"}</td><td>{st?.cnic||sd["CNIC #"]||"—"}</td><td>{sd.Tehsil||rd.home_tehsil||"—"}</td><td>{r.reserve_status}</td></tr>;})}</tbody></table></div>{!reserveRecords.some(r=>r.reserve_status==="Available")&&<div className="empty">No available reserve staff have been generated yet.</div>}</div>}
 {section==="Training Dashboard"&&<div className="dash-grid"><div className="panel"><div className="panel-head"><div><h3>Training Resources</h3><p>Gender-matched classrooms and master trainers are used for scheduling.</p></div><div className="header-actions"><button className="btn danger" disabled={busy||!batchRecords.length} onClick={resetTrainingBatches}>Reset Generated Batches</button><button className="btn primary" disabled={busy||!operationalSummary.activeAssignments.length||!trainingPlanRecords.some((p:any)=>!batchRecords.some((b:any)=>b.plan_id===p.id))} onClick={generateTrainingBatches}>Generate Missing Plan Batches</button></div></div><div className="dash-stat"><span>Current active batches</span><b>{batchRecords.filter(b=>String(b.batch_data?.generation_status||"Active").toLowerCase()!=="superseded").length}</b></div><div className="dash-stat"><span>Historical attendance records preserved</span><b>{attendanceRecords.length}</b></div><div className="dash-stat"><span>Male master trainers</span><b>{operationalSummary.trainerMale}</b></div><div className="dash-stat"><span>Female master trainers</span><b>{operationalSummary.trainerFemale}</b></div><div className="dash-stat"><span>Available classrooms (Male / Female)</span><b>{operationalSummary.venueMale} / {operationalSummary.venueFemale}</b></div><div className="dash-stat"><span>Total available classrooms</span><b>{operationalSummary.availableVenues}</b></div><div className="dash-stat"><span>Available room capacity</span><b>{operationalSummary.venueCapacity.toLocaleString()}</b></div><div className="dash-stat"><span>Training programme definitions (not batches)</span><b>{opsCounts.plans}</b></div><div className="dash-stat"><span>Required training seats (duty + configured reserve)</span><b>{reserveSummary.totalTraining.toLocaleString()}</b></div></div><div className="panel"><h3>Training Progress</h3><div className="dash-stat"><span>Training batches</span><b>{opsCounts.batches}</b></div><div className="dash-stat"><span>Training participants</span><b>{opsCounts.participants}</b></div><div className="dash-stat"><span>Attendance records</span><b>{opsCounts.attendance}</b></div><div className="dash-stat"><span>Present</span><b>{operationalSummary.present}</b></div><div className="dash-stat"><span>Absent</span><b>{operationalSummary.absent}</b></div><div className="dash-stat"><span>Pending</span><b>{operationalSummary.pending}</b></div></div><div className="panel"><h3>Batch groups by gender</h3><div className="table-wrap"><table><thead><tr><th>Group</th><th>Male</th><th>Female</th><th>Total</th></tr></thead><tbody>{operationalSummary.batchGroups.map(x=><tr key={x.label}><td>{x.label}</td><td>{x.male}</td><td>{x.female}</td><td>{x.male+x.female}</td></tr>)}</tbody></table></div></div></div>}
 {section==="Batches Detail Summary"&&<div className="panel"><h3>Detail of Batches Required to be Prepared for Training</h3><p>Live district demand, reserve and batch counts calculated from the current polling-station records and saved training capacities. No demo figures are used.</p>{(()=>{const roles=[["Presiding Officer","MALE PRESIDING OFFICERS","FEMALE PRESIDING OFFICERS","TOTAL PRESIDING","MALE BATCHES","FEMALE BATCHES","TOTAL BATCHES","pres"],["Senior APO","MALE SR.APO","FEMALE SR.APO","TOTAL SR.APO","MALE BATCHES","FEMALE BATCHES","TOTAL BATCHES","pres"],["APO","MALE APO","FEMALE APO","TOTAL APO","MALE BATCHES","FEMALE BATCHES","TOTAL BATCHES","apo"],["PO","MALE PO","FEMALE PO","TOTAL PO","MALE BATCHES","FEMALE BATCHES","TOTAL BATCHES","po"],["Naib Qasid","MALE NAIB QASID","FEMALE NAIB QASID","TOTAL NAIB QASID","MALE BATCHES","FEMALE BATCHES","TOTAL BATCHES","po"]] as const;const pct=reserveSummary.reservePercent/100;const sizes={pres:trainingProjection.presBatchSize,apo:trainingProjection.apoBatchSize,po:trainingProjection.poBatchSize};const value=(role:string,gender:string)=>{const x=reserveSummary.categories.find((v:any)=>v.role===role&&v.gender===gender);if(x)return Number(x.duty||0);if(role==="Naib Qasid"){return calculated.reduce((n:any,s:any)=>{const rule=ruleRecords.find((r:any)=>{const d=r.rule_data||r;return r.is_active!==false&&String(d["Duty Role"]||r.role||"").toLowerCase()==="naib qasid"&&String(d["Station Type"]||r.station_type||"").toLowerCase()===String(s.psType||"").toLowerCase()&&String(d["Required Gender"]||r.gender||"").toLowerCase()===gender.toLowerCase();});if(!rule)return n;const d=rule.rule_data||rule,basis=String(d.Basis||rule.basis||"").toLowerCase(),units=basis==="station"?1:basis==="male booth"?Number(s.boothsMale||0):basis==="female booth"?Number(s.boothsFemale||0):0,per=Number(d["Posts per Unit"]??rule.per_unit??0),adjust=Number(d["Adjustment per Station"]??rule.adjustment??0)||0;return n+Math.max(0,Math.round(per*units+adjust));},0);}return 0;};const trainingSeats=(role:string,gender:string)=>{const x=reserveSummary.categories.find((v:any)=>v.role===role&&v.gender===gender);return Number(x?.training||0);};const presMaleBatches=Math.ceil((trainingSeats("Presiding Officer","Male")+trainingSeats("Senior APO","Male"))/(sizes.pres||1)),presFemaleBatches=Math.ceil((trainingSeats("Presiding Officer","Female")+trainingSeats("Senior APO","Female"))/(sizes.pres||1)),apoMaleBatches=Math.ceil((trainingSeats("APO","Male")+trainingSeats("PO","Male"))/(sizes.apo||1)),apoFemaleBatches=Math.ceil((trainingSeats("APO","Female")+trainingSeats("PO","Female"))/(sizes.apo||1));const rows:any[]=[];for(const [role,maleLabel,femaleLabel,totalLabel,maleBatchLabel,femaleBatchLabel,totalBatchLabel] of roles){const m=value(role,"Male"),f=value(role,"Female"),mr=m*pct,fr=f*pct,groupPres=role==="Presiding Officer"||role==="Senior APO",groupApo=role==="APO"||role==="PO",ms=groupPres?presMaleBatches:groupApo?apoMaleBatches:0,fs=groupPres?presFemaleBatches:groupApo?apoFemaleBatches:0,maleBatch=maleBatchLabel,femaleBatch=femaleBatchLabel,totalBatch=totalBatchLabel;rows.push({category:maleLabel,required:m,reserve:mr,total:m+mr,label:maleBatch,batches:ms},{category:femaleLabel,required:f,reserve:fr,total:f+fr,label:femaleBatch,batches:fs},{category:totalLabel,required:m+f,reserve:mr+fr,total:m+f+mr+fr,label:totalBatch,batches:ms+fs});}return <div className="table-wrap"><table><thead><tr><th>CATEGORY OF POLLING STAFF</th><th>REQUIRED</th><th>{reserveSummary.reservePercent}% RESERVE</th><th>TOTAL</th><th>BATCHES TO BE PREPARED</th><th>COUNT</th></tr></thead><tbody>{rows.map((r:any,i:number)=><tr key={i}><td>{r.category}</td><td>{r.required.toLocaleString(undefined,{maximumFractionDigits:0})}</td><td>{r.reserve.toFixed(2)}</td><td>{r.total.toFixed(2)}</td><td>{r.label}</td><td>{r.batches}</td></tr>)}</tbody></table></div>;})()}</div>}
 {section==="Training Batches"&&<div className="panel"><div className="panel-head"><div><h3>Training Batch Register</h3><p>Generated and manually created batches. Manual assignments do not alter existing batch history or attendance.</p></div><button className="btn primary" disabled={busy||!trainingPlanRecords.length} onClick={()=>setManualBatchOpen(v=>!v)}>{manualBatchOpen?"Close Manual Batch":"Create Manual Batch"}</button></div>{manualBatchOpen&&<div className="panel"><h3>Create Manual Training Batch</h3><div className="form-grid"><label>Training group<select value={manualBatchGroup} onChange={e=>{setManualBatchGroup(e.target.value);setManualBatchSelectedIds(new Set());setManualBatchTrainerId("");setManualBatchTrainer2Id("");setManualBatchCapacity(String(e.target.value==="Presiding / Senior APO"?trainingProjection.presBatchSize:trainingProjection.apoBatchSize));}}><option>Presiding / Senior APO</option><option>APO + PO combined</option></select></label><label>Gender<select value={manualBatchGender} onChange={e=>{setManualBatchGender(e.target.value);setManualBatchSelectedIds(new Set());setManualBatchVenueId("");setManualBatchTrainerId("");setManualBatchTrainer2Id("");}}><option>Male</option><option>Female</option></select></label><label>Training date<input type="date" value={manualBatchDate} onChange={e=>setManualBatchDate(e.target.value)}/></label><label>Session<select value={manualBatchSession} onChange={e=>setManualBatchSession(e.target.value)}><option>Morning</option><option>Evening</option></select></label><label>Venue / Classroom<select value={manualBatchVenueId} onChange={e=>setManualBatchVenueId(e.target.value)}><option value="">Select gender-matched room</option>{venueRecords.filter((v:any)=>String(v.gender_group||v.source_data?.gender||"").toLowerCase()===manualBatchGender.toLowerCase()&&["yes","y","available","true","1"].includes(String(v.availability??v.source_data?.availability??"yes").toLowerCase())).map((v:any)=><option key={v.id} value={v.id}>{v.name} — {v.classroom||v.source_data?.classroom||"Room"} (Capacity {v.capacity||0})</option>)}</select></label><label>{manualBatchGroup==="Presiding / Senior APO"?(manualBatchGender+" Master Trainer 1"):"Same-Gender Master Trainer"}<select value={manualBatchTrainerId} onChange={e=>setManualBatchTrainerId(e.target.value)}><option value="">Select trainer</option>{trainerRecords.filter((t:any)=>String(t.gender||"").toLowerCase()===(manualBatchGroup==="Presiding / Senior APO"?"male":manualBatchGender.toLowerCase())&&t.is_placeholder!==true&&String(t.availability_status||"").toLowerCase()==="active").map((t:any)=><option key={t.id} value={t.id}>{t.name} — {t.designation||""}</option>)}</select></label>{manualBatchGroup==="Presiding / Senior APO"&&<label>{manualBatchGender} Master Trainer 2 (same gender)<select value={manualBatchTrainer2Id} onChange={e=>setManualBatchTrainer2Id(e.target.value)}><option value="">Select second same-gender trainer</option>{trainerRecords.filter((t:any)=>String(t.gender||"").toLowerCase()===manualBatchGender.toLowerCase()&&t.id!==manualBatchTrainerId&&t.is_placeholder!==true&&String(t.availability_status||"").toLowerCase()==="active").map((t:any)=><option key={t.id} value={t.id}>{t.name} — {t.designation||""}</option>)}</select></label>}<label>Batch capacity<input type="number" min="1" value={manualBatchCapacity} onChange={e=>setManualBatchCapacity(e.target.value)}/></label></div><label>Search eligible unassigned staff<input value={manualBatchSearch} onChange={e=>setManualBatchSearch(e.target.value)} placeholder="Search name, CNIC, designation…"/></label><p>{manualBatchSelectedIds.size} staff selected. Only unassigned, available, gender-matched staff are listed. BPS 16 surplus is allowed in APO + PO only when the district setting is enabled.</p><div className="table-wrap" style={{maxHeight:360,overflowY:"auto"}}><table><thead><tr><th>Select</th><th>Name</th><th>Designation</th><th>BPS</th><th>CNIC</th><th>Gender</th></tr></thead><tbody>{staffRecords.filter((s:any)=>{const g=String(s.gender||s.source_data?.Gender||"").toLowerCase(),bps=Number(s.bps_text??s.source_data?.BPS);const q=manualBatchSearch.toLowerCase();const text=[s.name,s.cnic,s.designation,s.bps_text].join(" ").toLowerCase();const eligible=manualBatchGroup==="Presiding / Senior APO"?bps>=16:(bps>=7&&bps<=15)||(bps===16&&String(trainingDraft.allow_bps16_surplus_for_apo??"true").toLowerCase()==="true"&&seniorTrainingSeatsAssigned>=seniorTrainingSeatsRequired);return !activeTrainingStaffIds.has(s.id)&&g===manualBatchGender.toLowerCase()&&eligible&&["y","yes","available"].includes(String(s.availability||s.source_data?.["Availability (Y/N)"]||"").toLowerCase())&&(!q||text.includes(q));}).slice(0,150).map((s:any)=><tr key={s.id}><td><input type="checkbox" checked={manualBatchSelectedIds.has(s.id)} onChange={e=>setManualBatchSelectedIds(prev=>{const n=new Set(prev);if(e.target.checked)n.add(s.id);else n.delete(s.id);return n;})}/></td><td>{s.name||"—"}</td><td>{s.designation||"—"}</td><td>{s.bps_text||"—"}</td><td>{s.cnic||"—"}</td><td>{s.gender||"—"}</td></tr>)}</tbody></table></div><div className="header-actions"><button className="btn primary" disabled={busy||!manualBatchSelectedIds.size} onClick={createManualTrainingBatch}>Save Manual Batch</button><button className="btn light" onClick={()=>setManualBatchSelectedIds(new Set())}>Clear Staff Selection</button></div></div>}<div className="header-actions form-screen-filters"><select value={trainingBatchGenderFilter} onChange={e=>setTrainingBatchGenderFilter(e.target.value)}><option value="all">All genders — Male first</option><option value="Male">Male only</option><option value="Female">Female only</option></select><select value={trainingBatchGroupFilter} onChange={e=>setTrainingBatchGroupFilter(e.target.value)}><option value="all">All training groups</option><option value="pres">Presiding / Senior APO</option><option value="apo">APO + PO combined</option></select><input value={trainingBatchSearch} onChange={e=>setTrainingBatchSearch(e.target.value)} placeholder="Search batch, date, venue…"/><button className="btn light" onClick={()=>{setTrainingBatchGenderFilter("all");setTrainingBatchGroupFilter("all");setTrainingBatchSearch("");}}>Clear filters</button><button className="btn light" onClick={exportTrainingBatches}>Export Excel</button></div><div className="tag" style={{display:"inline-block",marginBottom:10}}>{trainingBatchView.length} batches shown · Male batches listed first, then Female · Batch numbers in numeric sequence</div><div className="table-wrap"><table><thead><tr><th>Batch</th><th>Date</th><th>Role Group</th><th>Gender</th><th>Venue</th><th>Master Trainer(s)</th><th>Capacity</th><th>Participants</th><th>Missing Staff</th></tr></thead><tbody>{trainingBatchView.map((b:any)=>{const count=participantRecords.filter(p=>p.batch_id===b.id).length;return <tr key={b.id}><td>{b.batch_number}</td><td>{b.training_date||"—"}</td><td>{b.role_group||"—"}</td><td>{b.gender_group||"—"}</td><td>{venueRecords.find(v=>v.id===b.venue_id)?.name||b.batch_data?.venue_name||"Not assigned"}</td><td>{[b.batch_data?.master_trainer_name,b.batch_data?.second_master_trainer_name].filter(Boolean).join(" / ")||trainerRecords.filter((t:any)=>[b.batch_data?.master_trainer_id,b.batch_data?.second_master_trainer_id].includes(t.id)).map((t:any)=>t.name).filter(Boolean).join(" / ")||"Not assigned"}</td><td>{b.capacity??"—"}</td><td>{count}</td><td>{b.batch_data?.missing_staff_count??0}</td></tr>;})}</tbody></table></div>{!trainingBatchView.length&&<div className="empty">No training batches match the selected filters.</div>}</div>}
 {section==="Training Attendance"&&<div className="panel"><div className="panel-head"><div><h3>Training Attendance Register</h3><p>Choose a gender/training group first; the batch list then shows only batches belonging to that group. Select multiple staff and save attendance together.</p></div><span className="tag">{attendanceView.length} shown / {participantRecords.filter((p:any)=>!["historical","superseded"].includes(String(p.status||"").toLowerCase())).length} assigned participants</span></div><div className="header-actions form-screen-filters"><select value={attendanceGroupFilter} onChange={e=>{setAttendanceGroupFilter(e.target.value);setAttendanceBatchFilter("all");setAttendanceSelectedIds(new Set());}}><option value="all">All gender / training groups</option><option value="male_pres">Male — Presiding / Senior APO</option><option value="female_pres">Female — Presiding / Senior APO</option><option value="male_apo">Male — APO + PO combined</option><option value="female_apo">Female — APO + PO combined</option></select><select value={attendanceBatchFilter} onChange={e=>{setAttendanceBatchFilter(e.target.value);setAttendanceSelectedIds(new Set());}}><option value="all">All batches in selected group</option>{attendanceBatchOptions.map((b:any)=><option key={b.id} value={b.id}>Batch {b.batch_number} — {b.training_date||"No date"}</option>)}</select><input value={attendanceSearch} onChange={e=>setAttendanceSearch(e.target.value)} placeholder="Search name, CNIC, tehsil…" /></div><div className="cards"><Metric label="TOTAL STAFF REGISTER" value={staffRecords.length}/><Metric label="LINKED TO TRAINING" value={attendanceActiveStaffIds.size}/><Metric label="NOT LINKED TO TRAINING" value={Math.max(0,staffRecords.length-attendanceActiveStaffIds.size)}/><Metric label="PLANNED TRAINING SEATS" value={attendancePlannedSeats}/><Metric label="BATCHES CLAIM ASSIGNED" value={attendanceDeclaredAssignedSeats}/><Metric label="PARTICIPANTS LINKED TO BATCHES" value={attendanceActiveStaffIds.size}/></div>{attendanceDeclaredAssignedSeats>attendanceActiveStaffIds.size&&<div className="notice warning">Data reconciliation required: batch records report {attendanceDeclaredAssignedSeats.toLocaleString()} assigned seats, but only {attendanceActiveStaffIds.size.toLocaleString()} active participant records are linked. {Math.max(0,attendanceDeclaredAssignedSeats-attendanceActiveStaffIds.size).toLocaleString()} participant links are missing from the register. No saved batches or attendance records were changed by this check.</div>}<div className="cards"><Metric label="PENDING IN FILTER" value={attendanceView.filter((x:any)=>String(x.effectiveStatus).toLowerCase()==="pending").length}/><Metric label="PRESENT" value={attendanceView.filter((x:any)=>["present","attended"].includes(String(x.a?.status||"").toLowerCase())).length}/><Metric label="ABSENT" value={attendanceView.filter((x:any)=>String(x.effectiveStatus).toLowerCase()==="absent").length}/><Metric label="SELECTED" value={attendanceSelectedIds.size}/></div><div className="header-actions"><button className="btn light" disabled={!attendanceView.length} onClick={()=>setAttendanceSelectedIds(new Set(attendanceView.map((x:any)=>x.p.id)))}>Select all filtered</button><button className="btn light" onClick={()=>setAttendanceSelectedIds(new Set())}>Clear selection</button><button className="btn primary" disabled={attendanceSaving||!attendanceSelectedIds.size} onClick={()=>markSelectedAttendance("Present")}>{attendanceSaving?"Saving…":"Mark selected Present"}</button><button className="btn danger" disabled={attendanceSaving||!attendanceSelectedIds.size} onClick={()=>markSelectedAttendance("Absent")}>Mark selected Absent</button></div><div className="table-wrap"><table><thead><tr><th><input aria-label="Select all visible attendance rows" type="checkbox" checked={attendanceView.length>0&&attendanceView.every((x:any)=>attendanceSelectedIds.has(x.p.id))} onChange={e=>setAttendanceSelectedIds(e.target.checked?new Set(attendanceView.map((x:any)=>x.p.id)):new Set())}/></th><th>Sr.</th><th>Staff Name</th><th>CNIC</th><th>Role</th><th>Gender</th><th>Batch</th><th>Tehsil</th><th>Training Date</th><th>Attendance Date</th><th>Status</th></tr></thead><tbody>{attendanceView.map((x:any,i:number)=><tr key={x.p.id}><td><input aria-label={"Select "+x.name} type="checkbox" checked={attendanceSelectedIds.has(x.p.id)} onChange={e=>setAttendanceSelectedIds(prev=>{const next=new Set(prev);if(e.target.checked)next.add(x.p.id);else next.delete(x.p.id);return next;})}/></td><td>{i+1}</td><td>{x.name||"—"}</td><td>{x.st?.cnic||x.st?.source_data?.["CNIC #"]||"—"}</td><td>{x.role}</td><td>{x.gender}</td><td>{x.b?.batch_number??"—"}</td><td>{dashboard.tehsils.find((t:any)=>t.id===x.st?.tehsil_id)?.name||x.st?.source_data?.Tehsil||"—"}</td><td>{x.b?.training_date||"—"}</td><td>{x.a?.attendance_date||(x.autoAbsent?x.b?.training_date:"—")||"—"}</td><td>{x.autoAbsent?"Absent (Auto)":(x.a?.status||"Pending")}</td></tr>)}</tbody></table></div>{!participantRecords.length&&<div className="empty">Generate training batches to record attendance.</div>}{participantRecords.length>0&&!attendanceView.length&&<div className="empty">No participants match these filters.</div>}</div>}
 {section==="Tehsil Absent Staff Summary"&&<div className="panel"><h3>Tehsil-wise Absent Staff Summary</h3><p>Includes manually marked absences and automatic absences when the scheduled training date has passed without an attendance record.</p><div className="summary-grid">{dashboard.tehsils.map((t:any)=>{const n=effectiveAttendanceRows.filter((x:any)=>String(x.effectiveStatus).toLowerCase()==="absent").filter((x:any)=>x.st?.tehsil_id===t.id||String(x.st?.source_data?.Tehsil||"").toLowerCase()===String(t.name).toLowerCase()).length;return <div className="metric-card" key={t.id}><span>{t.name}</span><strong>{n}</strong><small>Absent staff</small></div>;})}</div><h4>Absent Staff List</h4><div className="table-wrap"><table><thead><tr><th>Sr.</th><th>Tehsil</th><th>Name</th><th>CNIC</th><th>Gender</th><th>Role</th><th>Batch</th><th>Training Date</th><th>Remarks</th></tr></thead><tbody>{effectiveAttendanceRows.filter((x:any)=>String(x.effectiveStatus).toLowerCase()==="absent").map((x:any,i:number)=><tr key={x.p.id}><td>{i+1}</td><td>{dashboard.tehsils.find((t:any)=>t.id===x.st?.tehsil_id)?.name||x.st?.source_data?.Tehsil||"Unspecified"}</td><td>{x.name||"—"}</td><td>{x.st?.cnic||x.st?.source_data?.["CNIC #"]||"—"}</td><td>{x.gender}</td><td>{x.role}</td><td>{x.b?.batch_number??"—"}</td><td>{x.b?.training_date||x.a?.attendance_date||"—"}</td><td>{x.autoAbsent?"Automatically absent — no attendance recorded":(x.a?.remarks||"Marked absent")}</td></tr>)}</tbody></table></div>{!effectiveAttendanceRows.some((x:any)=>String(x.effectiveStatus).toLowerCase()==="absent")&&<div className="empty">No absent staff recorded. Past-dated unmarked sessions will appear here automatically.</div>}</div>} {section==="Form-III (Council)"&&<div className="panel form-document-panel">
  <div className="panel-head"><div><h3>FORM-III — List of Polling Stations for Local Councils</h3><p>Reference-style council-wise form. Each council starts on a new page; station block rows and station totals remain together.</p></div><div className="header-actions"><button className="btn light" onClick={()=>{setReportSearch("");setReportTehsil("");}}>Clear filters</button><button className="btn primary" onClick={()=>printEmsDocument("ems-print-form3")}>Print / Save PDF</button><button className="btn light" onClick={exportForm3Excel}>Download Form-III Excel</button><button className="btn light" onClick={exportCurrentReport}>Export Data Excel</button></div></div>
  <div className="header-actions form-screen-filters"><input value={reportSearch} onChange={e=>setReportSearch(e.target.value)} placeholder="Search council or polling station…"/><select value={reportTehsil} onChange={e=>setReportTehsil(e.target.value)}><option value="">All Tehsils</option>{tehsilOrder.map(t=><option key={t} value={t}>{t}</option>)}</select><span className="tag">{form3VisibleGroups.length} councils</span></div>
  <div id="ems-form3-print" className="ems-form3-print">
   {form3VisibleGroups.map((g:any)=>{
    const stationsInCouncil=g.stations||[];
    const totals=stationsInCouncil.reduce((a:any,x:any)=>({male:a.male+x.maleVoters,female:a.female+x.femaleVoters,total:a.total+x.totalVoters,maleBooths:a.maleBooths+x.maleBooths,femaleBooths:a.femaleBooths+x.femaleBooths,totalBooths:a.totalBooths+x.totalBooths}),{male:0,female:0,total:0,maleBooths:0,femaleBooths:0,totalBooths:0});const ballotPapers=Math.ceil(totals.total/100)*100;const maleStationCount=stationsInCouncil.filter((x:any)=>String(x.stationType).toLowerCase()==="male").length,femaleStationCount=stationsInCouncil.filter((x:any)=>String(x.stationType).toLowerCase()==="female").length,combinedStationCount=stationsInCouncil.filter((x:any)=>String(x.stationType).toLowerCase()==="combined").length;
    return <section className="ems-form3-council" key={g.key}>
     <header className="ems-form3-heading"><strong>FORM-III</strong><small>[See rule 13 (1)]</small><b className="ems-form3-election-title">{settingsDraft["Form title"]||"LIST OF POLLING STATIONS FOR LOCAL COUNCILS\n(LG BYE ELECTIONS IN KOHAT 2023)"}</b></header>
     <div className="ems-form3-meta"><span><b>No. &amp; Name of Local Council:</b> {g.number} - {g.name} ({g.type})</span><span><b>District:</b> {districtName}</span><span><b>Tehsil:</b> {g.tehsil}</span></div>
     <table className="ems-form3-table">
      <thead><tr><th rowSpan={2}>Sr. No.</th><th rowSpan={2}>No. &amp; Name of Polling Station</th><th colSpan={2}>In case of rural areas</th><th colSpan={2}>In case of urban areas</th><th rowSpan={2}>S. No. of voters on electoral roll</th><th colSpan={3}>Number of voters assigned to polling station</th><th colSpan={3}>Number of polling booths</th></tr><tr><th>Electoral Area</th><th>Block</th><th>Electoral Area</th><th>Block</th><th>Male</th><th>Female</th><th>Total</th><th>Male</th><th>Female</th><th>Total</th></tr></thead>
      {stationsInCouncil.map((st:any,si:number)=>{
       const blocks=st.blocks.length?st.blocks:[{code:"",ruralArea:"",ruralBlock:"",urbanArea:"",urbanBlock:"",maleVoters:0,femaleVoters:0}];
       return <tbody key={st.id}>
        {blocks.map((b:any,bi:number)=><tr className="ems-form3-block-row" key={st.id+"-"+bi}><td>{si+1}.{bi+1}</td><td><b>{st.stationType||g.type} PS No. {st.psNo||"—"}</b><small>Tehsil PS No. {st.tehsilPSNo||"—"}</small>{st.stationName}</td><td>{b.ruralArea}</td><td className="num">{b.ruralBlock||((b.ruralArea||b.urbanArea)?"":b.code)}</td><td>{b.urbanArea}</td><td className="num">{b.urbanBlock}</td><td className="num">{(Number(b.maleVoters||0)+Number(b.femaleVoters||0)).toLocaleString()}</td><td className="num">{Number(b.maleVoters||0).toLocaleString()}</td><td className="num">{Number(b.femaleVoters||0).toLocaleString()}</td><td className="num">{(Number(b.maleVoters||0)+Number(b.femaleVoters||0)).toLocaleString()}</td><td></td><td></td><td></td></tr>)}
        <tr className="ems-form3-station-total"><td colSpan={6} className="right">Polling Station Total — {st.stationName}</td><td></td><td className="num">{st.maleVoters.toLocaleString()}</td><td className="num">{st.femaleVoters.toLocaleString()}</td><td className="num">{st.totalVoters.toLocaleString()}</td><td className="num">{st.maleBooths}</td><td className="num">{st.femaleBooths}</td><td className="num">{st.totalBooths}</td></tr>
       </tbody>;
      })}
      <tfoot><tr><th colSpan={7} className="right">Council Total</th><th>{totals.male.toLocaleString()}</th><th>{totals.female.toLocaleString()}</th><th>{totals.total.toLocaleString()}</th><th>{totals.maleBooths}</th><th>{totals.femaleBooths}</th><th>{totals.totalBooths}</th></tr></tfoot>
     </table>
     <div className="ems-form3-council-summary"><b>VC/NC-wise Summary for {g.number} - {g.name}:</b><table><thead><tr><th>COUNCIL</th><th>TYPE</th><th>STATIONS</th><th>M STNS</th><th>F STNS</th><th>C STNS</th><th>M VOTERS</th><th>F VOTERS</th><th>TOTAL</th><th>M BOOTHS</th><th>F BOOTHS</th><th>TOTAL BOOTHS</th><th>BALLOT PAPERS</th></tr></thead><tbody><tr><td>{g.name}</td><td>{g.type}</td><td>{stationsInCouncil.length}</td><td>{maleStationCount}</td><td>{femaleStationCount}</td><td>{combinedStationCount}</td><td>{totals.male.toLocaleString()}</td><td>{totals.female.toLocaleString()}</td><td><b>{totals.total.toLocaleString()}</b></td><td>{totals.maleBooths}</td><td>{totals.femaleBooths}</td><td>{totals.totalBooths}</td><td>{ballotPapers.toLocaleString()}</td></tr></tbody></table></div>
     <div className="ems-form3-certificate"><b>CERTIFICATE</b><p>It is hereby certified:-</p><ol><li>That No Electoral Area forming part of Constituency is left out.</li><li>That all the polling stations are within the radius of two KM/from the residence of the voters.</li><li>That correct assignment of voters has been given against each polling station and total voters at each electoral area have been checked their correctness.</li><li>That all the buildings of polling stations were got verified by the committee and are in operative condition.</li><li>No polling station is located out side the boundaries of the constituency.</li></ol></div>
     <div className="ems-form3-signatures"><div><b>(Muhammad Nawaz)</b><br/>District Returning Officer/<br/>Deputy Commissioner,<br/>Kohat</div><div><b>(Abdul Wakeel)</b><br/>Returning Officer/<br/>AD IT REC Kohat,<br/>Kohat</div></div>
    </section>;
   })}
   {!form3VisibleGroups.length&&<div className="empty">No council records are available for this filter.</div>}
  </div>
 </div>}
 {section==="Proforma-A (Mayor/Chairman Ballot)"&&<div className="panel form-document-panel"><div className="panel-head"><div><h3>PROFORMA-A — Mayor / Chairman Ballot Paper Summary</h3><p>Tehsil-wise summary and district total are placed above the polling-station detail table.</p></div><div className="header-actions"><button className="btn light" onClick={()=>{setReportSearch("");setReportTehsil("");}}>Clear filters</button><button className="btn primary" onClick={()=>printEmsDocument("ems-print-proforma")}>Print / Save PDF</button><button className="btn light" onClick={exportCurrentReport}>Export Excel</button></div></div><div className="ems-proforma-print"><div className="ems-total-strip"><div><span>District</span><b>{districtName}</b></div><div><span>Polling Stations</span><b>{proformaASummary.reduce((a:any,x:any)=>a+x.PollingStations,0).toLocaleString()}</b></div><div><span>Registered Voters</span><b>{proformaASummary.reduce((a:any,x:any)=>a+x.RegisteredVoters,0).toLocaleString()}</b></div><div><span>Ballot Papers</span><b>{proformaASummary.reduce((a:any,x:any)=>a+x.BallotPapers,0).toLocaleString()}</b></div><div><span>Ballot Books</span><b>{proformaASummary.reduce((a:any,x:any)=>a+x.BallotBooks,0).toLocaleString()}</b></div></div><h4>Tehsil-wise Summary</h4><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Polling Stations</th><th>Registered Voters</th><th>Ballot Papers</th><th>Ballot Books</th></tr></thead><tbody>{proformaASummary.map((r:any)=><tr key={r.Tehsil}><td>{r.Tehsil}</td><td>{r.PollingStations}</td><td>{r.RegisteredVoters.toLocaleString()}</td><td>{r.BallotPapers.toLocaleString()}</td><td>{r.BallotBooks.toLocaleString()}</td></tr>)}<tr className="ems-district-total"><th>District Total</th>{["PollingStations","RegisteredVoters","BallotPapers","BallotBooks"].map(k=><th key={k}>{proformaASummary.reduce((a:any,x:any)=>a+Number(x[k]||0),0).toLocaleString()}</th>)}</tr></tbody></table></div><h4>Polling Station Detail</h4><div className="table-wrap"><table><thead><tr><th>Sr.</th><th>Tehsil</th><th>Council</th><th>Polling Station</th><th>Registered Voters</th><th>Ballot Papers</th><th>Books (100 pages)</th></tr></thead><tbody>{reportRows.filter((r:any)=>"RegisteredVoters" in r&&(!reportTehsil||r.Tehsil===reportTehsil)&&(!reportSearch||Object.values(r).join(" ").toLowerCase().includes(reportSearch.toLowerCase()))).map((r:any,i:number)=><tr key={i}><td>{i+1}</td><td>{r.Tehsil}</td><td>{r.Council}</td><td>{r.PollingStation}</td><td>{Number(r.RegisteredVoters||0).toLocaleString()}</td><td>{Number(r.BallotPapers||0).toLocaleString()}</td><td>{Number(r.BallotBooks||0).toLocaleString()}</td></tr>)}</tbody></table></div></div></div>}
 {section==="Proforma-B (5 Categories Ballot)"&&<div className="panel form-document-panel"><div className="panel-head"><div><h3>PROFORMA-B — Ballot Papers (Five Categories)</h3><p>Tehsil-wise category totals and district total appear above the station details.</p></div><div className="header-actions"><button className="btn light" onClick={()=>{setReportSearch("");setReportTehsil("");}}>Clear filters</button><button className="btn primary" onClick={()=>printEmsDocument("ems-print-proforma")}>Print / Save PDF</button><button className="btn light" onClick={exportCurrentReport}>Export Excel</button></div></div><div className="ems-proforma-print"><div className="ems-total-strip"><div><span>District</span><b>{districtName}</b></div><div><span>Polling Stations</span><b>{proformaBSummary.reduce((a:any,x:any)=>a+x.PollingStations,0).toLocaleString()}</b></div><div><span>Total Voters</span><b>{proformaBSummary.reduce((a:any,x:any)=>a+x.TotalVoters,0).toLocaleString()}</b></div><div><span>All Category Papers</span><b>{["General","Women","PeasantWorker","Youth","Minority"].reduce((a,k)=>a+proformaBSummary.reduce((b:any,x:any)=>b+Number(x[k]||0),0),0).toLocaleString()}</b></div><div><span>Total Books</span><b>{proformaBSummary.reduce((a:any,x:any)=>a+x.TotalBooks,0).toLocaleString()}</b></div></div><h4>Tehsil-wise Summary</h4><div className="table-wrap"><table><thead><tr><th>Tehsil</th><th>Stations</th><th>Voters</th><th>General</th><th>Women</th><th>Peasant / Worker</th><th>Youth</th><th>Minority</th><th>Total Books</th></tr></thead><tbody>{proformaBSummary.map((r:any)=><tr key={r.Tehsil}><td>{r.Tehsil}</td><td>{r.PollingStations}</td><td>{r.TotalVoters.toLocaleString()}</td><td>{r.General.toLocaleString()}</td><td>{r.Women.toLocaleString()}</td><td>{r.PeasantWorker.toLocaleString()}</td><td>{r.Youth.toLocaleString()}</td><td>{r.Minority.toLocaleString()}</td><td>{r.TotalBooks.toLocaleString()}</td></tr>)}<tr className="ems-district-total"><th>District Total</th>{["PollingStations","TotalVoters","General","Women","PeasantWorker","Youth","Minority","TotalBooks"].map(k=><th key={k}>{proformaBSummary.reduce((a:any,x:any)=>a+Number(x[k]||0),0).toLocaleString()}</th>)}</tr></tbody></table></div><h4>Polling Station Detail</h4><div className="table-wrap"><table><thead><tr><th>Sr.</th><th>Tehsil</th><th>Council</th><th>Polling Station</th><th>Total Voters</th><th>General</th><th>Women</th><th>Peasant / Worker</th><th>Youth</th><th>Minority</th><th>Total Books</th></tr></thead><tbody>{reportRows.filter((r:any)=>"General" in r&&(!reportTehsil||r.Tehsil===reportTehsil)&&(!reportSearch||Object.values(r).join(" ").toLowerCase().includes(reportSearch.toLowerCase()))).map((r:any,i:number)=><tr key={i}><td>{i+1}</td><td>{r.Tehsil}</td><td>{r.Council}</td><td>{r.PollingStation}</td>{["TotalVoters","General","Women","PeasantWorker","Youth","Minority","TotalBooks"].map(k=><td key={k}>{Number(r[k]||0).toLocaleString()}</td>)}</tr>)}</tbody></table></div></div></div>}
 {section==="Packing-Invoice (Form-XIII)"&&<div className="panel form-document-panel"><div className="panel-head"><div><h3>PACKING INVOICE — FORM-XIII</h3><p>Legal portrait page; four serial-number fields remain blank for manual completion, as in the reference form.</p></div><div className="header-actions"><button className="btn light" disabled={!packingInvoiceCurrent} onClick={()=>setPackingIndex(Math.max(0,packingIndex-1))}>Previous</button><button className="btn light" disabled={!packingInvoiceCurrent||packingIndex>=packingInvoiceRows.length-1} onClick={()=>setPackingIndex(Math.min(packingInvoiceRows.length-1,packingIndex+1))}>Next</button><button className="btn primary" disabled={!packingInvoiceCurrent} onClick={()=>printEmsDocument("ems-print-packing")}>Print / Save PDF</button></div></div><div className="header-actions form-screen-filters"><select value={packingTehsil} onChange={e=>{setPackingTehsil(e.target.value);setPackingIndex(0);}}><option value="">All Tehsils</option>{tehsilOrder.map(t=><option key={t} value={t}>{t}</option>)}</select><select value={packingIndex} onChange={e=>setPackingIndex(Number(e.target.value))}>{packingInvoiceRows.map((r:any,i:number)=><option key={i} value={i}>{i+1}. {r.Tehsil} — {r.PollingStation}</option>)}</select><span className="tag">Invoice {packingInvoiceRows.length?packingIndex+1:0} of {packingInvoiceRows.length}</span></div>{packingInvoiceCurrent?<article id="ems-packing-invoice-print" className="ems-packing-invoice"><header><b>FORM-XIII</b><small>[See rule 34 (2)]</small><h2>PACKING INVOICE</h2><span>Election to the Local Government</span></header><table className="ems-pi-details"><tbody><tr><th>1. No. and name of Local Council</th><td colSpan={6}>{packingInvoiceCurrent.Council}</td></tr><tr><th>2. District</th><td>{districtName}</td><th>Tehsil</th><td colSpan={4}>{packingInvoiceCurrent.Tehsil}</td></tr><tr><th>3. No. and name of polling station</th><td colSpan={6}>Tehsil PS No. {packingInvoiceCurrent.TehsilPSNo} | NC/VC PS No. {packingInvoiceCurrent.NCVCPSNo}<br/><b>{packingInvoiceCurrent.PollingStation}</b></td></tr><tr><th>4. No. of voters assigned to the polling station</th><th>Male</th><td>{packingInvoiceCurrent.MaleVoters}</td><th>Female</th><td>{packingInvoiceCurrent.FemaleVoters}</td><th>Total</th><td>{packingInvoiceCurrent.TotalVoters}</td></tr><tr><th>5. No. of booths</th><th>Male</th><td>{packingInvoiceCurrent.MaleBooths}</td><th>Female</th><td>{packingInvoiceCurrent.FemaleBooths}</td><th>Total</th><td>{packingInvoiceCurrent.TotalBooths}</td></tr></tbody></table><h3>6. Details of ballot papers</h3><table className="ems-pi-ballot"><thead><tr><th>Description (Council / Polling Station)</th><th>Quantity of ballot papers</th><th>No. of books</th><th>Sr. No. of books From</th><th>Sr. No. of books To</th><th>Sr. No. of ballot papers From</th><th>Sr. No. of ballot papers To</th></tr></thead><tbody><tr><td>{packingInvoiceCurrent.Council} / {packingInvoiceCurrent.PollingStation}</td><td>{packingInvoiceCurrent.BallotPapers}</td><td>{packingInvoiceCurrent.BallotBooks}</td><td></td><td></td><td></td><td></td></tr></tbody></table><h3>7. Official code mark stamps</h3><table className="ems-pi-details"><tbody><tr><th>(a) Quantity</th><td>{packingInvoiceCurrent.CodeMarkQuantity}</td></tr><tr><th>(b) Codes</th><td>______________________________</td></tr></tbody></table><div className="ems-pi-code-grid">{["i","ii","iii","iv","v","vi","vii","viii","ix","x"].map(x=><div key={x}>({x}) ____________________________</div>)}</div><table className="ems-pi-details ems-pi-items"><tbody><tr><th>8. Rubber stamps for marking ballot papers</th><td>{packingInvoiceCurrent.RubberStamps}</td></tr><tr><th>9. Serial number of brass seal</th><td>{packingInvoiceCurrent.BrassSeal}</td></tr><tr><th>10. Indelible ink vials</th><td>{packingInvoiceCurrent.IndelibleInkVials}</td></tr><tr><th>11. Plastic seals for ballot boxes</th><td>{packingInvoiceCurrent.PlasticSeals}</td></tr><tr><th>12. Standardized stamp pads</th><td>{packingInvoiceCurrent.StampPads}</td></tr><tr><th>13. Standard stationery pack</th><td>{packingInvoiceCurrent.StationeryPack}</td></tr></tbody></table><div className="ems-pi-received">Received above articles in sealed bag</div><div className="ems-pi-signatures"><div>Signature of the Presiding Officer</div><div>Signature of the Returning Officer</div></div><div className="ems-pi-date">Date: ____________________</div></article>:<div className="empty">No polling-station invoice data is available for this district.</div>}</div>}
 {section==="Relations Check"&&<div className="panel"><h3>Database relationship checks</h3><div className="cards"><Metric label="TEHSILS" value={counts.tehsils}/><Metric label="STATIONS" value={counts.stations}/><Metric label="CENSUS BLOCKS" value={counts.blocks}/><Metric label="ALLOCATIONS" value={counts.allocations}/></div><p>{counts.blocks>0&&counts.allocatedBlocks===counts.blocks&&counts.allocations>=counts.blocks?"All unique census blocks are linked to at least one polling station.":"Relationship counts need review: one or more unique census blocks may not be linked to a polling station."}</p><button className="btn light" onClick={loadDistrictData}>Recheck PostgreSQL counts</button></div>}
 {reportPageNames.has(section)&&!["Form-III (Council)","Proforma-A (Mayor/Chairman Ballot)","Proforma-B (5 Categories Ballot)","Packing-Invoice (Form-XIII)"].includes(section)&&<div className="panel"><div className="panel-head"><div><h3>{section}</h3><p>Live report generated from the selected district's saved Supabase records. Calculated figures are read-only here; edit source records in their register pages.</p></div><div className="header-actions"><button className="btn light" onClick={()=>{setReportSearch("");setReportTehsil("");}}>Clear filters</button><button className="btn light" onClick={()=>window.print()}>Print</button><button className="btn primary" onClick={exportCurrentReport}>Export Excel</button></div></div>{section==="Training Plan - Pres & Sr APO"&&<div className="panel" style={{marginBottom:16}}><h3>Presiding / Senior APO batch calculation</h3><p>Male and female participants are scheduled separately. Each gender group is rounded up independently because staff cannot be mixed between gender-specific batches.</p><div className="table-wrap"><table><thead><tr><th>Gender</th><th>Duty + 5% reserve seats</th><th>Capacity</th><th>Calculation</th><th>Required batches</th></tr></thead><tbody>{trainingProjection.groups.filter((g:any)=>g.group==="Presiding / Senior APO").map((g:any)=><tr key={g.gender}><td>{g.gender}</td><td>{g.seats.toLocaleString()}</td><td>{g.size}</td><td>{g.seats.toLocaleString()} ÷ {g.size} = {(g.seats/g.size).toFixed(2)} → round up</td><td><b>{g.batches}</b></td></tr>)}</tbody><tfoot><tr><th>Total</th><th>{trainingProjection.groups.filter((g:any)=>g.group==="Presiding / Senior APO").reduce((n:number,g:any)=>n+g.seats,0).toLocaleString()}</th><th>Separate groups</th><th>Male batches + Female batches</th><th>{trainingProjection.groups.filter((g:any)=>g.group==="Presiding / Senior APO").reduce((n:number,g:any)=>n+g.batches,0)}</th></tr></tfoot></table></div><div className="dash-note">Male and female groups are calculated separately using the current district demand, reserve setting and available room capacity. The projected count is not the same as saved batch records.</div></div>}{section==="Training Plan - APO & PO"&&<div className="panel" style={{marginBottom:16}}><h3>APO / PO batch calculation</h3><p>APO and Polling Officer participants remain in the same gender-specific batches. Male and female groups are rounded up separately.</p><div className="table-wrap"><table><thead><tr><th>Gender</th><th>APO + PO seats (including reserve)</th><th>Capacity</th><th>Calculation</th><th>Required batches</th></tr></thead><tbody>{trainingProjection.groups.filter((g:any)=>g.group==="APO + PO combined").map((g:any)=><tr key={g.gender}><td>{g.gender}</td><td>{g.seats.toLocaleString()}</td><td>{g.size}</td><td>{g.seats.toLocaleString()} ÷ {g.size} = {(g.seats/g.size).toFixed(2)} → round up</td><td><b>{g.batches}</b></td></tr>)}</tbody><tfoot><tr><th>Total</th><th>{trainingProjection.groups.filter((g:any)=>g.group==="APO + PO combined").reduce((n:number,g:any)=>n+g.seats,0).toLocaleString()}</th><th>Separate groups</th><th>Male batches + Female batches</th><th>{trainingProjection.groups.filter((g:any)=>g.group==="APO + PO combined").reduce((n:number,g:any)=>n+g.batches,0)}</th></tr></tfoot></table></div><div className="dash-note">These are live projections from the selected district's APO and PO demand, configured reserve percentage, batch capacity and available room capacity. APO and PO are combined within each gender group.</div></div>}<div className="header-actions" style={{marginBottom:12}}><input value={reportSearch} onChange={e=>setReportSearch(e.target.value)} placeholder="Search this report…" style={{minWidth:220}}/><select value={reportTehsil} onChange={e=>setReportTehsil(e.target.value)}><option value="">All Tehsils</option>{tehsilOrder.map(t=><option key={t} value={t}>{t}</option>)}</select><span className="tag">{filteredReportRows.length.toLocaleString()} rows · {activeDistrict?.name||"District"}</span></div>{filteredReportRows.length?<div className="table-wrap"><table><thead><tr>{Object.keys(filteredReportRows[0]).map(k=><th key={k}>{k.replaceAll("_"," ")}</th>)}</tr></thead><tbody>{filteredReportRows.slice(0,2000).map((r:any,i:number)=><tr key={i}>{Object.keys(filteredReportRows[0]).map(k=><td key={k}>{typeof r[k]==="number"?r[k].toLocaleString():String(r[k]??"—")}</td>)}</tr>)}</tbody></table>{filteredReportRows.length>2000&&<div className="hint">Showing first 2,000 rows. Export Excel to get the full report.</div>}</div>:<div className="empty">{section.includes("Form-I")||section.includes("Form-II")?"No active duty assignments exist yet. Generate and save duty assignments first; these forms will then populate from those records.":section.includes("Training")||section.includes("Batches")||section.includes("Pairs")?"No saved training batches or participants exist yet. Generate batches after duty assignments are verified.":"No source records are available for this report in the selected district."}</div>}
 {(section==="Training Plan - Pres & Sr APO"||section==="Training Plan - APO & PO")&&<div className="panel" style={{marginTop:18}}><div className="panel-head"><div><h3>{section==="Training Plan - Pres & Sr APO"?"Detail of Batches Prepared for Presiding Officers & Senior APOs":"Detail of Batches Prepared for APOs & Polling Officers"}</h3><p>Each row is a saved batch from this district's database. Participant counts, dates, trainer, venue and shortage status are read from the saved batch, participant, staff, trainer and venue records.</p></div><div className="header-actions"><span className="tag">{trainingPlanDetailRows.length} saved batches</span><button className="btn danger" disabled={busy||!trainingPlanDetailRows.length} onClick={()=>resetTrainingPlanBatches(section==="Training Plan - Pres & Sr APO"?"presiding_srapo":"apo_po")}>Reset This Plan Only</button></div></div>{trainingPlanDetailRows.length?<div className="table-wrap"><table><thead>{section==="Training Plan - Pres & Sr APO"?<tr><th>Sr</th><th>Gender</th><th>Batch</th><th>District</th><th>Tehsil</th><th>Constituency</th><th>Date</th><th>M Pres</th><th>F Pres</th><th>Total Pres</th><th>M SrAPO</th><th>F SrAPO</th><th>Total SrAPO</th><th>Grand Total</th><th>Trainings</th><th>Master Trainers</th><th>Venue</th><th>Status</th></tr>:<tr><th>Sr</th><th>Gender</th><th>Batch</th><th>District</th><th>Tehsil</th><th>Constituency</th><th>Date</th><th>M APO</th><th>F APO</th><th>Total APO</th><th>M PO</th><th>F PO</th><th>Total PO</th><th>Grand Total</th><th>Trainings</th><th>Master Trainers</th><th>Venue</th><th>Status</th></tr>}</thead><tbody>{trainingPlanDetailRows.map((r:any)=><tr key={r.Sr+"-"+r.Gender+"-"+r.Batch}><td>{r.Sr}</td><td>{r.Gender}</td><td>{r.Batch}</td><td>{r.District}</td><td>{r.Tehsil}</td><td>{r.Constituency}</td><td>{r.Date}</td>{section==="Training Plan - Pres & Sr APO"?<><td>{r.Gender==="Male"?r.MPres:0}</td><td>{r.Gender==="Female"?r.TotalPres:0}</td><td>{r.TotalPres}</td><td>{r.Gender==="Male"?r.MSrAPO:0}</td><td>{r.Gender==="Female"?r.TotalSrAPO:0}</td><td>{r.TotalSrAPO}</td></>:<><td>{r.Gender==="Male"?r.MAPO:0}</td><td>{r.Gender==="Female"?r.TotalAPO:0}</td><td>{r.TotalAPO}</td><td>{r.Gender==="Male"?r.MPO:0}</td><td>{r.Gender==="Female"?r.TotalPO:0}</td><td>{r.TotalPO}</td></>}<td><b>{r.GrandTotal}</b></td><td>{r.Trainings}</td><td>{r.MasterTrainers}</td><td>{r.Venue}</td><td>{r.Status}</td></tr>)}</tbody></table></div>:<div className="empty">No saved batches exist for this training plan yet. The table will populate automatically after batches are generated or manually created.</div>}</div>}
 </div>}
 {recordModal&&<div className="modal-backdrop" role="presentation" onClick={e=>{if(e.target===e.currentTarget)setRecordModal(null);}}><div className="modal-card" role="dialog" aria-modal="true"><div className="panel-head"><div><div className="eyebrow">DATABASE RECORD</div><h2>{recordModal.record?"Edit":"Add"} {recordModal.kind}</h2><p>Fields below are saved to the actual Supabase columns and source data.</p></div><button className="btn light" onClick={()=>setRecordModal(null)}>Close</button></div><div className="record-form-grid">{Object.entries(recordDraft).map(([key,value])=><label key={key}><span>{key}</span>{key==="Gender"&&["Staff Data","Master Trainers"].includes(recordModal.kind)||key==="Gender"&&recordModal.kind==="Training Venues"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option value="">Select</option>{(recordModal.kind==="Training Venues"?["Male","Female"]:["Male","Female"]).map(x=><option key={x}>{x}</option>)}</select>:key==="Availability"&&recordModal.kind==="Staff Data"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option>Y</option><option>N</option></select>:key==="Availability"&&recordModal.kind==="Training Venues"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option>Yes</option><option>No</option></select>:key==="Sessions"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option>Both</option><option>Morning</option><option>Evening</option></select>:key==="Destination Station ID"&&recordModal.kind==="Block Allocations"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option value="">Select destination polling station</option>{stations.filter(x=>{const block=blockRecords.find(b=>String(b.block_code||b.source_data?.["Census Block Code"]||"").trim().toLowerCase()===String(recordDraft["Census Block Code"]||"").trim().toLowerCase());return !block||String(x.source_data?.Tehsil||"").trim().toLowerCase()===String(block.source_data?.Tehsil||"").trim().toLowerCase();}).map(x=><option key={x.id} value={x.id}>{x.ps_number} — {x.name} ({x.station_type})</option>)}</select>:key==="Station Type"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option>Male</option><option>Female</option><option>Combined</option></select>:key==="Council Type"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option>NC</option><option>VC</option></select>:key==="Active"?<select value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}><option value="true">Active</option><option value="false">Inactive</option></select>:<input type={key.includes("Date")?"date":key==="Setting Value"?"text":key==="Capacity"||key.includes("Booths")||key.includes("Voters")||key.includes("Days")||key.includes("Unit")||key.includes("Adjustment")?"number":"text"} value={value} onChange={e=>setRecordDraft(p=>({...p,[key]:e.target.value}))}/>}</label>)}</div><div className="header-actions"><button className="btn light" onClick={()=>setRecordModal(null)}>Cancel</button><button className="btn primary" disabled={recordModal.kind==="Master Trainers"?trainerSavingIds.has(recordModal.record?.id||"new"):busy} onClick={saveMasterRecord}>{(recordModal.kind==="Master Trainers"?trainerSavingIds.has(recordModal.record?.id||"new"):busy)?"Saving…":"Save to database"}</button></div></div></div>}
 <footer>KPK Election Management System · Supabase PostgreSQL is the operational data store · Staff/trainer/venue imports are separate modules</footer></main></div>;
}
function displayUploadRecord(r:any,kind:string){
 const src=r?.source_data||r?.rule_data||r?.plan_data||{};
 if(kind==="Staff Data")return {"S.No":r.source_staff_id??src["S.No"]??"","Name of Officer/Official":r.name??src["Name of Officer/Official"]??"","Designation":r.designation??src.Designation??"","BPS":r.bps_text??src.BPS??"","CNIC #":r.cnic??src["CNIC #"]??"","Gender":r.gender??src.Gender??"","Department":r.department??src.Department??"","Tehsil":src.Tehsil??"","Place of Posting":r.place_of_posting??src["Place of Posting"]??"","Mobile #":r.mobile??src["Mobile #"]??"","Qualification":r.qualification??src.Qualification??"","Date of Retirement":r.date_of_retirement??src["Date of Retirement"]??"","Availability (Y/N)":r.availability??src["Availability (Y/N)"]??"","Remarks":r.remarks??src.Remarks??""};
 if(kind==="Master Trainers")return {"S.No":src["S.No"]??src["Trainer ID"]??r.trainer_id??"","Master Trainer Name":r.name??src["Master Trainer Name"]??"","Designation":r.designation??src.Designation??"","BPS":r.bps_text??src.BPS??"","CNIC":r.cnic??src.CNIC??"","Gender":r.gender??src.Gender??"","Department":r.department??src.Department??"","Mobile Number":r.mobile??src["Mobile Number"]??"","Assigned Training Category":r.assigned_training_category??src["Assigned Training Category"]??"","Verification Status":r.is_placeholder===true?"Pending":"Verified","Availability Status":r.availability_status??src["Availability Status"]??"","Remarks":r.remarks??src.Remarks??""};
 if(kind==="Training Venues")return {"Venue Name":r.name??src.venue_name??src["Venue Name"]??"","Classroom Name/No.":r.classroom??src.classroom??src["Classroom Name/No."]??"","Gender":r.gender_group??src.gender??src.Gender??"","Maximum Capacity":r.capacity??src.capacity??src["Maximum Capacity"]??"","Venue Address":r.venue_address??src["Venue Address"]??"","Availability (Yes/No)":r.availability??src.availability??src["Availability (Yes/No)"]??"","Available Sessions":r.available_sessions??src.sessions??src["Available Sessions"]??"","Available From":r.available_from??src.available_from??src["Available From"]??"","Available To":r.available_to??src.available_to??src["Available To"]??""};
 if(kind==="Demand Rules")return {"Duty Role":r.role??src["Duty Role"]??"","Station Type":r.station_type??src["Station Type"]??"","Required Gender":r.gender??src["Required Gender"]??"","Basis":r.basis??src.Basis??"","Posts per Unit":r.per_unit??src["Posts per Unit"]??"","Adjustment per Station":r.adjustment??src["Adjustment per Station"]??"","Active":r.is_active??src.Active??true};
 if(kind==="Training Plans")return {"Plan Type":r.plan_type??src["Plan Type"]??"","Plan Name":r.name??src["Plan Name"]??"","Start Date":r.start_date??src["Start Date"]??"","End Date":r.end_date??src["End Date"]??"","Duration Days":r.duration_days??src["Duration Days"]??"","Batch Capacity":r.batch_capacity??src["Batch Capacity"]??""};
 return r||{};
}
function Metric({label,value}:{label:string,value:number}){return <div className="metric"><div>{label}</div><strong>{value.toLocaleString()}</strong></div>}
function Empty(){return <div className="empty">No polling stations found for this district. Upload the primary DATA workbook.</div>}
