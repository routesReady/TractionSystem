const mongoose=require('mongoose');

const sourceSchema=new mongoose.Schema({
  key:{type:String,unique:true,required:true}, fileName:String, contentType:String, fileData:{type:Buffer}, workbookVersionId:{type:String,default:''}, uploadedAt:{type:Date,default:Date.now},
  rows:{type:[mongoose.Schema.Types.Mixed],default:[]},
  columns:{type:[mongoose.Schema.Types.Mixed],default:[]},
  dropdowns:{worked:{type:[String],default:[]},noReason:{type:[String],default:[]}}
},{timestamps:true});


const sourceWorkbookSchema=new mongoose.Schema({
  key:{type:String,required:true,index:true},
  versionId:{type:String,required:true},
  fileName:{type:String,required:true},
  contentType:{type:String,default:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'},
  fileData:{type:Buffer,required:true},
  uploadedAt:{type:Date,default:Date.now}
},{timestamps:true});
sourceWorkbookSchema.index({key:1,versionId:1},{unique:true});

const savedSchema=new mongoose.Schema({
  searchDate:{type:String,required:true}, weekday:{type:String,required:true}, sourceRow:{type:Number,required:true}, addedAt:{type:Date,default:Date.now},
  row:{type:mongoose.Schema.Types.Mixed,required:true},
  shedRemark:{type:String,default:''},
  oem:{type:String,default:''},
  shedRemarkClosed:{type:Boolean,default:false},
  oemRemarkClosed:{type:Boolean,default:false}
},{timestamps:true});
savedSchema.index({searchDate:1,sourceRow:1},{unique:true});
// Supports date-filtered saved-data/report reads and chronological exports.
savedSchema.index({createdAt:-1});
savedSchema.index({'row.dir':1,searchDate:1});
// Supports the common date-range table query and date/source-row dashboard join.
savedSchema.index({searchDate:1,createdAt:-1});
savedSchema.index({searchDate:1,'row.locoNo':1});

const userSchema=new mongoose.Schema({
  username:{type:String,required:true,trim:true},
  role:{type:String,enum:['admin','admin_limited','shed','oem'],required:true},
  shedIdentifier:{type:String,default:''},
  oemIdentifier:{type:String,default:''},
  passwordHash:{type:String,required:true},
  mobileNumber:{type:String,default:''},
  isActive:{type:Boolean,default:true},
  authVersion:{type:Number,default:0},
  mustChangePassword:{type:Boolean,default:false}
},{timestamps:true});
userSchema.index({username:1,role:1},{unique:true});
userSchema.index({username:1});

const activeSessionSchema=new mongoose.Schema({
  sessionId:{type:String,unique:true,required:true,index:true},
  userId:{type:mongoose.Schema.Types.ObjectId,ref:'User',required:true,index:true},
  username:{type:String,required:true},
  role:{type:String,enum:['admin','admin_limited','shed','oem'],required:true,index:true},
  loginAt:{type:Date,default:Date.now},
  lastActivityAt:{type:Date,default:Date.now},
  expiresAt:{type:Date,required:true},
  active:{type:Boolean,default:true,index:true}
},{timestamps:true});
activeSessionSchema.index({active:1,role:1,lastActivityAt:1});


const loginHistorySchema=new mongoose.Schema({
  sessionId:{type:String,required:true,unique:true,index:true},
  userId:{type:mongoose.Schema.Types.ObjectId,ref:'User',index:true},
  username:{type:String,required:true,index:true},
  role:{type:String,enum:['admin','admin_limited','shed','oem'],required:true,index:true},
  loginAt:{type:Date,required:true,index:true},
  logoutAt:{type:Date,default:null},
  lastActivityAt:{type:Date,default:null},
  status:{type:String,enum:['Active','Logged Out','Expired'],default:'Active',index:true}
},{timestamps:true});
loginHistorySchema.index({loginAt:-1});
loginHistorySchema.index({status:1,loginAt:-1});

const passwordResetRequestSchema=new mongoose.Schema({
  requestId:{type:String,unique:true,required:true},
  username:{type:String,required:true},
  role:{type:String,enum:['shed','oem'],required:true},
  mobileNumber:{type:String,required:true},
  name:{type:String,default:''}, designation:{type:String,default:''}, userType:{type:String,default:''}, hqStation:{type:String,default:''}, division:{type:String,default:''}, emailAddress:{type:String,default:''},
  status:{type:String,enum:['Pending','Approved','Rejected'],default:'Pending'},
  requestedAt:{type:Date,default:Date.now},
  approvedAt:{type:Date},
  approvedBy:{type:String,default:''},
  smsStatus:{type:String,default:'not_sent'},
  smsError:{type:String,default:''},
  emailStatus:{type:String,default:'not_sent'}, emailError:{type:String,default:''}, emailSentAt:{type:Date}
},{timestamps:true});
passwordResetRequestSchema.index({status:1,requestedAt:-1});

module.exports={
  SourceDataset:mongoose.model('SourceDataset',sourceSchema),
  SourceWorkbook:mongoose.model('SourceWorkbook',sourceWorkbookSchema),
  SavedRow:mongoose.model('SavedRow',savedSchema),
  User:mongoose.model('User',userSchema),
  ActiveSession:mongoose.model('ActiveSession',activeSessionSchema),
  LoginHistory:mongoose.model('LoginHistory',loginHistorySchema),
  PasswordResetRequest:mongoose.model('PasswordResetRequest',passwordResetRequestSchema)
};
