import makeWASocket,{useMultiFileAuthState,DisconnectReason,fetchLatestWaWebVersion}from'@whiskeysockets/baileys'
import fs from 'node:fs/promises'
import pino from'pino'
import qrcode from'qrcode-terminal'
import cron from'node-cron'
import {getTipoGrupo,GRUPO_COYOACAN_ID,GRUPO_BUCARELI_ID}from'./src/config.js'
import {
  handleChecador,
  registrarDescansos,
  registrarFaltasNaturales,
  cerrarSalidasPendientes,
  checkNoLlegaron
} from './src/checador.js'
import {handleReportes}from'./src/reportes.js'
import {handleCompras}from'./src/compras/compras.js'
import {handlePagos}from'./src/compras/pagos.js'
import {hayListaPendiente,resolverLista}from'./src/flujo_numerico.js'
import {continuarListaReporte}from'./src/reportes.js'
const AUTH_DIR='/app/auth'
const COMANDOS_REPORTES=/^(lista de reportes|reportes|info|datos|cuenta bancaria|cuenta empleado|datos bancarios|cuenta|banco|clave|clabe|asistencia hoy|resumen|reporte|compras\b|faltas|retardos|críticos|criticos|graves|excel|reporte semanal|reporte mensual|jornada)\b/i
const sesion={sock:null,conectado:false}
let iniciando=false
const textoMensaje=m=>(
  m.message?.conversation||
  m.message?.extendedTextMessage?.text||
  m.message?.imageMessage?.caption||
  m.message?.videoMessage?.caption||
  m.message?.documentMessage?.caption||
  m.message?.documentWithCaptionMessage?.message?.documentMessage?.caption||
  ''
).trim()
const obtenerLoc=m=>{
  const x=m.message?.locationMessage
  return x
    ?{
        degreesLatitude:x.degreesLatitude,
        degreesLongitude:x.degreesLongitude
      }
    :null
}
const obtenerIdentidad=m=>{
  const participante=(m.key?.participant||'').toString()
  const remoto=(m.key?.remoteJid||'').toString()
  const candidatos=[
    m.key?.participantPn,
    m.key?.senderPn,
    m.key?.participantAlt,
    participante,
    remoto
  ]
  .filter(Boolean)
  .map(x=>x.toString())
  const lid=candidatos.find(x=>x.includes('@lid'))||''
  const fuenteTelefono=candidatos.find(
    x=>x&&!x.includes('@lid')&&!x.includes('@g.us')
  )||''
  const tel=fuenteTelefono
    .split(':')[0]
    .split('@')[0]
    .replace(/\D/g,'')
  return{
    rawLid:lid,
    tel,
    tel10:tel.slice(-10)
  }
}
const getFiltro=jid=>
  jid===GRUPO_COYOACAN_ID?'coyoacan':
  jid===GRUPO_BUCARELI_ID?'bucareli':
  null
async function procesos(){
  if(!sesion.sock||!sesion.conectado)return
  try{
    await registrarDescansos()
  }catch(e){
    console.error('Descansos:',e)
  }
  try{
    await cerrarSalidasPendientes()
  }catch(e){
    console.error('Cierres:',e)
  }
  try{
    await checkNoLlegaron(sesion.sock)
  }catch(e){
    console.error('No llegados:',e)
  }
}
async function conectar(){
  if(iniciando)return
  iniciando=true
  try{
    const{state,saveCreds}=await useMultiFileAuthState(AUTH_DIR)

console.log('AUTH DIR:',AUTH_DIR)

const resultado=await fetchLatestWaWebVersion()

if(!resultado.isLatest){
  console.error('ERROR VERSION WHATSAPP:',resultado.error)
  throw new Error('No se pudo obtener la version actual de WhatsApp')
}

const version=resultado.version

console.log('WhatsApp Web version:',version)
    console.log('AUTH DIR:',AUTH_DIR)
    let version
    try{
      version=(await fetchLatestBaileysVersion()).version
      console.log('Baileys version:',version)
    }catch{
      console.log('No se pudo obtener version de Baileys')
    }
    const sock=makeWASocket({
      auth:state,
      version,
      logger:pino({level:'silent'}),
      printQRInTerminal:false,
      browser:['RH Trinidad','Chrome','1.0.0'],
      markOnlineOnConnect:false,
      syncFullHistory:false,
      generateHighQualityLinkPreview:false
    })
    sesion.sock=sock
    sock.ev.on('creds.update',saveCreds)
    sock.ev.on(
      'connection.update',
      async({connection,lastDisconnect,qr})=>{
        if(qr){
          console.log('ESCANEA ESTE QR:')
          qrcode.generate(qr,{small:true})
        }
        if(connection==='open'){
          console.log('CONECTADO MODULAR + VOLUME OK')
          sesion.conectado=true
          iniciando=false
          await procesos()
        }
        if(connection==='close'){
          sesion.conectado=false
          sesion.sock=null
          const code=
            lastDisconnect?.error?.output?.statusCode
          console.log(
            'Conexion cerrada. Codigo:',
            code
          )
          iniciando=false
          if(code===DisconnectReason.loggedOut){

  console.log('SESION INVALIDADA. PREPARANDO NUEVO QR...')

  try{
    const archivos=await fs.readdir(AUTH_DIR)

    await Promise.all(
      archivos.map(nombre=>
        fs.rm(`${AUTH_DIR}/${nombre}`,{
          recursive:true,
          force:true
        })
      )
    )

    console.log('Credenciales anteriores eliminadas.')

  }catch(e){
    console.error('Error limpiando autenticacion:',e)
    return
  }

  iniciando=false

  setTimeout(
    ()=>conectar().catch(console.error),
    1500
  )

}else{

  iniciando=false

  setTimeout(
    ()=>conectar().catch(console.error),
    5000
  )

}{
            setTimeout(
              ()=>conectar().catch(console.error),
              5000
            )
          }else{
            console.error(
              'Sesion cerrada / logout. Se requiere volver a vincular.'
            )
          }
        }
      }
    )
   sock.ev.on(
  'messages.upsert',
  async({messages,type})=>{
    console.log('📨 UPSERT RECIBIDO:', {
      type,
      cantidad: messages?.length,
      mensajes: messages?.map(m => ({
        remoteJid: m.key?.remoteJid,
        fromMe: m.key?.fromMe,
        messageStubType: m.messageStubType,
        messageKeys: Object.keys(m.message || {})
      }))
    })

    if(type!=='notify'){
      console.log('⏭️ MENSAJES DESCARTADOS POR TIPO:', type)
      return
    }
        for(const m of messages){
          try{
            if(!m.message||m.key?.fromMe)continue
            const jid=m.key?.remoteJid
            if(!jid)continue
            const tipoGrupo=getTipoGrupo(jid)
            const texto=textoMensaje(m)
            const loc=obtenerLoc(m)
            const identidad=obtenerIdentidad(m)
            const doc=
              m.message?.documentMessage||
              m.message?.documentWithCaptionMessage?.message?.documentMessage
            const esImagen=!!m.message?.imageMessage
            const esDocumento=!!doc
            const esPDF=
              (doc?.mimetype||'').toLowerCase()==='application/pdf'
            if(esDocumento){
              console.log(
                '📄 DOCUMENTO:',
                {
                  mimetype:doc?.mimetype,
                  fileName:doc?.fileName,
                  caption:doc?.caption,
                  esPDF,
                  reenviado:!!m.message?.documentWithCaptionMessage
                }
              )
            }
            /*
              ID DE GRUPO
              Todos los grupos responden únicamente al comando exacto "id".
            */
            if(
              jid.endsWith('@g.us')&&
              texto.toLowerCase()==='id'
            ){
              await sock.sendMessage(
                jid,
                {
                  text:`🆔 ID DE ESTE GRUPO:\n${jid}`
                }
              )
              continue
            }
            /*
              GRUPOS NUEVOS
              Si no están configurados, no hacen nada.
            */
            if(
              jid.endsWith('@g.us')&&
              !tipoGrupo
            ){
              continue
            }
            /*
              CHECADOR
            */
            if(tipoGrupo==='CHECADORES'){
              if(loc){
                console.log(
                  '📍 CHECADOR RECIBIDO:',
                  {
                    id:m.key?.id,
                    jid,
                    tel10:identidad.tel10,
                    loc
                  }
                )
                await handleChecador({
                  sock,
                  jid,
                  m,
                  loc,
                  rawLid:identidad.rawLid,
                  tel10:identidad.tel10,
                  tel:identidad.tel
                })
              }
              continue
            }
 /*
              FLUJO DE LISTA NUMÉRICA
            */

if(hayListaPendiente({jid,usuario:identidad.tel10})){
  const resultado=resolverLista({
    jid,
    usuario:identidad.tel10,
    texto
  })
  if(resultado?.estado==='INVALIDA'){
    await sock.sendMessage(
      jid,
      {
        text:resultado.mensaje
      }
    )
    continue
  }
  if(resultado?.estado==='RESUELTA'){
    const atendido=await continuarListaReporte({
      resultado,
      jid,
      sock
    })
    if(atendido)continue
  }
}
            /*  
            PAGOS / COMPRAS
            */
            if(
              (tipoGrupo==='REPORTES'||
               tipoGrupo==='GERENTES'||
               tipoGrupo==='COMPRAS')&&
              esImagen
            ){
              const esPago=
                await handlePagos({
                  sock,
                  jid,
                  m,
                  texto,
                  esImagen
                })
              if(esPago)continue
            }
            /*
              COMPRAS
            */
            if(
              (tipoGrupo==='REPORTES'||
               tipoGrupo==='GERENTES'||
               tipoGrupo==='COMPRAS')&&
              (
                esImagen||
                esPDF||
                /^compras\b/i.test(texto)
              )
            ){
              const mensajeCompras=
                esPDF&&m.message?.documentWithCaptionMessage
                  ?{
                      ...m,
                      message:{
                        ...m.message,
                        documentMessage:doc
                      }
                    }
                  :m
              await handleCompras({
                sock,
                jid,
                m:mensajeCompras,
                texto,
                esImagen,
                esPDF
              })
              continue
            }
                             
            /*
              REPORTES
              Solo grupos con rol REPORTES o GERENTES.
            */
            if(
              (tipoGrupo==='REPORTES'||
               tipoGrupo==='GERENTES')&&
              COMANDOS_REPORTES.test(texto)
            ){
              await handleReportes({
                sock,
                jid,
                m,
                texto,
                filtroGrupo:getFiltro(jid),
                tipoGrupo,
                usuario:identidad.tel10
              })
              continue
            }
          }catch(e){
            console.error(
              'Error procesando mensaje:',
              e
            )
          }
        }
      }
    )
  }catch(e){
    console.error(
      'Error iniciando WhatsApp:',
      e
    )
    sesion.conectado=false
    sesion.sock=null
    iniciando=false
    setTimeout(
      ()=>conectar().catch(console.error),
      5000
    )
  }
}
cron.schedule(
  '*/10 * * * *',
  async()=>{
    console.log('⏱️ Procesos automáticos...')
    await procesos()
  },
  {
    timezone:'America/Mexico_City'
  }
)
cron.schedule(
  '0 23 * * *',
  async()=>{
    if(!sesion.sock||!sesion.conectado)return

    console.log('📋 Iniciando registro de faltas naturales...')
    await registrarFaltasNaturales()
  },
  {
    timezone:'America/Mexico_City'
  }
)
console.log('🚀 Iniciando RH Trinidad...')
conectar().catch(console.error)
