USE [BDSISGestion]
GO

UPDATE [dbo].[Empresas]
   SET [txt_RazonSocial] = 'ADHESIVOS PROPEG S.A.'
      ,[txt_Domicilo] = 'TUCUMAN 1380'
      ,[txt_CP] = '1828' 
      ,[txt_Localidad] = 'BANFIELD' 
      ,[txt_Provincia] =  'BUENOS AIRES' 
      ,[txt_CUIT] =  '30-71927700-0' 
      ,[CondIVA] =  1  
      ,[txt_NroInscripIIB] =  '30719277000'
      ,[fec_IniActividades] =  '20260701'   
      ,[txt_Conexion] =   '' 
      ,[txt_Logo] =  'X:\PropegSA\plantillas\logo.png'
      ,[txt_Plantillas] = 'X:\PropegSA\plantillas' 
      ,[txt_CarpetaSalida] =  'X:\PropegSA' 
      ,[txt_Membrete1] =  '' 
      ,[txt_Membrete2] =  '' 
      ,[txt_Membrete3] =  '' 
      ,[CondCopias] = 2  
      ,[txt_persona_ref] = 'Eduardo Ortiz' 
      ,[txt_tapa] =  'X:\PropegSA\plantillas\tapa.jpg'
 WHERE  Codigo = 1
GO

