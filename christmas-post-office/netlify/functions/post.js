const reply=(statusCode,value)=>({statusCode,headers:{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store','X-Content-Type-Options':'nosniff'},body:JSON.stringify(value)});
exports.handler=async(event)=>{
 if(event.httpMethod!=='POST')return reply(405,{ok:false,error:'Method not allowed.'});
 if(!event.body||event.body.length>50000)return reply(400,{ok:false,error:'Invalid request.'});
 let body;try{body=JSON.parse(event.body)}catch{return reply(400,{ok:false,error:'Invalid request.'})}
 if(!body||!['submit','inbox'].includes(body.action))return reply(400,{ok:false,error:'Invalid request.'});
 const url=process.env.APPS_SCRIPT_URL,secret=process.env.SUBMIT_SECRET;
 if(!url||!secret)return reply(503,{ok:false,error:'The post office is not configured yet.'});
 try{const upstream=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({...body,secret}),redirect:'follow',signal:AbortSignal.timeout(23000)});const result=await upstream.json();if(!upstream.ok||typeof result.ok!=='boolean')throw Error('Invalid upstream response');return reply(result.ok?200:400,result)}catch{return reply(502,{ok:false,error:'The post office is temporarily unavailable. Please try again.'})}
};
