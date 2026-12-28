'use strict';
// Compare the fast Blood calendar to a deliberately simple civil-day
// walk. All inputs are after February 1900, so UTC is an independent
// source of weekdays in both workbook date systems.
require('./harness.cjs')('Business calendars, holidays and different weekend schedules',
async({assert,run,p})=>{
  p.setDefaultTimeout(60000);
  let checks=0;
  for(const date1904 of [false,true]){
    const epoch=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
    const holidays=[45003,45000,44998,44997,45000,45010,45006,45005,45011,45004,44991];
    const closed=new Set(holidays);
    const rows=[],expected=[];
    for(let bits=0;bits<127;bits++){
      const mask=bits.toString(2).padStart(7,'0');
      const isOpen=day=>mask[(new Date(epoch+day*86400000).getUTCDay()+6)%7]==='0'&&!closed.has(day);
      for(const n of [-40,-6,-1,0,1,6,40]){
        const start=44996+(bits%9),end=start+n*5,sign=n<0?-1:1;
        let finish=start,remaining=Math.abs(n),count=0;
        while(remaining){
          finish+=sign;
          if(isOpen(finish))remaining--;
        }
        for(let day=start;day!==end+sign;day+=sign)if(isOpen(day))count+=sign;
        const r=rows.length+1;
        rows.push([String(start),String(n),String(end),"'"+mask,
          '=WORKDAY.INTL(A'+r+',B'+r+',D'+r+',H$1:H$11)',
          '=NETWORKDAYS.INTL(A'+r+',C'+r+',D'+r+',H$1:H$11)','','']);
        expected.push([finish,count]);
      }
    }
    for(const [i,h] of holidays.entries())rows[i][7]=String(h);
    const results=await run(({rows,date1904})=>{
      loadBook({name:'Schedules',date1904,index:0,sheets:[sheet('Schedule',rows)]});
      return rows.map((_,i)=>[numberAt(4,i),numberAt(5,i)]);
    },{rows,date1904});
    for(let i=0;i<expected.length;i++){
      assert.deepEqual(results[i],expected[i],JSON.stringify({date1904,args:rows[i].slice(0,4)}));
      checks+=2;
    }
  }
  console.log(checks+' calendar results matched a UTC day-by-day walk.');
});
