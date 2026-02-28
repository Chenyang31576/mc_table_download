SELECT 
date_year,date_month
,case when platform = '美团' then '美团闪购'
      when platform = '饿了么' then '淘宝闪购'
      when platform = '京东到家' then '京东秒送'
      else '其他' end as platform
,standard_city,vender_name,shop_type,collect_upc
,sum(sales_volume) as sales_volume
FROM dwp_prd.dws_o2o_sales_d 
WHERE ds >= '${start_date}'
AND brand = '雀巢' AND platform in ('美团','饿了么','京东到家')
GROUP BY date_year,date_month,platform,standard_city,vender_name,shop_type,collect_upc