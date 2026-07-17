select 
	*
from 
customer;

select
	concat(first_name ,' ', last_name ) as customer_name,
	substring(email from POSITION('@' IN email) + 1) as email_domain
from
	customer;