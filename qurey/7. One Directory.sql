-- actor table
select
	*
from
	actor;

-- staff table
select
	*
from
	staff;

-- applying union

select
	first_name,
	last_name,
	'Actor' AS type
from
	actor

union all

SELECT 
	first_name,
	last_name,
	'Staff' as type
FROM
	staff


