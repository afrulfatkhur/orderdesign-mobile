export type Item = { id?: string; name: string; qty: number; price: number; sub?: number };
export type Order = {
  id: string; date: string; cid: string; customer: string; project: string; type: string;
  brief: string; price: number; deadline: string; work: string; prio: string; note: string;
  dueDate: string; billed: number; paid: number; debt: number; pay: string;
  due: boolean; late: boolean; items: Item[];
};
export type Customer = { id: string; name: string; wa: string; orders: number; billed: number; paid: number; debt: number };
export type Payment = { id: string; orderId: string; date: string; amount: number; method: string; note: string; kind: string; status: string; customer: string };
export type CustomerPayment = {id:string;customerId:string;customer:string;date:string;amount:number;method:string;note:string;status:string;allocations?:{id:string;transactionId:string;detailId:string;orderId:string;date:string;amount:number}[]};
export type AppData = { orders: Order[]; customers: Customer[]; payments: Payment[]; customerPayments: CustomerPayment[]; invoices: {id:string;orderId:string;date:string}[]; settings: {name:string;address:string;wa:string;bank:string;dana:string;owner:string;closing:string} };
