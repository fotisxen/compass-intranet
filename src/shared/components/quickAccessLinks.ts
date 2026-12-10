import sapIcon from './assets/footerLinks/sap.webp';
import generaliIcon from './assets/footerLinks/generali.png';
import whistleblowingIcon from './assets/footerLinks/whistleblowing.png';

// Shown on the right of the header, so they are reachable from every page.
export const QUICK_ACCESS: { label: string; href: string; icon: string }[] = [
  {
    label: 'SAP HRMS',
    href:
      'https://ay1tp8amk.accounts.cloud.sap/saml2/idp/sso/ay1tp8amk.accounts.ondemand.com?SAMLRequest=nZJNb9swDIb%2FiqC7ZCt1PUeIU2QLigXYR7C6PfQysLSyCLMlT5SW9d%2FPddKiA9YeehOol%2BTLh1xc%2FOk79tsEst7VXMmcM%2BPQt9b9qPl1cykqfrFcEPTdbNCrFPfum%2FmVDEU2JjrSx5%2Bap%2BC0B7KkHfSGdER9tfr8Sc9krofgo0ffcbYeE62DODXbxziQzjK4V3GooP8pAdEnF0li51MrCYZsqp%2FZdnyR%2F5%2FUu9b04FqJvufs0gc0k82a76Ajw9lmXfPvxdkdzstzFCXmlSgAlKjOTSHO5qjad2OwxGqUEiWzcRTBxZrP8lkp8rlQZaNyrQpdVLLK1S1n29NA7607gnpt%2BrujiPTHptmK7derhrObR%2BCjgJ%2Fw6ql7eM719cJAZMIDSr58RHk4HCQlREO0A4w%2B0AOWjPZ2GJeAKawX2fNmT5v9MlbfrLe%2Bs3jPVl3nDx%2BCgWhqHkMyE9ce4st%2BlFRTxLZiN0l1cjQYtDtrWv6WW8mWJ6v%2Fnt3yLw%3D%3D&RelayState=%2Fsf%2Fhome%3Fbplte_company%3DshipprocurD&SigAlg=http%3A%2F%2Fwww.w3.org%2F2001%2F04%2Fxmldsig-more%23rsa-sha256&Signature=ETlhPFpmM33dEnrll6%2FKsdvODNWmRgKjInYCAh2ylApOv2%2FuxTprK00TrDywbKnTIduhj%2BIhylhaLAnDyBAIrXoqUFwxxDvQKw9rEj0ZAePkEVnoUBAgf5jn9PbfZOw1ONudrTX%2BJ2izIqJ7nkMYjnWgSV1MmTPmRqknt7sv%2FSyWSJt0XhvBwD7oT9zh6rAnI7ld1k6pR0jMpmQ84TIBVz3eYikmBxLBcL%2FwAF7ZrDBoyf6uTdToua46V77p5JMoYaJ5fh4IqXC9%2FW1jSSVuiNooly0ksc8Dlh7aEaa16T2lprH2sUPch9zO3Kq5aoeGTUW8nhYufv6PKbwSPyVlvQEXeqCoo%2F2Ystsj0EK9Puiba2WNvTa%2FHNFktz2YKR2smNfrPMnpxb6k1CKBe%2ByZYTkt0LC%2FRUD4qMQDhpj%2B8RazB3Zh%2FzpFmOnW32WB2tKeZUh0wu1HLIP3MtxsVG7zy9GvbZovpdqyh6njLbjzOAaz3AuPbR3pOcYcwd8vuFne',
    icon: sapIcon
  },
  { label: 'My.generali.gr', href: 'https://my.generali.gr/', icon: generaliIcon },
  { label: 'Whistleblowing Software', href: 'https://whistleblowersoftware.com/secure/Starbulk', icon: whistleblowingIcon }
];
