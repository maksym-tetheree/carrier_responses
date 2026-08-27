export const ACTIVE_USERS = [
  "blugo@condata.com",
  "ggarcia@condata.com",
  "hmohammad@condata.com",
  "jebert@condata.com",
  "kstella@condata.com",
  "mdougherty@condata.com",
  "tharrison@condata.com",
  "tmcgregor@condata.com",
  "tmitchell@condata.com",
  "tsiriani@condata.com",
] as const;

export const ACTIVE_USER_OPTIONS = ACTIVE_USERS.map((address) => ({
  address,
  label: address,
}));
